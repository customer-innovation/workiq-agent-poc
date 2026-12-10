import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import http from "node:http";
import { mkdirSync, rmSync } from "node:fs";
import path from "node:path";
import { TelemetryLedger } from "../dist/src/telemetry.js";
import {
  GraphCopilotClient,
  parseMcpHttpBody,
  WorkIqMcpClient,
} from "../dist/src/workiq-client.js";

const BASE_DIR = path.resolve(process.cwd(), "data", `.test-workiq-${process.pid}`);

test.after(() => {
  rmSync(BASE_DIR, { recursive: true, force: true });
});

function startMockServer(handler) {
  return new Promise((resolve) => {
    const server = http.createServer(handler);
    server.listen(0, "127.0.0.1", () => {
      const addr = server.address();
      resolve({
        url: `http://127.0.0.1:${addr.port}`,
        close: () => new Promise((r) => server.close(r)),
      });
    });
  });
}

test("GivenSseEventStream_WhenParsed_parseMcpHttpBody_ExtractsMatchingJsonRpcId", () => {
  const sse = [
    "event: message",
    'data: {"jsonrpc":"2.0","method":"notifications/progress","params":{"progress":1}}',
    "",
    "event: message",
    'data: {"jsonrpc":"2.0","id":7,"result":{"isError":false,"content":[{"type":"text","text":"ok"}]}}',
    "",
  ].join("\n");
  const parsed = parseMcpHttpBody(sse, "text/event-stream; charset=utf-8", 7);
  assert.equal(parsed?.id, 7);
  assert.equal(parsed?.result?.isError, false);
});

test("GivenMockWorkIqServer_WhenSessionRuns_WorkIqMcpClient_TracksSessionIdAndLogsTelemetry", async () => {
  mkdirSync(BASE_DIR, { recursive: true });
  const ledger = new TelemetryLedger(path.join(BASE_DIR, `tel-${crypto.randomBytes(4).toString("hex")}.jsonl`));
  const seenSessionHeaders = [];
  const seenMethods = [];

  const mock = await startMockServer(async (req, res) => {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const body = JSON.parse(Buffer.concat(chunks).toString("utf8"));
    seenMethods.push(body.method);
    seenSessionHeaders.push(req.headers["mcp-session-id"] ?? null);

    if (body.method === "initialize") {
      res.writeHead(200, {
        "content-type": "application/json",
        "mcp-session-id": "sess-xyz-123",
      });
      res.end(
        JSON.stringify({
          jsonrpc: "2.0",
          id: body.id,
          result: { protocolVersion: "2025-06-18", serverInfo: { name: "WorkIQ", version: "1.0.0" } },
        }),
      );
      return;
    }
    if (body.method === "notifications/initialized") {
      res.writeHead(202);
      res.end();
      return;
    }
    if (body.method === "tools/call" && body.params.name === "retrieve") {
      // Respond as SSE stream to exercise Streamable HTTP SSE parsing.
      res.writeHead(200, { "content-type": "text/event-stream" });
      res.end(
        `event: message\ndata: ${JSON.stringify({
          jsonrpc: "2.0",
          id: body.id,
          result: {
            isError: false,
            content: [{ type: "text", text: "Found Project Kestrel architecture doc." }],
            structuredContent: {
              results: [{ id: "mail-1", snippet: "Project Kestrel cutover confirmed for East US 2" }],
            },
          },
        })}\n\n`,
      );
      return;
    }
    if (body.method === "tools/call" && body.params.name === "fetch") {
      res.writeHead(200, { "content-type": "application/json" });
      res.end(
        JSON.stringify({
          jsonrpc: "2.0",
          id: body.id,
          result: {
            isError: true,
            content: [
              {
                type: "text",
                text: "The caller tenant does not have a billing policy configured for WorkIQ.",
              },
            ],
          },
        }),
      );
      return;
    }
    res.writeHead(404);
    res.end();
  });

  try {
    const client = new WorkIqMcpClient({
      accessToken: "fake.token.value",
      endpoint: mock.url,
      userOid: "oid-alice",
      telemetryMode: "workiq-refresh",
      telemetry: ledger,
    });

    const r1 = await client.retrieve({ query: "Project Kestrel architecture" });
    assert.equal(r1.diag.status, 200);
    assert.equal(r1.jsonrpc?.result?.isError, false);
    assert.equal(client.mcpSessionId, "sess-xyz-123");

    const r2 = await client.fetch({ entityUrls: ["/me"] });
    assert.equal(r2.jsonrpc?.result?.isError, true);

    assert.deepEqual(seenMethods, ["initialize", "notifications/initialized", "tools/call", "tools/call"]);
    // All post-initialize calls must propagate mcp-session-id.
    assert.deepEqual(seenSessionHeaders, [null, "sess-xyz-123", "sess-xyz-123", "sess-xyz-123"]);

    const entries = ledger.readAll();
    assert.equal(entries.length, 3); // initialize, retrieve, fetch
    assert.equal(entries[0].estimatedCopilotCredits, 0);
    assert.equal(entries[1].tool, "retrieve");
    assert.equal(entries[1].estimatedCopilotCredits, 1.0);
    assert.equal(entries[2].tool, "fetch");
    assert.equal(entries[2].isError, true);
    assert.equal(entries[2].errorCode, "NoPolicy");
    assert.equal(entries[2].estimatedCopilotCredits, 0);
  } finally {
    await mock.close();
  }
});

test("GivenUnauthorizedAppOnlyToken_WhenInitialized_WorkIqMcpClient_Records401AndWwwAuthenticate", async () => {
  mkdirSync(BASE_DIR, { recursive: true });
  const ledger = new TelemetryLedger(path.join(BASE_DIR, `tel401-${crypto.randomBytes(4).toString("hex")}.jsonl`));
  const mock = await startMockServer((_req, res) => {
    res.writeHead(401, {
      "www-authenticate": 'Bearer error="invalid_token", error_description="App tokens are not accepted"',
    });
    res.end("Unauthorized");
  });

  try {
    const client = new WorkIqMcpClient({
      accessToken: "app.only.token",
      endpoint: mock.url,
      userOid: "app-only",
      telemetryMode: "workiq-app-only",
      telemetry: ledger,
    });
    const init = await client.initialize();
    assert.equal(init.diag.status, 401);
    assert.ok(init.diag.wwwAuthenticate?.includes("invalid_token"));
    const entries = ledger.readAll();
    assert.equal(entries[0].isError, true);
    assert.equal(entries[0].errorCode, "http_401_unauthorized");
    assert.equal(entries[0].estimatedCopilotCredits, 0);
  } finally {
    await mock.close();
  }
});

test("GivenEmpty200Body_WhenToolCalled_WorkIqMcpClient_FlagsEmptyMcpResponseError", async () => {
  mkdirSync(BASE_DIR, { recursive: true });
  const ledger = new TelemetryLedger(path.join(BASE_DIR, `telempty-${crypto.randomBytes(4).toString("hex")}.jsonl`));
  const mock = await startMockServer(async (req, res) => {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const body = JSON.parse(Buffer.concat(chunks).toString("utf8"));
    if (body.method === "initialize") {
      res.writeHead(200, { "content-type": "application/json" });
      res.end(JSON.stringify({ jsonrpc: "2.0", id: body.id, result: { protocolVersion: "2025-06-18" } }));
      return;
    }
    if (body.method === "notifications/initialized") {
      res.writeHead(202);
      res.end();
      return;
    }
    res.writeHead(200, { "content-type": "text/event-stream" });
    res.end("");
  });
  try {
    const client = new WorkIqMcpClient({
      accessToken: "fake.token",
      endpoint: mock.url,
      userOid: "oid-1",
      telemetryMode: "workiq-agent-user",
      telemetry: ledger,
    });
    await client.fetch({ entityUrls: ["/me"] });
    const entries = ledger.readAll();
    const fetchEntry = entries.find((e) => e.tool === "fetch");
    assert.equal(fetchEntry?.isError, true);
    assert.equal(fetchEntry?.errorCode, "empty_mcp_response");
    assert.equal(fetchEntry?.estimatedCopilotCredits, 0);
  } finally {
    await mock.close();
  }
});

test("GivenMockGraphCopilotApi_WhenRetrieveAndChatCalled_GraphCopilotClient_ReturnsHitsAndZeroCredits", async () => {
  mkdirSync(BASE_DIR, { recursive: true });
  const ledger = new TelemetryLedger(path.join(BASE_DIR, `telg-${crypto.randomBytes(4).toString("hex")}.jsonl`));
  const mock = await startMockServer((req, res) => {
    if (req.url === "/v1.0/copilot/retrieval") {
      res.writeHead(200, { "content-type": "application/json" });
      res.end(
        JSON.stringify({
          retrievalHits: [
            {
              webUrl: "https://contoso.sharepoint.com/doc.docx",
              resourceType: "driveItem",
              extracts: [{ text: "Milestone 2 on track" }],
            },
          ],
        }),
      );
      return;
    }
    if (req.url === "/beta/copilot/conversations") {
      res.writeHead(201, { "content-type": "application/json" });
      res.end(JSON.stringify({ id: "conv-1" }));
      return;
    }
    if (req.url === "/beta/copilot/conversations/conv-1/chat") {
      res.writeHead(200, { "content-type": "application/json" });
      res.end(
        JSON.stringify({
          messages: [{ text: "Project status is green.", attributions: [{ providerDisplayName: "OneDrive" }] }],
        }),
      );
      return;
    }
    res.writeHead(404);
    res.end();
  });

  try {
    const client = new GraphCopilotClient({
      accessToken: "delegated.graph.token",
      userOid: "oid-alice",
      telemetry: ledger,
      graphBaseUrl: mock.url,
    });
    const r = await client.retrieve({ queryString: "milestone" });
    assert.equal(r.status, 200);
    assert.equal(r.hits.length, 1);

    const c = await client.chat({ question: "What is project status?" });
    assert.equal(c.conversationStatus, 201);
    assert.equal(c.chatStatus, 200);
    assert.equal(c.answerText, "Project status is green.");

    const entries = ledger.readAll();
    assert.equal(entries.length, 2);
    assert.equal(entries.every((e) => e.estimatedCopilotCredits === 0), true);
  } finally {
    await mock.close();
  }
});

test("GivenHttp200JsonRpcErrorOrEmptyBodyOnInitialize_WhenToolCalled_WorkIqMcpClient_ThrowsInEnsureInitialized", async () => {
  let mode = "rpcError";
  const mock = await startMockServer(async (req, res) => {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const body = JSON.parse(Buffer.concat(chunks).toString("utf8"));
    if (mode === "empty") {
      res.writeHead(200, { "content-type": "application/json" });
      res.end("");
      return;
    }
    res.writeHead(200, { "content-type": "application/json" });
    res.end(
      JSON.stringify({
        jsonrpc: "2.0",
        id: body.id,
        error: { code: -32000, message: "Protocol version rejected" },
      }),
    );
  });

  try {
    const client = new WorkIqMcpClient({
      accessToken: "fake.token",
      endpoint: mock.url,
    });
    await assert.rejects(
      () => client.retrieve({ query: "Project Kestrel" }),
      /Protocol version rejected/,
    );
    mode = "empty";
    await assert.rejects(
      () => client.retrieve({ query: "Project Kestrel" }),
      /empty or invalid initialize response/,
    );
  } finally {
    await mock.close();
  }
});

test("GivenConcurrentToolCalls_WhenNotInitialized_WorkIqMcpClient_CoalescesInitializeAndAppliesAbortSignal", async () => {
  let initCount = 0;
  let sawAbortSignal = false;
  const mock = await startMockServer(async (req, res) => {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const body = JSON.parse(Buffer.concat(chunks).toString("utf8"));
    if (body.method === "initialize") {
      initCount += 1;
      await new Promise((r) => setTimeout(r, 25));
      res.writeHead(200, { "content-type": "application/json", "mcp-session-id": "coalesced-sess" });
      res.end(JSON.stringify({ jsonrpc: "2.0", id: body.id, result: { protocolVersion: "2025-06-18" } }));
      return;
    }
    if (body.method === "notifications/initialized") {
      res.writeHead(202);
      res.end();
      return;
    }
    res.writeHead(200, { "content-type": "application/json" });
    res.end(
      JSON.stringify({
        jsonrpc: "2.0",
        id: body.id,
        result: { isError: false, content: [{ type: "text", text: "ok" }] },
      }),
    );
  });

  try {
    const client = new WorkIqMcpClient({
      accessToken: "fake.token",
      endpoint: mock.url,
      fetchImpl: (url, init) => {
        if (init?.signal instanceof AbortSignal) sawAbortSignal = true;
        return fetch(url, init);
      },
    });
    const [r1, r2, r3] = await Promise.all([
      client.retrieve({ query: "q1" }),
      client.retrieve({ query: "q2" }),
      client.fetch({ entityUrls: ["/me"] }),
    ]);
    assert.equal(initCount, 1);
    assert.equal(sawAbortSignal, true);
    assert.equal(r1.diag.status, 200);
    assert.equal(r2.diag.status, 200);
    assert.equal(r3.diag.status, 200);
  } finally {
    await mock.close();
  }
});
