import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import http from "node:http";
import { mkdirSync, rmSync } from "node:fs";
import path from "node:path";
import { EncryptedTokenVault } from "../dist/src/auth.js";
import { handleBotSsoTokenExchange } from "../dist/src/bot-sso-example.js";
import {
  BackgroundEnricher,
  detectMissingM365Context,
  extractItemsFromWorkIqResult,
  JsonFactStore,
  ScheduledSweepRunner,
  SharedMemoryMcpFrontDoor,
} from "../dist/src/memory-worker.js";
import { TelemetryLedger } from "../dist/src/telemetry.js";

const BASE_DIR = path.resolve(process.cwd(), "data", `.test-worker-${process.pid}`);

test.after(() => {
  rmSync(BASE_DIR, { recursive: true, force: true });
});

function makeJwt(payload) {
  const h = Buffer.from(JSON.stringify({ alg: "RS256", typ: "JWT" })).toString("base64url");
  const b = Buffer.from(JSON.stringify(payload)).toString("base64url");
  return `${h}.${b}.sig`;
}

function startServer(handler) {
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

test("GivenNoteText_WhenScanned_detectMissingM365Context_FlagsExternalM365References", () => {
  assert.equal(detectMissingM365Context("Check email from Sarah about Project Kestrel").needsEnrichment, true);
  assert.equal(detectMissingM365Context("Follow up on yesterday's meeting transcript").needsEnrichment, true);
  assert.equal(detectMissingM365Context("2 + 2 = 4").needsEnrichment, false);
  assert.equal(detectMissingM365Context("   ").needsEnrichment, false);
});

test("GivenLiveWorkIqRetrievalEnvelope_WhenExtracted_ParsesMarkdownResourceIdAndEntityUrl", () => {
  const items = extractItemsFromWorkIqResult("workiq-retrieve", {
    content: [],
    structuredContent: {
      "application/vnd.ms-workiq.retrieval": {
        results: [
          {
            id: "h1",
            resourceId: "msg-res-42",
            webUrl: "https://outlook.office365.com/owa/?ItemID=42",
            entityUrl: "/me/messages/42",
            markdown: "- **[Project Kestrel] Architecture sign-off**\n  - East US 2 cutover",
          },
        ],
      },
    },
  });
  assert.equal(items.length, 1);
  assert.equal(items[0].sourceId, "msg-res-42");
  assert.equal(items[0].sourceUrl, "https://outlook.office365.com/owa/?ItemID=42");
  assert.equal(items[0].entityUrl, "/me/messages/42");
  assert.match(items[0].content, /East US 2 cutover/);
});

test("GivenEnrolledUsers_WhenRetainedAndSwept_MemoryWorker_TagsOwnerOidAndIsolatesPartitions", async () => {
  const dir = path.join(BASE_DIR, crypto.randomBytes(4).toString("hex"));
  mkdirSync(dir, { recursive: true });
  const key = crypto.randomBytes(32).toString("hex");
  const vault = new EncryptedTokenVault(path.join(dir, "vault.enc.json"), key);
  const factStore = new JsonFactStore(path.join(dir, "facts.json"));
  const telemetry = new TelemetryLedger(path.join(dir, "telemetry.jsonl"));

  const oidAlice = "aaaa-alice";
  const oidBob = "bbbb-bob";
  const oidAgent = "cccc-agent-user";

  vault.put({ oid: oidAlice, tenantId: "tenant-1", refreshToken: "rt-alice", scopes: ["offline_access"] });
  vault.put({ oid: oidBob, tenantId: "tenant-1", refreshToken: "rt-bob", scopes: ["offline_access"] });

  const seenTokenGrants = [];
  const authMock = await startServer(async (req, res) => {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const params = new URLSearchParams(Buffer.concat(chunks).toString("utf8"));
    const grant = params.get("grant_type");
    seenTokenGrants.push(grant);

    if (grant === "refresh_token") {
      const rt = params.get("refresh_token");
      if (rt === "rt-expired") {
        res.writeHead(400, { "content-type": "application/json" });
        res.end(JSON.stringify({ error: "interaction_required", error_description: "Sign-in frequency expired" }));
        return;
      }
      const oid = rt.includes("alice") ? oidAlice : oidBob;
      res.writeHead(200, { "content-type": "application/json" });
      res.end(
        JSON.stringify({
          access_token: makeJwt({ idtyp: "user", oid, tid: "tenant-1", scp: "WorkIQAgent.Ask", exp: 1999999999 }),
          refresh_token: `${rt}-rotated`,
          token_type: "Bearer",
          expires_in: 3600,
        }),
      );
      return;
    }

    if (grant === "client_credentials") {
      res.writeHead(200, { "content-type": "application/json" });
      res.end(
        JSON.stringify({
          access_token: makeJwt({ idtyp: "app", tid: "tenant-1", exp: 1999999999 }),
          token_type: "Bearer",
          expires_in: 3600,
        }),
      );
      return;
    }

    if (grant === "user_fic") {
      res.writeHead(200, { "content-type": "application/json" });
      res.end(
        JSON.stringify({
          access_token: makeJwt({
            idtyp: "user",
            oid: oidAgent,
            tid: "tenant-1",
            scp: "WorkIQAgent.Ask",
            xms_sub_fct: [13],
            exp: 1999999999,
          }),
          token_type: "Bearer",
          expires_in: 3600,
        }),
      );
      return;
    }

    res.writeHead(400);
    res.end();
  });

  const wiqMock = await startServer(async (req, res) => {
    const auth = req.headers.authorization ?? "";
    const token = auth.replace(/^Bearer\s+/i, "");
    const payload = JSON.parse(Buffer.from(token.split(".")[1], "base64url").toString("utf8"));
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const body = JSON.parse(Buffer.concat(chunks).toString("utf8"));

    if (body.method === "initialize") {
      res.writeHead(200, { "content-type": "application/json", "mcp-session-id": `s-${payload.oid}` });
      res.end(JSON.stringify({ jsonrpc: "2.0", id: body.id, result: { protocolVersion: "2025-06-18" } }));
      return;
    }
    if (body.method === "notifications/initialized") {
      res.writeHead(202);
      res.end();
      return;
    }
    if (body.method === "tools/call" && body.params.name === "retrieve") {
      res.writeHead(200, { "content-type": "application/json" });
      res.end(
        JSON.stringify({
          jsonrpc: "2.0",
          id: body.id,
          result: {
            isError: false,
            content: [{ type: "text", text: `Context for ${payload.oid}` }],
            structuredContent: {
              results: [
                {
                  id: `src-${payload.oid}-1`,
                  webUrl: `https://contoso.sharepoint.com/${payload.oid}/doc`,
                  entityUrl: `/me/messages/msg-${payload.oid}`,
                  snippet: `Private context item for ${payload.oid}`,
                },
              ],
            },
          },
        }),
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
            isError: false,
            content: [{ type: "text", text: `Full message body for ${payload.oid}` }],
            structuredContent: {
              entities: [{ id: `msg-${payload.oid}`, subject: `Fetched email for ${payload.oid}` }],
            },
          },
        }),
      );
      return;
    }
    res.writeHead(404);
    res.end();
  });

  try {
    const enricher = new BackgroundEnricher({
      tenantId: "tenant-1",
      clientId: "client-1",
      clientSecret: "secret-1",
      workiqEndpoint: wiqMock.url,
      vault,
      factStore,
      telemetry,
      loginBaseUrl: authMock.url,
    });

    const frontDoor = new SharedMemoryMcpFrontDoor({ factStore, enricher });

    // 1. Alice retains a note mentioning an email -> triggers background Work IQ retrieve + fetch.
    const retainRes = await frontDoor.retain({
      ownerOid: oidAlice,
      text: "Need to check email about Project Kestrel architecture",
      awaitEnrichment: true,
    });
    assert.equal(retainRes.enrichmentTriggered, true);
    assert.equal(retainRes.enrichment?.storedFacts.length, 2);
    for (const f of retainRes.enrichment.storedFacts) {
      assert.equal(f.ownerOid, oidAlice);
      assert.ok(f.sourceId);
      assert.ok(f.retrievedAt);
      assert.equal(f.partition, `user:${oidAlice}`);
    }

    // 2. Partition isolation: Bob cannot recall Alice's private facts.
    const bobRecall = frontDoor.recall({ requesterOid: oidBob, query: "Private context" });
    assert.equal(bobRecall.length, 0);

    // 3. Scheduled sweep runs per-user fan-out AND team-shared Agent User slot.
    const runner = new ScheduledSweepRunner({
      vault,
      enricher,
      factStore,
      telemetry,
      workiqEndpoint: wiqMock.url,
      loginBaseUrl: authMock.url,
    });
    const sweep = await runner.runFullSweep({
      userQuery: "weekly updates",
      teamQuery: "team shared updates",
      agentUser: {
        tenantId: "tenant-1",
        blueprintAppId: "bp-1",
        blueprintClientSecret: "bp-secret",
        agentIdentityAppId: "ai-1",
        agentUserObjectId: oidAgent,
      },
    });
    assert.equal(sweep.perUser.length, 2);
    assert.equal(sweep.teamShared?.status, "ok");
    assert.equal(sweep.teamShared?.partition, `team:${oidAgent}`);
    assert.ok(seenTokenGrants.includes("user_fic"));

    // Bob can see his own facts + team-shared partition when opted in, never Alice's.
    const bobWithTeam = frontDoor.recall({
      requesterOid: oidBob,
      includeTeamPartitions: true,
      limit: 50,
    });
    assert.ok(bobWithTeam.some((f) => f.partition === `team:${oidAgent}`));
    assert.ok(bobWithTeam.some((f) => f.ownerOid === oidBob));
    assert.equal(bobWithTeam.some((f) => f.ownerOid === oidAlice), false);

    // 4. Expired refresh token surfaces reenrollmentRequired cleanly.
    vault.put({ oid: "oid-expired", tenantId: "tenant-1", refreshToken: "rt-expired", scopes: ["offline_access"] });
    const expiredOutcome = await enricher.enrichForUser({ ownerOid: "oid-expired", query: "mail" });
    assert.equal(expiredOutcome.reenrollmentRequired, true);
  } finally {
    await authMock.close();
    await wiqMock.close();
  }
});

test("GivenTeamsSsoToken_WhenExchangedViaObo_handleBotSsoTokenExchange_ValidatesAudienceAndEnrollsVault", async () => {
  const dir = path.join(BASE_DIR, `sso-${crypto.randomBytes(4).toString("hex")}`);
  mkdirSync(dir, { recursive: true });
  const vault = new EncryptedTokenVault(path.join(dir, "vault.enc.json"), crypto.randomBytes(32).toString("hex"));

  const authMock = await startServer(async (req, res) => {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const params = new URLSearchParams(Buffer.concat(chunks).toString("utf8"));
    assert.equal(params.get("grant_type"), "urn:ietf:params:oauth:grant-type:jwt-bearer");
    assert.equal(params.get("requested_token_use"), "on_behalf_of");
    res.writeHead(200, { "content-type": "application/json" });
    res.end(
      JSON.stringify({
        access_token: makeJwt({
          idtyp: "user",
          oid: "oid-alice",
          tid: "tenant-contoso",
          scp: "WorkIQAgent.Ask",
          exp: 1999999999,
        }),
        refresh_token: "rt-from-obo",
        token_type: "Bearer",
        expires_in: 3600,
      }),
    );
  });

  try {
    const validTeamsToken = makeJwt({
      oid: "oid-alice",
      tid: "tenant-contoso",
      aud: "api://memory-backend-app",
      exp: 1999999999,
    });
    const wrongAudToken = makeJwt({
      oid: "oid-alice",
      tid: "tenant-contoso",
      aud: "api://wrong-app",
      exp: 1999999999,
    });

    await assert.rejects(
      () =>
        handleBotSsoTokenExchange(wrongAudToken, {
          tenantId: "tenant-contoso",
          backendClientId: "memory-backend-app",
          backendClientSecret: "sec",
          expectedAudience: "api://memory-backend-app",
          vault,
          loginBaseUrl: authMock.url,
        }),
      /audience mismatch/,
    );

    // Fail-closed: missing tid, aud, or exp (or expired exp) must all be rejected.
    const missingTidToken = makeJwt({ oid: "oid-alice", aud: "api://memory-backend-app", exp: 1999999999 });
    const missingAudToken = makeJwt({ oid: "oid-alice", tid: "tenant-contoso", exp: 1999999999 });
    const missingExpToken = makeJwt({ oid: "oid-alice", tid: "tenant-contoso", aud: "api://memory-backend-app" });
    const expiredToken = makeJwt({
      oid: "oid-alice",
      tid: "tenant-contoso",
      aud: "api://memory-backend-app",
      exp: 1000,
    });
    const baseCfg = {
      tenantId: "tenant-contoso",
      backendClientId: "memory-backend-app",
      backendClientSecret: "sec",
      expectedAudience: "api://memory-backend-app",
      vault,
      loginBaseUrl: authMock.url,
    };
    await assert.rejects(() => handleBotSsoTokenExchange(missingTidToken, baseCfg), /tenant mismatch/);
    await assert.rejects(() => handleBotSsoTokenExchange(missingAudToken, baseCfg), /audience mismatch/);
    await assert.rejects(() => handleBotSsoTokenExchange(missingExpToken, baseCfg), /missing exp/);
    await assert.rejects(() => handleBotSsoTokenExchange(expiredToken, baseCfg), /expired/);

    const enrolled = await handleBotSsoTokenExchange(validTeamsToken, {
      tenantId: "tenant-contoso",
      backendClientId: "memory-backend-app",
      backendClientSecret: "sec",
      expectedAudience: "api://memory-backend-app",
      vault,
      loginBaseUrl: authMock.url,
    });
    assert.equal(enrolled.enrolled, true);
    assert.equal(enrolled.oid, "oid-alice");
    assert.equal(enrolled.hasRefreshToken, true);
    assert.equal(vault.get("oid-alice")?.refreshToken, "rt-from-obo");
  } finally {
    await authMock.close();
  }
});

test("GivenEmpty200McpBody_WhenEnrichingOrSweeping_MemoryWorker_TreatsAsFailureAndSupportsFallback", async () => {
  const dir = path.join(BASE_DIR, `empty200-${crypto.randomBytes(4).toString("hex")}`);
  mkdirSync(dir, { recursive: true });
  const vault = new EncryptedTokenVault(path.join(dir, "vault.enc.json"), crypto.randomBytes(32).toString("hex"));
  const factStore = new JsonFactStore(path.join(dir, "facts.json"));
  const telemetry = new TelemetryLedger(path.join(dir, "telemetry.jsonl"));
  vault.put({ oid: "oid-alice", tenantId: "tenant-1", refreshToken: "rt-alice", scopes: ["offline_access"] });

  const authMock = await startServer(async (req, res) => {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const params = new URLSearchParams(Buffer.concat(chunks).toString("utf8"));
    const grant = params.get("grant_type");
    if (grant === "refresh_token" && params.get("scope")?.includes("graph.microsoft.com")) {
      if (params.get("refresh_token") === "rt-fail-fallback") {
        res.writeHead(400, { "content-type": "application/json" });
        res.end(JSON.stringify({ error: "interaction_required", error_description: "Re-auth needed" }));
        return;
      }
    }
    res.writeHead(200, { "content-type": "application/json" });
    res.end(
      JSON.stringify({
        access_token: makeJwt({ idtyp: "user", oid: "oid-alice", tid: "tenant-1", exp: 1999999999 }),
        token_type: "Bearer",
        expires_in: 3600,
      }),
    );
  });

  const wiqEmptyMock = await startServer(async (req, res) => {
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
    // Empty HTTP 200 MCP body on tools/call
    res.writeHead(200, { "content-type": "text/event-stream" });
    res.end("");
  });

  const graphMock = await startServer((_req, res) => {
    res.writeHead(200, { "content-type": "application/json" });
    res.end(
      JSON.stringify({
        retrievalHits: [
          { webUrl: "https://contoso.sharepoint.com/fallback-doc.md", extracts: [{ text: "Fallback hit" }] },
        ],
      }),
    );
  });

  try {
    const enricherWithFallback = new BackgroundEnricher({
      tenantId: "tenant-1",
      clientId: "client-1",
      clientSecret: "sec",
      workiqEndpoint: wiqEmptyMock.url,
      vault,
      factStore,
      telemetry,
      fallbackToGraphCopilot: true,
      loginBaseUrl: authMock.url,
      graphBaseUrl: graphMock.url,
    });

    const outcome = await enricherWithFallback.enrichForUser({ ownerOid: "oid-alice", query: "Project Kestrel" });
    assert.equal(outcome.mode, "graph-copilot");
    assert.equal(outcome.storedFacts.length, 1);
    assert.match(outcome.workiqError ?? "", /Empty or unparseable MCP response/);

    // ReenrollmentRequiredError on the Graph Copilot fallback path is caught cleanly.
    vault.put({ oid: "oid-reauth", tenantId: "tenant-1", refreshToken: "rt-fail-fallback", scopes: ["offline_access"] });
    const reauthOutcome = await enricherWithFallback.enrichForUser({ ownerOid: "oid-reauth", query: "Project Kestrel" });
    assert.equal(reauthOutcome.reenrollmentRequired, true);
    assert.equal(reauthOutcome.storedFacts.length, 0);

    // ScheduledSweepRunner.runTeamSharedSweep also treats empty 200 MCP body as error.
    const runner = new ScheduledSweepRunner({
      vault,
      enricher: enricherWithFallback,
      factStore,
      telemetry,
      workiqEndpoint: wiqEmptyMock.url,
      loginBaseUrl: authMock.url,
    });
    const teamRes = await runner.runTeamSharedSweep(
      {
        tenantId: "tenant-1",
        blueprintAppId: "bp-1",
        blueprintClientSecret: "bp-sec",
        agentIdentityAppId: "ai-1",
        agentUserObjectId: "oid-agent",
      },
      "Project Kestrel",
    );
    assert.equal(teamRes.status, "error");
    assert.match(teamRes.detail ?? "", /Empty or unparseable MCP response/);
  } finally {
    await authMock.close();
    await wiqEmptyMock.close();
    await graphMock.close();
  }
});

test("GivenMalformedAndMultipleArrays_WhenExtracted_extractItemsFromWorkIqResult_SkipsPrimitivesAndStopsAfterFirstPopulated", () => {
  const items = extractItemsFromWorkIqResult("workiq-retrieve", {
    isError: false,
    content: [],
    structuredContent: {
      "application/vnd.ms-workiq.retrieval": {
        results: [null, "not-an-object", 42, { resourceId: "first-1", markdown: "Primary hit" }],
      },
      results: [{ id: "dup-2", snippet: "Should not be duplicated after first populated array" }],
    },
  });
  assert.equal(items.length, 1);
  assert.equal(items[0].sourceId, "first-1");
});

test("GivenSharedMemoryMcpFrontDoorHttpServer_WhenCalled_Enforces405AnnotationsValidationSizeCapAndErrorCodes", async () => {
  const dir = path.join(BASE_DIR, `http-${crypto.randomBytes(4).toString("hex")}`);
  mkdirSync(dir, { recursive: true });
  const vault = new EncryptedTokenVault(path.join(dir, "vault.enc.json"), crypto.randomBytes(32).toString("hex"));
  const factStore = new JsonFactStore(path.join(dir, "facts.json"));
  const telemetry = new TelemetryLedger(path.join(dir, "telemetry.jsonl"));
  const enricher = new BackgroundEnricher({
    tenantId: "tenant-1",
    clientId: "client-1",
    vault,
    factStore,
    telemetry,
  });
  const frontDoor = new SharedMemoryMcpFrontDoor({ factStore, enricher });
  const server = frontDoor.createHttpServer();
  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  const baseUrl = `http://127.0.0.1:${server.address().port}`;

  try {
    // 1. GET /mcp returns 405 with Allow: POST.
    const getMcp = await fetch(`${baseUrl}/mcp`, { method: "GET" });
    assert.equal(getMcp.status, 405);
    assert.equal(getMcp.headers.get("allow"), "POST");

    // 2. notifications/initialized returns 202.
    const notif = await fetch(`${baseUrl}/mcp`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ jsonrpc: "2.0", method: "notifications/initialized", params: {} }),
    });
    assert.equal(notif.status, 202);

    // 3. tools/list declares readOnlyHint annotations accurately.
    const listRes = await fetch(`${baseUrl}/mcp`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/list", params: {} }),
    });
    const listJson = await listRes.json();
    const retainTool = listJson.result.tools.find((t) => t.name === "retain");
    const recallTool = listJson.result.tools.find((t) => t.name === "recall");
    assert.equal(retainTool.annotations?.readOnlyHint, false);
    assert.equal(recallTool.annotations?.readOnlyHint, true);

    // 4. Empty / whitespace ownerOid and requesterOid rejected cleanly.
    const badRetain = await fetch(`${baseUrl}/mcp`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({
        jsonrpc: "2.0",
        id: 2,
        method: "tools/call",
        params: { name: "retain", arguments: { ownerOid: "   ", text: "hi" } },
      }),
    });
    const badRetainJson = await badRetain.json();
    assert.equal(badRetainJson.error?.code, -32602);

    const badRecall = await fetch(`${baseUrl}/mcp`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({
        jsonrpc: "2.0",
        id: 3,
        method: "tools/call",
        params: { name: "recall", arguments: { requesterOid: "  " } },
      }),
    });
    const badRecallJson = await badRecall.json();
    assert.equal(badRecallJson.error?.code, -32602);

    assert.throws(() => frontDoor.recall({ requesterOid: "   " }), /requesterOid/);
    await assert.rejects(() => frontDoor.retain({ ownerOid: "", text: "x" }), /ownerOid/);

    // 5. Invalid JSON returns 400 with -32700; runtime exception returns 500 with -32603.
    const parseErr = await fetch(`${baseUrl}/mcp`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: "{not valid json",
    });
    assert.equal(parseErr.status, 400);
    assert.equal((await parseErr.json()).error?.code, -32700);

    const runtimeErr = await fetch(`${baseUrl}/mcp`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({
        jsonrpc: "2.0",
        id: 99,
        method: "tools/call",
        params: {
          name: "retain",
          arguments: { ownerOid: "unenrolled-oid", text: "check email", awaitEnrichment: true },
        },
      }),
    });
    assert.equal(runtimeErr.status, 500);
    const runtimeErrJson = await runtimeErr.json();
    assert.equal(runtimeErrJson.id, 99);
    assert.equal(runtimeErrJson.error?.code, -32603);

    // 6. Request body exceeding 1 MiB returns HTTP 413.
    const oversized = await fetch(`${baseUrl}/mcp`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: "x".repeat(1024 * 1024 + 128),
    });
    assert.equal(oversized.status, 413);
  } finally {
    await new Promise((r) => server.close(r));
  }
});
