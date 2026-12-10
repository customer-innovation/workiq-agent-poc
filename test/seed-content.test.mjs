import test from "node:test";
import assert from "node:assert/strict";
import http from "node:http";
import {
  buildSyntheticDocuments,
  classifySeedError,
  SEED_SCENARIO,
  seedTenantContent,
} from "../scripts/seed-content.mjs";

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

test("GivenBlankTenant_WhenSeeded_seedTenantContent_CreatesDocsWithExplicitAclsEmailsAndTeamsChat", async () => {
  const uploads = [];
  const invites = [];
  const emails = [];
  const chats = [];
  const messages = [];

  const mock = await startMockServer(async (req, res) => {
    const url = new URL(req.url, "http://127.0.0.1");
    const auth = req.headers.authorization ?? "";
    const isBob = auth.includes("bob-token");
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const raw = Buffer.concat(chunks).toString("utf8");
    const jsonBody = raw && req.headers["content-type"]?.includes("json") ? JSON.parse(raw) : null;

    const send = (status, data) => {
      res.writeHead(status, { "content-type": "application/json" });
      res.end(data === null ? "" : JSON.stringify(data));
    };

    if (url.pathname === "/v1.0/me" && req.method === "GET") {
      send(
        200,
        isBob
          ? { id: "bob-oid", displayName: "Bob", userPrincipalName: "bob@contoso.onmicrosoft.com" }
          : { id: "alice-oid", displayName: "Alice", userPrincipalName: "alice@contoso.onmicrosoft.com" },
      );
      return;
    }

    if (url.pathname.startsWith("/v1.0/users/agent-oid") && req.method === "GET") {
      send(200, {
        id: "agent-oid",
        displayName: "Shared Memory Agent User",
        userPrincipalName: "shared-memory-agent@contoso.onmicrosoft.com",
      });
      return;
    }

    const uploadMatch = /^\/v1\.0\/me\/drive\/root:\/Project-Kestrel\/([^:]+):\/content$/.exec(url.pathname);
    if (uploadMatch && req.method === "PUT") {
      const fileName = decodeURIComponent(uploadMatch[1]);
      const id = `item-${uploads.length + 1}`;
      uploads.push({ id, fileName, content: raw });
      send(201, { id, name: fileName, webUrl: `https://contoso.sharepoint.com/docs/${fileName}` });
      return;
    }

    const inviteMatch = /^\/v1\.0\/me\/drive\/items\/([^/]+)\/invite$/.exec(url.pathname);
    if (inviteMatch && req.method === "POST") {
      invites.push({ itemId: inviteMatch[1], recipients: jsonBody.recipients.map((r) => r.email) });
      send(200, { value: [{ id: "perm-1" }] });
      return;
    }

    if (url.pathname === "/v1.0/me/sendMail" && req.method === "POST") {
      emails.push({
        sender: isBob ? "bob" : "alice",
        subject: jsonBody.message.subject,
        to: jsonBody.message.toRecipients.map((r) => r.emailAddress.address),
      });
      send(202, null);
      return;
    }

    if (url.pathname === "/v1.0/chats" && req.method === "POST") {
      chats.push(jsonBody);
      send(201, { id: "chat-kestrel-1", topic: jsonBody.topic });
      return;
    }

    if (url.pathname === "/v1.0/chats/chat-kestrel-1/messages" && req.method === "POST") {
      messages.push({ sender: isBob ? "bob" : "alice", content: jsonBody.body.content });
      send(201, { id: `msg-${messages.length}` });
      return;
    }

    send(404, { error: { code: "NotFound", path: url.pathname } });
  });

  try {
    const manifest = await seedTenantContent({
      aliceToken: "alice-token",
      bobToken: "bob-token",
      agentUserObjectId: "agent-oid",
      agentUserUpn: "shared-memory-agent@contoso.onmicrosoft.com",
      graphBaseUrl: mock.url,
      log: () => {},
    });

    // Verify 4 OneDrive files with strict ACL boundaries.
    assert.equal(uploads.length, 4);
    assert.equal(manifest.files.filter((f) => f.status === "ok").length, 4);

    const archUpload = uploads.find((u) => u.fileName === "Project-Kestrel-Architecture.md");
    const privUpload = uploads.find((u) => u.fileName === "Alice-Private-Draft-Budget.md");
    const secUpload = uploads.find((u) => u.fileName === "Security-Review-Notes.md");
    assert.ok(privUpload.content.includes(SEED_SCENARIO.privateMarker));

    const archInvite = invites.find((i) => i.itemId === archUpload.id);
    assert.deepEqual(archInvite?.recipients.sort(), [
      "bob@contoso.onmicrosoft.com",
      "shared-memory-agent@contoso.onmicrosoft.com",
    ]);

    // Security-Review-Notes is shared with Bob only (NOT Agent User).
    const secInvite = invites.find((i) => i.itemId === secUpload.id);
    assert.deepEqual(secInvite?.recipients, ["bob@contoso.onmicrosoft.com"]);

    // Alice-Private-Draft-Budget must have ZERO share invites.
    assert.equal(invites.some((i) => i.itemId === privUpload.id), false);

    // Verify 4 synthetic emails (3 core + 1 Agent User digest) and Bob authored email #3.
    assert.equal(emails.length, 4);
    assert.equal(emails[2].sender, "bob");
    assert.deepEqual(emails[3].to, ["shared-memory-agent@contoso.onmicrosoft.com"]);

    // Verify Teams group chat includes Alice, Bob, and Agent User with 3 messages.
    assert.equal(manifest.teams.status, "ok");
    assert.equal(manifest.teams.agentUserIncluded, true);
    assert.equal(messages.length, 3);
    assert.equal(messages[1].sender, "bob");
  } finally {
    await mock.close();
  }
});

test("GivenTeamsRejectsAgentUser_WhenSeeded_seedTenantContent_FallsBackToHumanChatCleanly", async () => {
  let chatAttempts = 0;
  const mock = await startMockServer(async (req, res) => {
    const url = new URL(req.url, "http://127.0.0.1");
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const raw = Buffer.concat(chunks).toString("utf8");
    const body = raw && req.headers["content-type"]?.includes("json") ? JSON.parse(raw) : null;
    const send = (status, data) => {
      res.writeHead(status, { "content-type": "application/json" });
      res.end(data === null ? "" : JSON.stringify(data));
    };

    if (url.pathname === "/v1.0/me") {
      send(200, { id: "alice-oid", displayName: "Alice", userPrincipalName: "alice@contoso.onmicrosoft.com" });
      return;
    }
    if (url.pathname.startsWith("/v1.0/users/bob")) {
      send(200, { id: "bob-oid", displayName: "Bob", userPrincipalName: "bob@contoso.onmicrosoft.com" });
      return;
    }
    if (url.pathname.startsWith("/v1.0/users/agent-oid")) {
      send(200, {
        id: "agent-oid",
        displayName: "Shared Memory Agent User",
        userPrincipalName: "shared-memory-agent@contoso.onmicrosoft.com",
      });
      return;
    }
    if (url.pathname === "/v1.0/chats" && req.method === "POST") {
      chatAttempts += 1;
      if (body.members.length === 3) {
        send(400, { error: { code: "BadRequest", message: "Agent user not licensed for Teams" } });
        return;
      }
      send(201, { id: "chat-fallback-1" });
      return;
    }
    if (url.pathname === "/v1.0/chats/chat-fallback-1/messages" && req.method === "POST") {
      send(201, { id: "msg-ok" });
      return;
    }
    send(404, { error: { code: "NotFound" } });
  });

  try {
    const manifest = await seedTenantContent({
      aliceToken: "alice-token",
      bobUpn: "bob@contoso.onmicrosoft.com",
      agentUserObjectId: "agent-oid",
      skipFiles: true,
      skipEmails: true,
      graphBaseUrl: mock.url,
      log: () => {},
    });
    assert.equal(chatAttempts, 2);
    assert.equal(manifest.teams.status, "ok");
    assert.equal(manifest.teams.agentUserIncluded, false);
    assert.deepEqual(manifest.teams.membersIncluded, ["alice-oid", "bob-oid"]);
  } finally {
    await mock.close();
  }
});

test("GivenWarmingUpFreshTenant_WhenSeeded_seedTenantContent_ReportsWarmingUpWithoutThrowing", async () => {
  const mock = await startMockServer((req, res) => {
    const url = new URL(req.url, "http://127.0.0.1");
    const send = (status, data) => {
      res.writeHead(status, { "content-type": "application/json" });
      res.end(JSON.stringify(data));
    };
    if (url.pathname === "/v1.0/me") {
      send(200, { id: "alice-oid", displayName: "Alice", userPrincipalName: "alice@contoso.onmicrosoft.com" });
      return;
    }
    if (url.pathname.startsWith("/v1.0/users/bob")) {
      send(200, { id: "bob-oid", displayName: "Bob", userPrincipalName: "bob@contoso.onmicrosoft.com" });
      return;
    }
    if (url.pathname.includes("/drive/")) {
      send(404, { error: { code: "MySiteNotFound", message: "Personal site not yet provisioned" } });
      return;
    }
    if (url.pathname === "/v1.0/me/sendMail") {
      send(404, { error: { code: "MailboxNotEnabledForRESTAPI", message: "Mailbox warming up" } });
      return;
    }
    if (url.pathname === "/v1.0/chats") {
      send(503, { error: { code: "ServiceUnavailable", message: "Teams provisioning in progress" } });
      return;
    }
    send(404, { error: { code: "NotFound" } });
  });

  try {
    const manifest = await seedTenantContent({
      aliceToken: "alice-token",
      bobUpn: "bob@contoso.onmicrosoft.com",
      graphBaseUrl: mock.url,
      log: () => {},
    });
    assert.equal(manifest.files.every((f) => f.status === "warming_up"), true);
    assert.equal(manifest.emails.every((e) => e.status === "warming_up"), true);
    assert.equal(manifest.teams.status, "warming_up");
  } finally {
    await mock.close();
  }
});

test("GivenErrorResponses_WhenClassified_classifySeedError_DistinguishesWarmupFromAuthErrors", () => {
  assert.equal(
    classifySeedError(404, { error: { code: "MailboxNotEnabledForRESTAPI", message: "No mailbox" } }).status,
    "warming_up",
  );
  assert.equal(
    classifySeedError(403, { error: { code: "Authorization_RequestDenied", message: "Missing scope" } }).status,
    "error",
  );
  const docs = buildSyntheticDocuments();
  assert.equal(docs.length, 4);
  assert.equal(docs.filter((d) => d.shareWithAgent).length, 2);
  assert.equal(docs.filter((d) => !d.shareWithAgent && !d.shareWithBob).length, 1);
});

test("GivenExistingProjectKestrelGroupChat_WhenReRun_seedTenantContent_ReusesChatWithoutCreatingDuplicate", async () => {
  let postChatCalls = 0;
  let postMsgCalls = 0;
  const mock = await startMockServer((req, res) => {
    const url = new URL(req.url, "http://127.0.0.1");
    const send = (status, data) => {
      res.writeHead(status, { "content-type": "application/json" });
      res.end(JSON.stringify(data));
    };
    if (url.pathname === "/v1.0/me") {
      send(200, { id: "alice-oid", displayName: "Alice", userPrincipalName: "alice@contoso.onmicrosoft.com" });
      return;
    }
    if (url.pathname.startsWith("/v1.0/users/bob")) {
      send(200, { id: "bob-oid", displayName: "Bob", userPrincipalName: "bob@contoso.onmicrosoft.com" });
      return;
    }
    if (url.pathname === "/v1.0/me/chats" && req.method === "GET") {
      send(200, {
        value: [{ id: "existing-chat-1", chatType: "group", topic: "Project Kestrel Core Team" }],
      });
      return;
    }
    if (url.pathname === "/v1.0/chats/existing-chat-1/members" && req.method === "GET") {
      send(200, { value: [{ userId: "alice-oid" }, { userId: "bob-oid" }] });
      return;
    }
    if (url.pathname === "/v1.0/chats/existing-chat-1/messages" && req.method === "GET") {
      send(200, { value: [{ id: "existing-msg-1", messageType: "message", body: { content: "Already seeded" } }] });
      return;
    }
    if (url.pathname === "/v1.0/chats" && req.method === "POST") {
      postChatCalls += 1;
      send(201, { id: "duplicate-chat" });
      return;
    }
    if (url.pathname.endsWith("/messages") && req.method === "POST") {
      postMsgCalls += 1;
      send(201, { id: "dup-msg" });
      return;
    }
    send(404, { error: { code: "NotFound" } });
  });

  try {
    const manifest = await seedTenantContent({
      aliceToken: "alice-token",
      bobUpn: "bob@contoso.onmicrosoft.com",
      skipFiles: true,
      skipEmails: true,
      graphBaseUrl: mock.url,
      log: () => {},
    });
    assert.equal(postChatCalls, 0);
    assert.equal(postMsgCalls, 0);
    assert.equal(manifest.teams.status, "ok");
    assert.equal(manifest.teams.reused, true);
    assert.equal(manifest.teams.chatId, "existing-chat-1");
  } finally {
    await mock.close();
  }
});
