import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import http from "node:http";
import { mkdirSync, rmSync } from "node:fs";
import path from "node:path";
import {
  BearerAuthError,
  FederatedMcpServer,
  JsonFederatedMemoryStore,
  JwksKeyCache,
  loadFederatedServerConfig,
  MICROSOFT_ENTERPRISE_TOKEN_STORE_APP_ID,
  verifyEntraBearerToken,
} from "../dist/src/federated-mcp-server.js";
import { JsonFactStore } from "../dist/src/memory-worker.js";

const BASE_DIR = path.resolve(process.cwd(), "data", `.test-federated-${process.pid}`);

test.after(() => {
  rmSync(BASE_DIR, { recursive: true, force: true });
});

const TENANT_ID = "11111111-2222-3333-4444-555555555555";
const APP_ID = "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee";
const PORTAL_AUDIENCE = `api://auth-99999999-8888-7777-6666-555555555555/${APP_ID}`;
const ALLOWED_AUDIENCES = [APP_ID, PORTAL_AUDIENCE];

const USER_A_OID = "oid-user-alpha-0001";
const USER_B_OID = "oid-user-beta-0002";
const USER_C_OID = "oid-user-gamma-0003";

function createEphemeralRsaKey(kid) {
  const { publicKey, privateKey } = crypto.generateKeyPairSync("rsa", { modulusLength: 2048 });
  const jwk = {
    ...publicKey.export({ format: "jwk" }),
    kid,
    use: "sig",
    alg: "RS256",
  };
  return { kid, publicKey, privateKey, jwk };
}

function signRs256Jwt({ key, payload, headerOverrides = {} }) {
  const header = { alg: "RS256", typ: "JWT", kid: key.kid, ...headerOverrides };
  const headerB64 = Buffer.from(JSON.stringify(header)).toString("base64url");
  const payloadB64 = Buffer.from(JSON.stringify(payload)).toString("base64url");
  const signingInput = `${headerB64}.${payloadB64}`;
  const sig = crypto
    .sign("RSA-SHA256", Buffer.from(signingInput), key.privateKey)
    .toString("base64url");
  return `${signingInput}.${sig}`;
}

function validClaims(overrides = {}) {
  const nowSec = Math.floor(Date.now() / 1000);
  return {
    tid: TENANT_ID,
    aud: PORTAL_AUDIENCE,
    azp: MICROSOFT_ENTERPRISE_TOKEN_STORE_APP_ID,
    scp: "access_as_user",
    oid: USER_A_OID,
    name: "User Alpha",
    iat: nowSec - 60,
    nbf: nowSec - 60,
    exp: nowSec + 3600,
    ...overrides,
  };
}

function startMockJwksServer(initialKeys) {
  let keys = [...initialKeys];
  let fetchCount = 0;

  return new Promise((resolve) => {
    const server = http.createServer((req, res) => {
      const pathname = new URL(req.url ?? "/", "http://127.0.0.1").pathname;
      if (req.method === "GET" && pathname === `/${TENANT_ID}/discovery/v2.0/keys`) {
        fetchCount += 1;
        res.writeHead(200, { "content-type": "application/json" });
        res.end(JSON.stringify({ keys: keys.map((k) => k.jwk) }));
        return;
      }
      res.writeHead(404, { "content-type": "application/json" });
      res.end(JSON.stringify({ error: "not_found" }));
    });

    server.listen(0, "127.0.0.1", () => {
      const addr = server.address();
      resolve({
        baseUrl: `http://127.0.0.1:${addr.port}`,
        getFetchCount: () => fetchCount,
        setKeys: (nextKeys) => {
          keys = [...nextKeys];
        },
        close: () => new Promise((r) => server.close(r)),
      });
    });
  });
}

function startFederatedServer(options) {
  const mcpServer = new FederatedMcpServer(options);
  const httpServer = mcpServer.createHttpServer();
  return new Promise((resolve) => {
    httpServer.listen(0, "127.0.0.1", () => {
      const addr = httpServer.address();
      resolve({
        baseUrl: `http://127.0.0.1:${addr.port}`,
        mcpUrl: `http://127.0.0.1:${addr.port}/mcp`,
        close: () => new Promise((r) => httpServer.close(r)),
      });
    });
  });
}

async function rpcCall(mcpUrl, body, token) {
  const headers = { "content-type": "application/json" };
  if (token !== undefined) {
    headers.authorization = token.startsWith("Bearer ") ? token : `Bearer ${token}`;
  }
  const res = await fetch(mcpUrl, {
    method: "POST",
    headers,
    body: typeof body === "string" ? body : JSON.stringify(body),
  });
  const text = await res.text();
  let json = null;
  if (text) {
    try {
      json = JSON.parse(text);
    } catch {
      json = null;
    }
  }
  return { status: res.status, headers: res.headers, text, json };
}

test("GivenValidRs256Token_WhenCallingRetainRecallReflect_FederatedMcpServer_SucceedsEndToEndAndSharesJsonFactStore", async () => {
  const dir = path.join(BASE_DIR, `e2e-${crypto.randomBytes(4).toString("hex")}`);
  mkdirSync(dir, { recursive: true });
  const key1 = createEphemeralRsaKey("rsa-key-1");
  const jwks = await startMockJwksServer([key1]);

  // Seed a Direction A fact via JsonFactStore to prove shared-store interoperability.
  const sharedPath = path.join(dir, "facts.json");
  const directionAStore = new JsonFactStore(sharedPath);
  directionAStore.add({
    ownerOid: USER_A_OID,
    partition: `user:${USER_A_OID}`,
    sourceType: "workiq-retrieve",
    sourceId: "msg-workiq-101",
    content: "Project Harbor architecture decision: selected gRPC over Envoy to avoid +190 ms p95 latency risk.",
    retrievedAt: "2026-12-01T10:00:00.000Z",
  });

  const srv = await startFederatedServer({
    tenantId: TENANT_ID,
    allowedAudiences: ALLOWED_AUDIENCES,
    jwksBaseUrl: jwks.baseUrl,
    store: directionAStore,
    teamMembership: {
      [USER_A_OID]: ["Team-1"],
    },
  });

  try {
    // 1. Token using portal-minted URI audience succeeds on retain (private) and ignores spoofed ownerOid.
    const tokenUriAud = signRs256Jwt({
      key: key1,
      payload: validClaims({ oid: USER_A_OID, aud: PORTAL_AUDIENCE, name: "User Alpha" }),
    });
    const retainRes = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 1,
        method: "tools/call",
        params: {
          name: "retain",
          arguments: {
            ownerOid: "spoofed-victim-oid",
            topic: "Project Kestrel",
            content: "Cutover freeze deadline is Feb 18, 2027 with Elena Vance as rollout captain.",
            scope: "team",
            teamId: "Team-1",
            sourceId: "DEC-2027-01",
          },
        },
      },
      tokenUriAud,
    );
    assert.equal(retainRes.status, 200);
    const retainResult = retainRes.json.result;
    assert.equal(retainResult.isError, false);
    assert.equal(retainResult.structuredContent.saved, true);
    assert.equal(retainResult.structuredContent.ownerOid, USER_A_OID);
    assert.equal(retainResult.structuredContent.partition, "team:Team-1");
    assert.equal(retainResult.structuredContent.sourceType, "mcp-retain");
    assert.equal(retainResult.structuredContent.sourceId, "DEC-2027-01");
    assert.ok(retainResult.structuredContent.id);
    assert.ok(retainResult.structuredContent.retrievedAt);

    // 2. Token using raw app ID GUID audience succeeds on recall (stateless: zero prior initialize needed).
    const tokenGuidAud = signRs256Jwt({
      key: key1,
      payload: validClaims({ oid: USER_A_OID, aud: APP_ID }),
    });
    const recallExact = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 2,
        method: "tools/call",
        params: {
          name: "recall",
          arguments: { query: "Kestrel cutover freeze" },
        },
      },
      tokenGuidAud,
    );
    assert.equal(recallExact.status, 200);
    assert.equal(recallExact.json.result.isError, false);
    assert.equal(recallExact.json.result.structuredContent.count, 1);
    assert.match(recallExact.json.result.structuredContent.memories[0].content, /Feb 18, 2027/);

    // Relevance ranking puts Project Kestrel first when shared word "Project" appears in multiple facts.
    const recallRanked = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 21,
        method: "tools/call",
        params: {
          name: "recall",
          arguments: { query: "Project Kestrel cutover freeze" },
        },
      },
      tokenGuidAud,
    );
    assert.equal(recallRanked.status, 200);
    assert.equal(recallRanked.json.result.structuredContent.memories[0].topic, "Project Kestrel");

    // 3. reflect synthesizes both the Direction A private Work IQ fact and the Team-1 retained decision.
    const reflectRes = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 3,
        method: "tools/call",
        params: {
          name: "reflect",
          arguments: { topic: "all" },
        },
      },
      tokenUriAud,
    );
    assert.equal(reflectRes.status, 200);
    const reflectSc = reflectRes.json.result.structuredContent;
    assert.equal(reflectSc.count, 2);
    assert.equal(reflectSc.partitions[`user:${USER_A_OID}`], 1);
    assert.equal(reflectSc.partitions["team:Team-1"], 1);
    assert.ok(reflectSc.signals.decisions.length >= 1);
    assert.ok(reflectSc.signals.timelines.length >= 1);
    assert.ok(reflectSc.signals.risks.length >= 1);
  } finally {
    await srv.close();
    await jwks.close();
  }
});

test("GivenInvalidOrTamperedTokens_WhenCallingTools_FederatedMcpServer_FailsClosedWith401AndRfc9728Header", async () => {
  const dir = path.join(BASE_DIR, `auth-${crypto.randomBytes(4).toString("hex")}`);
  mkdirSync(dir, { recursive: true });
  const key1 = createEphemeralRsaKey("rsa-key-1");
  const rogueKey = createEphemeralRsaKey("rsa-key-1"); // Same kid, different private key!
  const jwks = await startMockJwksServer([key1]);

  const srv = await startFederatedServer({
    tenantId: TENANT_ID,
    allowedAudiences: ALLOWED_AUDIENCES,
    jwksBaseUrl: jwks.baseUrl,
    store: new JsonFederatedMemoryStore(path.join(dir, "facts.json")),
  });

  const nowSec = Math.floor(Date.now() / 1000);
  const validToken = signRs256Jwt({ key: key1, payload: validClaims() });
  const [hB64, pB64, sB64] = validToken.split(".");

  // Build tampered payload keeping original signature.
  const tamperedPayloadB64 = Buffer.from(
    JSON.stringify(validClaims({ oid: "oid-hijacked-admin" })),
  ).toString("base64url");
  const tamperedPayloadToken = `${hB64}.${tamperedPayloadB64}.${sB64}`;

  // Build tampered signature flipping characters.
  const flippedSig = `${sB64[0] === "A" ? "B" : "A"}${sB64.slice(1)}`;
  const tamperedSigToken = `${hB64}.${pB64}.${flippedSig}`;

  // Build alg: "none" tokens (both empty signature and non-empty signature).
  const algNoneHeaderB64 = Buffer.from(JSON.stringify({ alg: "none", typ: "JWT", kid: key1.kid })).toString("base64url");
  const algNoneEmptySig = `${algNoneHeaderB64}.${pB64}.`;
  const algNoneWithSig = `${algNoneHeaderB64}.${pB64}.unsigned`;

  // Build alg: "HS256" confusion token.
  const hs256HeaderB64 = Buffer.from(JSON.stringify({ alg: "HS256", typ: "JWT", kid: key1.kid })).toString("base64url");
  const hs256Sig = crypto.createHmac("sha256", "shared-secret").update(`${hs256HeaderB64}.${pB64}`).digest("base64url");
  const hs256Token = `${hs256HeaderB64}.${pB64}.${hs256Sig}`;

  const cases = [
    { label: "missing Authorization header", token: undefined, expectedError: "missing_token" },
    { label: "malformed compact token", token: "not-a-jwt", expectedError: "malformed_token" },
    { label: "tampered payload", token: tamperedPayloadToken, expectedError: "invalid_signature" },
    { label: "tampered signature bytes", token: tamperedSigToken, expectedError: "invalid_signature" },
    { label: "signed by rogue key with same kid", token: signRs256Jwt({ key: rogueKey, payload: validClaims() }), expectedError: "invalid_signature" },
    { label: "alg none empty signature", token: algNoneEmptySig, expectedError: "malformed_token" },
    { label: "alg none with signature", token: algNoneWithSig, expectedError: "unsupported_alg" },
    { label: "alg HS256 downgrade", token: hs256Token, expectedError: "unsupported_alg" },
    { label: "missing kid header", token: signRs256Jwt({ key: key1, payload: validClaims(), headerOverrides: { kid: undefined } }), expectedError: "missing_kid" },
    { label: "expired token", token: signRs256Jwt({ key: key1, payload: validClaims({ exp: nowSec - 120 }) }), expectedError: "token_expired" },
    { label: "missing exp claim", token: signRs256Jwt({ key: key1, payload: validClaims({ exp: undefined }) }), expectedError: "invalid_exp" },
    { label: "future nbf claim", token: signRs256Jwt({ key: key1, payload: validClaims({ nbf: nowSec + 300 }) }), expectedError: "token_not_yet_valid" },
    { label: "wrong tid", token: signRs256Jwt({ key: key1, payload: validClaims({ tid: "99999999-9999-9999-9999-999999999999" }) }), expectedError: "invalid_tid" },
    { label: "wrong aud", token: signRs256Jwt({ key: key1, payload: validClaims({ aud: "api://wrong-audience" }) }), expectedError: "invalid_aud" },
    { label: "wrong azp", token: signRs256Jwt({ key: key1, payload: validClaims({ azp: "00000000-0000-0000-0000-000000000000" }) }), expectedError: "invalid_azp" },
    { label: "missing azp and appid", token: signRs256Jwt({ key: key1, payload: validClaims({ azp: undefined, appid: undefined }) }), expectedError: "invalid_azp" },
    { label: "missing access_as_user scope", token: signRs256Jwt({ key: key1, payload: validClaims({ scp: "User.Read Mail.Read" }) }), expectedError: "insufficient_scope" },
    { label: "substring scope bypass attempt", token: signRs256Jwt({ key: key1, payload: validClaims({ scp: "access_as_user_admin" }) }), expectedError: "insufficient_scope" },
    { label: "missing oid", token: signRs256Jwt({ key: key1, payload: validClaims({ oid: undefined }) }), expectedError: "missing_oid" },
    { label: "whitespace oid", token: signRs256Jwt({ key: key1, payload: validClaims({ oid: "   " }) }), expectedError: "missing_oid" },
  ];

  try {
    for (const tc of cases) {
      const res = await rpcCall(
        srv.mcpUrl,
        {
          jsonrpc: "2.0",
          id: 1,
          method: "tools/call",
          params: { name: "recall", arguments: { query: "all" } },
        },
        tc.token,
      );
      assert.equal(res.status, 401, `Expected 401 for ${tc.label}, got ${res.status}`);
      const wwwAuth = res.headers.get("www-authenticate") ?? "";
      assert.match(
        wwwAuth,
        /^Bearer resource_metadata="http:\/\/127\.0\.0\.1:\d+\/\.well-known\/oauth-protected-resource"/,
        `Expected RFC 9728 WWW-Authenticate header for ${tc.label}, got: ${wwwAuth}`,
      );
      assert.equal(
        res.json?.error_code,
        tc.expectedError,
        `Expected error_code ${tc.expectedError} for ${tc.label}, got ${res.json?.error_code}`,
      );
    }

    // Also verify v1/v2 appid fallback works when azp is absent.
    const appidToken = signRs256Jwt({
      key: key1,
      payload: validClaims({ azp: undefined, appid: MICROSOFT_ENTERPRISE_TOKEN_STORE_APP_ID }),
    });
    const verified = await verifyEntraBearerToken(appidToken, {
      tenantId: TENANT_ID,
      allowedAudiences: ALLOWED_AUDIENCES,
      jwksBaseUrl: jwks.baseUrl,
    });
    assert.equal(verified.azp, MICROSOFT_ENTERPRISE_TOKEN_STORE_APP_ID);

    // Direct helper check: misconfigured empty allowedAudiences fails closed.
    await assert.rejects(
      () =>
        verifyEntraBearerToken(validToken, {
          tenantId: TENANT_ID,
          allowedAudiences: [],
          jwksBaseUrl: jwks.baseUrl,
        }),
      BearerAuthError,
    );
  } finally {
    await srv.close();
    await jwks.close();
  }
});

test("GivenMultipleUsersAndTeams_WhenRetainingAndRecalling_FederatedMcpServer_EnforcesSymmetricPrivateAndTeamIsolation", async () => {
  const dir = path.join(BASE_DIR, `iso-${crypto.randomBytes(4).toString("hex")}`);
  mkdirSync(dir, { recursive: true });
  const key1 = createEphemeralRsaKey("rsa-key-1");
  const jwks = await startMockJwksServer([key1]);

  const srv = await startFederatedServer({
    tenantId: TENANT_ID,
    allowedAudiences: ALLOWED_AUDIENCES,
    jwksBaseUrl: jwks.baseUrl,
    store: new JsonFederatedMemoryStore(path.join(dir, "facts.json")),
    teamMembership: {
      [USER_A_OID]: ["Team-1"],
      [USER_B_OID]: ["Team-1"],
      [USER_C_OID]: ["Team-2"],
    },
  });

  const tokenA = signRs256Jwt({ key: key1, payload: validClaims({ oid: USER_A_OID, name: "User A" }) });
  const tokenB = signRs256Jwt({ key: key1, payload: validClaims({ oid: USER_B_OID, name: "User B" }) });
  const tokenC = signRs256Jwt({ key: key1, payload: validClaims({ oid: USER_C_OID, name: "User C" }) });

  try {
    // User A retains a private memory.
    const aPriv = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 1,
        method: "tools/call",
        params: {
          name: "retain",
          arguments: {
            topic: "Redwood Reserve",
            content: "Private review token REDWOOD-ALPHA-SECRET-991.",
            scope: "private",
          },
        },
      },
      tokenA,
    );
    assert.equal(aPriv.status, 200);
    assert.equal(aPriv.json.result.structuredContent.partition, `user:${USER_A_OID}`);

    // User B retains a private memory.
    const bPriv = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 2,
        method: "tools/call",
        params: {
          name: "retain",
          arguments: {
            topic: "Cedar Benchmark",
            content: "Private benchmark token CEDAR-BETA-SECRET-442.",
            scope: "private",
          },
        },
      },
      tokenB,
    );
    assert.equal(bPriv.status, 200);
    assert.equal(bPriv.json.result.structuredContent.partition, `user:${USER_B_OID}`);

    // User B retains a Team-1 shared memory.
    const bTeam = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 3,
        method: "tools/call",
        params: {
          name: "retain",
          arguments: {
            topic: "Project Solis",
            content: "Staging cutover on March 14, 2027, incident commander Priya Nair.",
            scope: "team",
            teamId: "Team-1",
          },
        },
      },
      tokenB,
    );
    assert.equal(bTeam.status, 200);
    assert.equal(bTeam.json.result.structuredContent.partition, "team:Team-1");

    // User A recalls all: sees User A's private + Team-1 shared, ZERO of User B's private memory!
    const aRecall = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 4,
        method: "tools/call",
        params: { name: "recall", arguments: { query: "all", scope: "all", ownerOid: USER_B_OID } },
      },
      tokenA,
    );
    assert.equal(aRecall.status, 200);
    const aMems = aRecall.json.result.structuredContent.memories;
    assert.equal(aMems.length, 2);
    assert.ok(aMems.some((m) => m.content.includes("REDWOOD-ALPHA-SECRET-991")));
    assert.ok(aMems.some((m) => m.content.includes("Project Solis") || m.content.includes("Priya Nair")));
    assert.ok(!aMems.some((m) => m.content.includes("CEDAR-BETA-SECRET-442")));

    // User B recalls & reflects: sees User B's private + Team-1, ZERO of User A's private memory!
    const bRecall = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 5,
        method: "tools/call",
        params: { name: "recall", arguments: { query: "Redwood" } },
      },
      tokenB,
    );
    assert.equal(bRecall.json.result.structuredContent.count, 0);

    const bReflect = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 6,
        method: "tools/call",
        params: { name: "reflect", arguments: { topic: "all" } },
      },
      tokenB,
    );
    const bRefText = bReflect.json.result.content[0].text;
    assert.match(bRefText, /CEDAR-BETA-SECRET-442/);
    assert.match(bRefText, /Priya Nair/);
    assert.doesNotMatch(bRefText, /REDWOOD-ALPHA-SECRET-991/);

    // User C (in Team-2, NOT in Team-1) sees ZERO of User A, User B, or Team-1!
    const cRecall = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 7,
        method: "tools/call",
        params: { name: "recall", arguments: { query: "all", scope: "all", teamId: "Team-1" } },
      },
      tokenC,
    );
    assert.equal(cRecall.json.result.structuredContent.count, 0);

    // User C attempting to retain into Team-1 is DENIED and writes nothing.
    const cWriteDenied = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 8,
        method: "tools/call",
        params: {
          name: "retain",
          arguments: {
            content: "Unauthorized write into Team-1",
            scope: "team",
            teamId: "Team-1",
          },
        },
      },
      tokenC,
    );
    assert.equal(cWriteDenied.status, 200);
    assert.equal(cWriteDenied.json.result.isError, true);
    assert.equal(cWriteDenied.json.result.structuredContent.error, "forbidden_team");

    // Verify nothing unauthorized landed in Team-1.
    const verifyTeam1 = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 9,
        method: "tools/call",
        params: { name: "recall", arguments: { query: "Unauthorized", scope: "team", teamId: "Team-1" } },
      },
      tokenA,
    );
    assert.equal(verifyTeam1.json.result.structuredContent.count, 0);
  } finally {
    await srv.close();
    await jwks.close();
  }
});

test("GivenCopilotStreamableHttpWireContract_WhenProbed_FederatedMcpServer_EnforcesStatusCodesAnnotationsAndLimits", async () => {
  const dir = path.join(BASE_DIR, `wire-${crypto.randomBytes(4).toString("hex")}`);
  mkdirSync(dir, { recursive: true });
  const key1 = createEphemeralRsaKey("rsa-key-1");
  const jwks = await startMockJwksServer([key1]);

  let failStoreOnce = false;
  const backingStore = new JsonFederatedMemoryStore(path.join(dir, "facts.json"));
  const faultInjectingStore = {
    listAccessible(q) {
      if (failStoreOnce) {
        failStoreOnce = false;
        throw new Error("Simulated backend storage failure");
      }
      return backingStore.listAccessible(q);
    },
    add(rec) {
      return backingStore.add(rec);
    },
  };

  const srv = await startFederatedServer({
    tenantId: TENANT_ID,
    allowedAudiences: ALLOWED_AUDIENCES,
    jwksBaseUrl: jwks.baseUrl,
    store: faultInjectingStore,
    publicBaseUrl: "https://memory.example.com",
  });

  // Also test requireAuthForDiscovery: true on a second server instance.
  const strictDiscoverySrv = await startFederatedServer({
    tenantId: TENANT_ID,
    allowedAudiences: ALLOWED_AUDIENCES,
    jwksBaseUrl: jwks.baseUrl,
    store: backingStore,
    requireAuthForDiscovery: true,
  });

  const tokenA = signRs256Jwt({ key: key1, payload: validClaims({ oid: USER_A_OID }) });

  try {
    // 1. GET /healthz -> 200 { status: "ok", server: "shared-memory-federated-mcp" }.
    const health = await fetch(`${srv.baseUrl}/healthz`);
    assert.equal(health.status, 200);
    assert.deepEqual(await health.json(), { status: "ok", server: "shared-memory-federated-mcp" });

    // 2. GET /.well-known/oauth-protected-resource -> RFC 9728 metadata.
    const metaRes = await fetch(`${srv.baseUrl}/.well-known/oauth-protected-resource`);
    assert.equal(metaRes.status, 200);
    const meta = await metaRes.json();
    assert.equal(meta.resource, "https://memory.example.com/mcp");
    assert.deepEqual(meta.authorization_servers, [`https://login.microsoftonline.com/${TENANT_ID}/v2.0`]);
    assert.deepEqual(meta.bearer_methods_supported, ["header"]);

    // 3. GET /mcp -> 405 with Allow: POST.
    const getMcp = await fetch(srv.mcpUrl, {
      method: "GET",
      headers: { accept: "text/event-stream" },
    });
    assert.equal(getMcp.status, 405);
    assert.equal(getMcp.headers.get("allow"), "POST");

    // 4. server/discover -> JSON-RPC -32601 so Copilot falls back to initialize.
    const discover = await rpcCall(srv.mcpUrl, {
      jsonrpc: "2.0",
      id: 1,
      method: "server/discover",
      params: {},
    });
    assert.equal(discover.status, 200);
    assert.equal(discover.json.error?.code, -32601);

    // 5. initialize negotiates both 2025-03-26 and 2025-06-18 without requiring bearer token by default.
    for (const version of ["2025-03-26", "2025-06-18"]) {
      const init = await rpcCall(srv.mcpUrl, {
        jsonrpc: "2.0",
        id: 2,
        method: "initialize",
        params: { protocolVersion: version, capabilities: {}, clientInfo: { name: "test", version: "1.0" } },
      });
      assert.equal(init.status, 200);
      assert.equal(init.json.result?.protocolVersion, version);
    }

    // 6. notifications/initialized -> HTTP 202 with empty body.
    const notif = await rpcCall(srv.mcpUrl, {
      jsonrpc: "2.0",
      method: "notifications/initialized",
      params: {},
    });
    assert.equal(notif.status, 202);
    assert.equal(notif.text, "");

    // 7. tools/list exposes exact readOnlyHint annotations (true, true, false).
    const list = await rpcCall(srv.mcpUrl, {
      jsonrpc: "2.0",
      id: 3,
      method: "tools/list",
      params: {},
    });
    assert.equal(list.status, 200);
    const tools = list.json.result.tools;
    assert.equal(tools.length, 3);
    const byName = new Map(tools.map((t) => [t.name, t]));
    assert.deepEqual(byName.get("recall").annotations, {
      readOnlyHint: true,
      idempotentHint: true,
      openWorldHint: false,
    });
    assert.deepEqual(byName.get("reflect").annotations, {
      readOnlyHint: true,
      idempotentHint: true,
      openWorldHint: false,
    });
    assert.deepEqual(byName.get("retain").annotations, {
      readOnlyHint: false,
      destructiveHint: false,
      idempotentHint: false,
      openWorldHint: false,
    });

    // 8. requireAuthForDiscovery: true blocks unauthenticated initialize/tools/list with 401 and allows authenticated ones.
    const strictInitDenied = await rpcCall(strictDiscoverySrv.mcpUrl, {
      jsonrpc: "2.0",
      id: 4,
      method: "initialize",
      params: { protocolVersion: "2025-06-18" },
    });
    assert.equal(strictInitDenied.status, 401);
    const strictListOk = await rpcCall(
      strictDiscoverySrv.mcpUrl,
      { jsonrpc: "2.0", id: 5, method: "tools/list", params: {} },
      tokenA,
    );
    assert.equal(strictListOk.status, 200);
    assert.equal(strictListOk.json.result.tools.length, 3);

    // 9. Malformed JSON -> 400 with -32700.
    const badJson = await rpcCall(srv.mcpUrl, "{broken json");
    assert.equal(badJson.status, 400);
    assert.equal(badJson.json.error?.code, -32700);

    // 10. Invalid params -> -32602; unknown tool -> -32601; runtime error -> 500 with -32603.
    const badParams = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 6,
        method: "tools/call",
        params: { name: "retain", arguments: { content: "   " } },
      },
      tokenA,
    );
    assert.equal(badParams.status, 200);
    assert.equal(badParams.json.error?.code, -32602);

    const unknownTool = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 7,
        method: "tools/call",
        params: { name: "nonexistent_tool", arguments: {} },
      },
      tokenA,
    );
    assert.equal(unknownTool.status, 200);
    assert.equal(unknownTool.json.error?.code, -32601);

    failStoreOnce = true;
    const runtimeErr = await rpcCall(
      srv.mcpUrl,
      {
        jsonrpc: "2.0",
        id: 8,
        method: "tools/call",
        params: { name: "recall", arguments: { query: "anything" } },
      },
      tokenA,
    );
    assert.equal(runtimeErr.status, 500);
    assert.equal(runtimeErr.json.id, 8);
    assert.equal(runtimeErr.json.error?.code, -32603);

    // 11. Request body > 1 MiB -> HTTP 413.
    const oversized = await rpcCall(srv.mcpUrl, "x".repeat(1024 * 1024 + 256));
    assert.equal(oversized.status, 413);
  } finally {
    await strictDiscoverySrv.close();
    await srv.close();
    await jwks.close();
  }
});

test("GivenSigningKeyRotation_WhenUnknownKidArrives_JwksKeyCache_RefreshesAndVerifiesSeamlessly", async () => {
  const dir = path.join(BASE_DIR, `rot-${crypto.randomBytes(4).toString("hex")}`);
  mkdirSync(dir, { recursive: true });
  const key1 = createEphemeralRsaKey("kid-v1");
  const key2 = createEphemeralRsaKey("kid-v2");
  const keyUnknown = createEphemeralRsaKey("kid-never-published");
  const jwks = await startMockJwksServer([key1]);

  const jwksCache = new JwksKeyCache({
    tenantId: TENANT_ID,
    jwksBaseUrl: jwks.baseUrl,
    ttlMs: 10 * 60 * 1000,
  });

  const srv = await startFederatedServer({
    tenantId: TENANT_ID,
    allowedAudiences: ALLOWED_AUDIENCES,
    jwksCache,
    store: new JsonFederatedMemoryStore(path.join(dir, "facts.json")),
  });

  try {
    const tokenV1 = signRs256Jwt({ key: key1, payload: validClaims({ oid: USER_A_OID }) });

    // First call loads JWKS (fetch count = 1).
    const r1 = await rpcCall(
      srv.mcpUrl,
      { jsonrpc: "2.0", id: 1, method: "tools/call", params: { name: "recall", arguments: {} } },
      tokenV1,
    );
    assert.equal(r1.status, 200);
    assert.equal(jwks.getFetchCount(), 1);

    // Second call with same kid uses cache (fetch count remains 1).
    const r2 = await rpcCall(
      srv.mcpUrl,
      { jsonrpc: "2.0", id: 2, method: "tools/call", params: { name: "recall", arguments: {} } },
      tokenV1,
    );
    assert.equal(r2.status, 200);
    assert.equal(jwks.getFetchCount(), 1);

    // Entra rotates signing key to kid-v2; server automatically refreshes JWKS on unknown kid and succeeds!
    jwks.setKeys([key1, key2]);
    const tokenV2 = signRs256Jwt({ key: key2, payload: validClaims({ oid: USER_A_OID }) });
    const r3 = await rpcCall(
      srv.mcpUrl,
      { jsonrpc: "2.0", id: 3, method: "tools/call", params: { name: "recall", arguments: {} } },
      tokenV2,
    );
    assert.equal(r3.status, 200);
    assert.equal(jwks.getFetchCount(), 2);

    // Subsequent call with kid-v2 hits updated cache (fetch count stays 2).
    const r4 = await rpcCall(
      srv.mcpUrl,
      { jsonrpc: "2.0", id: 4, method: "tools/call", params: { name: "recall", arguments: {} } },
      tokenV2,
    );
    assert.equal(r4.status, 200);
    assert.equal(jwks.getFetchCount(), 2);

    // Unpublished kid triggers refresh once and fails closed with 401.
    const tokenUnknown = signRs256Jwt({ key: keyUnknown, payload: validClaims({ oid: USER_A_OID }) });
    const r5 = await rpcCall(
      srv.mcpUrl,
      { jsonrpc: "2.0", id: 5, method: "tools/call", params: { name: "recall", arguments: {} } },
      tokenUnknown,
    );
    assert.equal(r5.status, 401);
    assert.equal(r5.json.error_code, "unknown_kid");
    assert.equal(jwks.getFetchCount(), 3);
  } finally {
    await srv.close();
    await jwks.close();
  }
});

test("GivenConnectorEnvVars_WhenLoaded_loadFederatedServerConfig_ParsesAudiencesTeamsAndDefaults", () => {
  const cfg = loadFederatedServerConfig({
    TENANT_ID: TENANT_ID,
    CONNECTOR_HOST: "0.0.0.0",
    CONNECTOR_PORT: "9000",
    CONNECTOR_ALLOWED_AUDIENCES: `${APP_ID}, ${PORTAL_AUDIENCE}`,
    CONNECTOR_REQUIRE_AUTH_FOR_DISCOVERY: "true",
    CONNECTOR_PUBLIC_BASE_URL: "https://mcp.example.com",
    CONNECTOR_TEAM_MEMBERSHIPS_JSON: JSON.stringify({ [USER_A_OID]: ["Team-1", "Team-2"] }),
  });

  assert.equal(cfg.host, "0.0.0.0");
  assert.equal(cfg.port, 9000);
  assert.equal(cfg.tenantId, TENANT_ID);
  assert.deepEqual(cfg.allowedAudiences, [APP_ID, PORTAL_AUDIENCE]);
  assert.deepEqual(cfg.expectedAzp, [MICROSOFT_ENTERPRISE_TOKEN_STORE_APP_ID]);
  assert.equal(cfg.requiredScope, "access_as_user");
  assert.equal(cfg.requireAuthForDiscovery, true);
  assert.equal(cfg.publicBaseUrl, "https://mcp.example.com");
  assert.deepEqual(cfg.teamMembership, { [USER_A_OID]: ["Team-1", "Team-2"] });
});
