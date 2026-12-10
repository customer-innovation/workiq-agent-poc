import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import http from "node:http";
import { mkdirSync, readFileSync, rmSync, statSync } from "node:fs";
import path from "node:path";
import {
  bootstrapTenant,
  createMemorySecretStore,
  GRAPH_APP_ID,
  resolveTenantIdFromDomain,
  WORKIQ_APP_ID,
} from "../scripts/bootstrap-tenant.mjs";

const BASE_DIR = path.resolve(process.cwd(), "data", `.test-bootstrap-${process.pid}`);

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

function createMockGraphState() {
  const state = {
    tenantId: "11111111-2222-3333-4444-555555555555",
    domain: "contoso.onmicrosoft.com",
    adminUser: { id: "admin-oid-001", userPrincipalName: "admin@contoso.onmicrosoft.com" },
    apps: new Map(),
    sps: new Map(),
    users: new Map(),
    grants: new Map(),
    appRoleAssignments: new Map(),
    addPasswordCalls: [],
    patchGrantCalls: [],
    bpSpAttempts: 0,
  };

  // Seed Microsoft Graph SP with scopes and app roles.
  state.sps.set("graph-sp-id", {
    id: "graph-sp-id",
    appId: GRAPH_APP_ID,
    displayName: "Microsoft Graph",
    oauth2PermissionScopes: [
      "offline_access",
      "User.Read",
      "openid",
      "profile",
      "Files.Read.All",
      "Sites.Read.All",
      "Mail.Read",
      "People.Read.All",
      "OnlineMeetingTranscript.Read.All",
      "Chat.Read",
      "ChannelMessage.Read.All",
      "ExternalItem.Read.All",
    ].map((value, i) => ({ id: `gscope-${i}`, value })),
    appRoles: [
      "AgentIdentityBlueprint.Create",
      "AgentIdentityBlueprint.ReadWrite.All",
      "AgentIdentityBlueprint.AddRemoveCreds.All",
      "AgentIdentityBlueprint.UpdateAuthProperties.All",
      "AgentIdentityBlueprintPrincipal.Create",
      "AgentIdentityBlueprintPrincipal.ReadWrite.All",
      "AgentIdentity.Create.All",
      "AgentIdentity.ReadWrite.All",
      "AgentIdUser.ReadWrite.All",
      "AgentIdUser.ReadWrite.IdentityParentedBy",
      "Application.ReadWrite.All",
      "DelegatedPermissionGrant.ReadWrite.All",
      "Directory.Read.All",
    ].map((value, i) => ({ id: `grole-${i}`, value })),
  });

  state.users.set(state.adminUser.userPrincipalName, state.adminUser);
  return state;
}

function createGraphMockHandler(state) {
  let seq = 1;
  const nextId = (prefix) => `${prefix}-${seq++}`;

  return async (req, res) => {
    const url = new URL(req.url, "http://127.0.0.1");
    const chunks = [];
    for await (const c of req) chunks.push(c);
    const rawBody = Buffer.concat(chunks).toString("utf8");
    const body = rawBody && req.headers["content-type"]?.includes("json") ? JSON.parse(rawBody) : null;

    const send = (status, data) => {
      res.writeHead(status, { "content-type": "application/json" });
      res.end(data === null ? "" : JSON.stringify(data));
    };

    // OAuth token endpoint (client_credentials)
    if (url.pathname.endsWith("/oauth2/v2.0/token") && req.method === "POST") {
      const form = new URLSearchParams(rawBody);
      const clientId = form.get("client_id");
      send(200, {
        access_token: `mock-app-token-for-${clientId}`,
        token_type: "Bearer",
        expires_in: 3600,
      });
      return;
    }

    // OpenID discovery
    if (url.pathname.endsWith("/.well-known/openid-configuration") && req.method === "GET") {
      send(200, { issuer: `https://login.microsoftonline.com/${state.tenantId}/v2.0` });
      return;
    }

    // /v1.0/me
    if (url.pathname === "/v1.0/me" && req.method === "GET") {
      send(200, state.adminUser);
      return;
    }

    // /v1.0/organization
    if (url.pathname === "/v1.0/organization" && req.method === "GET") {
      send(200, {
        value: [{ id: state.tenantId, verifiedDomains: [{ name: state.domain, isInitial: true }] }],
      });
      return;
    }

    // /v1.0/servicePrincipals GET / POST
    if (url.pathname === "/v1.0/servicePrincipals" && req.method === "GET") {
      const filter = url.searchParams.get("$filter") ?? "";
      let items = [...state.sps.values()];
      const appIdMatch = /appId eq '([^']+)'/.exec(filter);
      const nameMatch = /displayName eq '([^']+)'/.exec(filter);
      if (appIdMatch) items = items.filter((sp) => sp.appId === appIdMatch[1]);
      if (nameMatch) items = items.filter((sp) => sp.displayName === nameMatch[1]);
      send(200, { value: items });
      return;
    }

    if (url.pathname === "/v1.0/servicePrincipals" && req.method === "POST") {
      const id = nextId("sp");
      const sp = {
        id,
        appId: body.appId,
        displayName: body.appId === WORKIQ_APP_ID ? "Work IQ" : `SP-${body.appId}`,
        ...(body.appId === WORKIQ_APP_ID
          ? {
              oauth2PermissionScopes: [
                { id: "wiq-ask", value: "WorkIQAgent.Ask" },
                { id: "wiq-read", value: "WorkIQ.Read" },
                { id: "wiq-act", value: "WorkIQ.Act" },
              ],
            }
          : {}),
      };
      state.sps.set(id, sp);
      send(201, sp);
      return;
    }

    // BlueprintPrincipal (simulate 1 transient 404 propagation delay before succeeding)
    if (
      url.pathname === "/v1.0/servicePrincipals/microsoft.graph.agentIdentityBlueprintPrincipal" &&
      req.method === "POST"
    ) {
      state.bpSpAttempts += 1;
      if (state.bpSpAttempts === 1) {
        send(404, { error: { code: "Request_ResourceNotFound", message: "Propagating" } });
        return;
      }
      const sp = { id: nextId("bpsp"), appId: body.appId, displayName: "BlueprintPrincipal" };
      state.sps.set(sp.id, sp);
      send(201, sp);
      return;
    }

    // AgentIdentity
    if (url.pathname === "/v1.0/servicePrincipals/microsoft.graph.agentIdentity" && req.method === "POST") {
      const sp = { id: nextId("aisp"), appId: nextId("ai-app"), displayName: body.displayName };
      state.sps.set(sp.id, sp);
      send(201, sp);
      return;
    }

    // AppRoleAssignments
    const roleMatch = /^\/v1\.0\/servicePrincipals\/([^/]+)\/appRoleAssignments$/.exec(url.pathname);
    if (roleMatch) {
      const spId = roleMatch[1];
      if (req.method === "GET") {
        send(200, { value: state.appRoleAssignments.get(spId) ?? [] });
        return;
      }
      if (req.method === "POST") {
        const list = state.appRoleAssignments.get(spId) ?? [];
        const rec = { id: nextId("ara"), ...body };
        list.push(rec);
        state.appRoleAssignments.set(spId, list);
        send(201, rec);
        return;
      }
    }

    // /v1.0/applications GET / POST
    if (url.pathname === "/v1.0/applications" && req.method === "GET") {
      const filter = url.searchParams.get("$filter") ?? "";
      const nameMatch = /displayName eq '([^']+)'/.exec(filter);
      let items = [...state.apps.values()];
      if (nameMatch) items = items.filter((a) => a.displayName === nameMatch[1]);
      send(200, { value: items });
      return;
    }

    if (url.pathname === "/v1.0/applications" && req.method === "POST") {
      const app = { id: nextId("app-obj"), appId: nextId("app-id"), ...body };
      state.apps.set(app.id, app);
      send(201, app);
      return;
    }

    if (
      url.pathname === "/v1.0/applications/microsoft.graph.agentIdentityBlueprint" &&
      req.method === "POST"
    ) {
      const bp = { id: nextId("bp-obj"), appId: nextId("bp-app"), displayName: body.displayName };
      state.apps.set(bp.id, bp);
      send(201, bp);
      return;
    }

    const addPwMatch = /^\/v1\.0\/applications\/([^/]+)\/addPassword$/.exec(url.pathname);
    if (addPwMatch && req.method === "POST") {
      state.addPasswordCalls.push(addPwMatch[1]);
      send(200, { keyId: nextId("pw"), secretText: `secret_${addPwMatch[1]}_${seq}` });
      return;
    }

    const delAppMatch = /^\/v1\.0\/applications\/([^/]+)$/.exec(url.pathname);
    if (delAppMatch && req.method === "DELETE") {
      state.apps.delete(delAppMatch[1]);
      send(204, null);
      return;
    }

    // /v1.0/users lookup & AgentUser creation
    if (url.pathname === "/v1.0/users/microsoft.graph.agentUser" && req.method === "POST") {
      const u = {
        id: nextId("agent-user-oid"),
        userPrincipalName: body.userPrincipalName,
        displayName: body.displayName,
      };
      state.users.set(u.userPrincipalName, u);
      send(201, u);
      return;
    }

    const userLookup = /^\/v1\.0\/users\/([^/]+)$/.exec(url.pathname);
    if (userLookup && req.method === "GET") {
      const key = decodeURIComponent(userLookup[1]);
      const found = state.users.get(key);
      if (found) send(200, found);
      else send(404, { error: { code: "Request_ResourceNotFound" } });
      return;
    }

    // /v1.0/oauth2PermissionGrants GET / POST / PATCH
    if (url.pathname === "/v1.0/oauth2PermissionGrants" && req.method === "GET") {
      const filter = url.searchParams.get("$filter") ?? "";
      const cMatch = /clientId eq '([^']+)'/.exec(filter);
      const rMatch = /resourceId eq '([^']+)'/.exec(filter);
      let list = [...state.grants.values()];
      if (cMatch) list = list.filter((g) => g.clientId === cMatch[1]);
      if (rMatch) list = list.filter((g) => g.resourceId === rMatch[1]);
      send(200, { value: list });
      return;
    }

    if (url.pathname === "/v1.0/oauth2PermissionGrants" && req.method === "POST") {
      if (state.rejectPrincipalGrant && body.consentType === "Principal") {
        send(400, { error: { code: "Request_BadRequest", message: "Principal consent unsupported" } });
        return;
      }
      if (body.consentType === "AllPrincipals") {
        const dup = [...state.grants.values()].find(
          (g) =>
            g.consentType === "AllPrincipals" &&
            g.clientId === body.clientId &&
            g.resourceId === body.resourceId,
        );
        if (dup) {
          send(409, { error: { code: "Request_MultipleObjectsWithSameKeyValue", message: "Duplicate AllPrincipals grant" } });
          return;
        }
      }
      const grant = { id: nextId("grant"), ...body };
      state.grants.set(grant.id, grant);
      send(201, grant);
      return;
    }

    const patchGrant = /^\/v1\.0\/oauth2PermissionGrants\/([^/]+)$/.exec(url.pathname);
    if (patchGrant && req.method === "PATCH") {
      const existing = state.grants.get(patchGrant[1]);
      if (!existing) {
        send(404, { error: { code: "Request_ResourceNotFound" } });
        return;
      }
      existing.scope = body.scope;
      state.patchGrantCalls.push(patchGrant[1]);
      send(204, null);
      return;
    }

    send(404, { error: { code: "NotFound", path: url.pathname } });
  };
}

test("GivenBlankTenant_WhenBootstrappedAndReRun_bootstrapTenant_ProvisionsFullChainIdempotently", async () => {
  const dir = path.join(BASE_DIR, crypto.randomBytes(4).toString("hex"));
  mkdirSync(dir, { recursive: true });
  const envPath = path.join(dir, ".env.billed");

  const state = createMockGraphState();
  const mock = await startMockServer(createGraphMockHandler(state));
  const secretStore = createMemorySecretStore();
  const noopSleep = async () => {};
  const silentLog = () => {};

  try {
    // Run 1: blank tenant -> provisions everything + retries BlueprintPrincipal once.
    const first = await bootstrapTenant({
      adminToken: "mock-admin-token",
      tenantId: state.tenantId,
      domain: state.domain,
      outEnvPath: envPath,
      secretsMode: "env",
      secretStore,
      graphBaseUrl: mock.url,
      loginBaseUrl: mock.url,
      propagationDelayMs: 0,
      retryDelayMs: 0,
      sleepImpl: noopSleep,
      log: silentLog,
    });

    assert.equal(first.tenantId, state.tenantId);
    assert.equal(first.domain, state.domain);
    assert.ok(first.workiqSpId);
    assert.ok(first.confidentialClient.appId);
    assert.equal(first.agentUser?.agentUserUpn, "shared-memory-agent@contoso.onmicrosoft.com");
    assert.equal(state.bpSpAttempts, 2); // verified propagation retry occurred

    // Verify Work IQ SP and Agent User grants exist.
    const grants = [...state.grants.values()];
    assert.equal(grants.length, 4); // conf->WorkIQ, conf->Graph, agentIdentity->WorkIQ, agentIdentity->Graph
    assert.ok(
      grants.some(
        (g) =>
          g.clientId === first.agentUser.agentIdentityObjectId &&
          g.resourceId === first.workiqSpId &&
          g.consentType === "Principal" &&
          g.principalId === first.agentUser.agentUserObjectId &&
          g.scope.includes("WorkIQAgent.Ask"),
      ),
    );

    // Verify .env file written with mode 0600 and expected keys.
    const mode = statSync(envPath).mode & 0o777;
    assert.equal(mode, 0o600);
    const envText = readFileSync(envPath, "utf8");
    assert.ok(envText.includes(`TENANT_ID=${state.tenantId}`));
    assert.ok(envText.includes(`CLIENT_ID=${first.confidentialClient.appId}`));
    assert.ok(envText.includes(`AGENT_USER_OBJECT_ID=${first.agentUser.agentUserObjectId}`));
    assert.ok(envText.includes("CLIENT_SECRET=secret_"));
    assert.ok(envText.includes("AGENT_BLUEPRINT_SECRET=secret_"));

    const appsAfterRun1 = state.apps.size;
    const passwordsAfterRun1 = state.addPasswordCalls.length;

    // Run 2: idempotent re-run -> reuses existing apps, secrets, and patches grants.
    const second = await bootstrapTenant({
      adminToken: "mock-admin-token",
      tenantId: state.tenantId,
      domain: state.domain,
      outEnvPath: envPath,
      secretsMode: "env",
      secretStore,
      graphBaseUrl: mock.url,
      loginBaseUrl: mock.url,
      propagationDelayMs: 0,
      retryDelayMs: 0,
      sleepImpl: noopSleep,
      log: silentLog,
    });

    assert.equal(second.confidentialClient.appId, first.confidentialClient.appId);
    assert.equal(second.agentUser?.agentUserObjectId, first.agentUser?.agentUserObjectId);
    assert.equal(state.apps.size, appsAfterRun1);
    assert.equal(state.addPasswordCalls.length, passwordsAfterRun1);
    assert.equal(state.patchGrantCalls.length, 4);
  } finally {
    await mock.close();
  }
});

test("GivenKeychainSecretsMode_WhenBootstrapped_bootstrapTenant_WritesZeroSecretsToEnvFile", async () => {
  const dir = path.join(BASE_DIR, crypto.randomBytes(4).toString("hex"));
  mkdirSync(dir, { recursive: true });
  const envPath = path.join(dir, ".env.keychain");

  const state = createMockGraphState();
  const mock = await startMockServer(createGraphMockHandler(state));
  const secretStore = createMemorySecretStore();

  try {
    await bootstrapTenant({
      adminToken: "mock-admin-token",
      tenantId: state.tenantId,
      domain: state.domain,
      outEnvPath: envPath,
      secretsMode: "keychain",
      keychainService: "workiq-agent-poc/test",
      secretStore,
      graphBaseUrl: mock.url,
      loginBaseUrl: mock.url,
      propagationDelayMs: 0,
      retryDelayMs: 0,
      sleepImpl: async () => {},
      log: () => {},
    });

    const envText = readFileSync(envPath, "utf8");
    const clientSecret = secretStore.get("confidential-client-secret");
    const bpSecret = secretStore.get("agent-blueprint-secret");
    const vaultKey = secretStore.get("vault-encryption-key");
    assert.ok(clientSecret);
    assert.ok(bpSecret);
    assert.ok(vaultKey);
    assert.equal(envText.includes(clientSecret), false);
    assert.equal(envText.includes(bpSecret), false);
    assert.equal(envText.includes(vaultKey), false);
    assert.ok(envText.includes('macOS Keychain service "workiq-agent-poc/test"'));
  } finally {
    await mock.close();
  }
});

test("GivenDomainName_WhenResolved_resolveTenantIdFromDomain_ExtractsTenantGuid", async () => {
  const state = createMockGraphState();
  const mock = await startMockServer(createGraphMockHandler(state));
  try {
    const tid = await resolveTenantIdFromDomain(state.domain, { loginBaseUrl: mock.url });
    assert.equal(tid, state.tenantId);
  } finally {
    await mock.close();
  }
});

test("GivenMissingAdminToken_WhenBootstrapped_bootstrapTenant_ThrowsError", async () => {
  await assert.rejects(() => bootstrapTenant({ adminToken: "" }), /adminToken is required/);
});

test("GivenRotateSecretsFlag_WhenReRun_bootstrapTenant_PreservesVaultEncryptionKeyAndRotatesAppSecrets", async () => {
  const dir = path.join(BASE_DIR, crypto.randomBytes(4).toString("hex"));
  mkdirSync(dir, { recursive: true });
  const envPath = path.join(dir, ".env.rotate");

  const state = createMockGraphState();
  const mock = await startMockServer(createGraphMockHandler(state));
  const secretStore = createMemorySecretStore();

  try {
    await bootstrapTenant({
      adminToken: "mock-admin-token",
      tenantId: state.tenantId,
      domain: state.domain,
      outEnvPath: envPath,
      secretsMode: "env",
      secretStore,
      graphBaseUrl: mock.url,
      loginBaseUrl: mock.url,
      propagationDelayMs: 0,
      retryDelayMs: 0,
      sleepImpl: async () => {},
      log: () => {},
    });

    const initialVaultKey = secretStore.get("vault-encryption-key");
    const initialClientSecret = secretStore.get("confidential-client-secret");
    const initialBlueprintSecret = secretStore.get("agent-blueprint-secret");
    const initialProvSecret = secretStore.get("provisioner-secret");
    assert.ok(initialVaultKey);

    await bootstrapTenant({
      adminToken: "mock-admin-token",
      tenantId: state.tenantId,
      domain: state.domain,
      outEnvPath: envPath,
      secretsMode: "env",
      rotateSecrets: true,
      secretStore,
      graphBaseUrl: mock.url,
      loginBaseUrl: mock.url,
      propagationDelayMs: 0,
      retryDelayMs: 0,
      sleepImpl: async () => {},
      log: () => {},
    });

    assert.equal(secretStore.get("vault-encryption-key"), initialVaultKey);
    assert.notEqual(secretStore.get("confidential-client-secret"), initialClientSecret);
    assert.notEqual(secretStore.get("agent-blueprint-secret"), initialBlueprintSecret);
    assert.notEqual(secretStore.get("provisioner-secret"), initialProvSecret);
  } finally {
    await mock.close();
  }
});

test("GivenCleanupProvisioner_WhenReRun_bootstrapTenant_DeletesCachedSecretAndMintsFreshProvisionerSecret", async () => {
  const state = createMockGraphState();
  const seenProvSecrets = [];
  const baseHandler = createGraphMockHandler(state);
  const mock = await startMockServer(async (req, res) => {
    const url = new URL(req.url, "http://127.0.0.1");
    if (url.pathname.endsWith("/oauth2/v2.0/token") && req.method === "POST") {
      const chunks = [];
      for await (const c of req) chunks.push(c);
      const rawBody = Buffer.concat(chunks).toString("utf8");
      const form = new URLSearchParams(rawBody);
      seenProvSecrets.push({ clientId: form.get("client_id"), secret: form.get("client_secret") });
      res.writeHead(200, { "content-type": "application/json" });
      res.end(
        JSON.stringify({
          access_token: `mock-app-token-for-${form.get("client_id")}`,
          token_type: "Bearer",
          expires_in: 3600,
        }),
      );
      return;
    }
    return baseHandler(req, res);
  });

  const secretStore = createMemorySecretStore();
  try {
    await bootstrapTenant({
      adminToken: "mock-admin-token",
      tenantId: state.tenantId,
      domain: state.domain,
      cleanupProvisioner: true,
      secretStore,
      graphBaseUrl: mock.url,
      loginBaseUrl: mock.url,
      propagationDelayMs: 0,
      retryDelayMs: 0,
      sleepImpl: async () => {},
      log: () => {},
    });

    // Cleanup must remove provisioner-secret from secretStore and delete the app.
    assert.equal(secretStore.get("provisioner-secret"), null);
    assert.equal(
      [...state.apps.values()].some((a) => a.displayName === "WorkIQ Agent Provisioner"),
      false,
    );

    // Even if a stale cached provisioner-secret were present, newly creating provApp must mint a fresh one.
    secretStore.set("provisioner-secret", "stale-deleted-app-secret");
    seenProvSecrets.length = 0;

    await bootstrapTenant({
      adminToken: "mock-admin-token",
      tenantId: state.tenantId,
      domain: state.domain,
      secretStore,
      graphBaseUrl: mock.url,
      loginBaseUrl: mock.url,
      propagationDelayMs: 0,
      retryDelayMs: 0,
      sleepImpl: async () => {},
      log: () => {},
    });

    const newProvSecret = secretStore.get("provisioner-secret");
    assert.ok(newProvSecret);
    assert.notEqual(newProvSecret, "stale-deleted-app-secret");
    assert.equal(
      seenProvSecrets.some((s) => s.secret === "stale-deleted-app-secret"),
      false,
    );
    assert.equal(
      seenProvSecrets.some((s) => s.secret === newProvSecret),
      true,
    );
  } finally {
    await mock.close();
  }
});

test("GivenPrincipalGrantRejected_WhenReRun_upsertPermissionGrant_PatchesFallbackAllPrincipalsGrantWithoutDuplicatePost", async () => {
  const state = createMockGraphState();
  state.rejectPrincipalGrant = true;
  const mock = await startMockServer(createGraphMockHandler(state));
  const secretStore = createMemorySecretStore();

  try {
    await bootstrapTenant({
      adminToken: "mock-admin-token",
      tenantId: state.tenantId,
      domain: state.domain,
      secretStore,
      graphBaseUrl: mock.url,
      loginBaseUrl: mock.url,
      propagationDelayMs: 0,
      retryDelayMs: 0,
      maxRetries: 2,
      sleepImpl: async () => {},
      log: () => {},
    });

    // Re-run must patch the existing fallback AllPrincipals grants cleanly instead of hitting 409 duplicate POST.
    await bootstrapTenant({
      adminToken: "mock-admin-token",
      tenantId: state.tenantId,
      domain: state.domain,
      secretStore,
      graphBaseUrl: mock.url,
      loginBaseUrl: mock.url,
      propagationDelayMs: 0,
      retryDelayMs: 0,
      maxRetries: 2,
      sleepImpl: async () => {},
      log: () => {},
    });

    assert.equal(state.patchGrantCalls.length, 4);
  } finally {
    await mock.close();
  }
});
