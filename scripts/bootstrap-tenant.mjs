#!/usr/bin/env node
/**
 * Automated Microsoft Entra tenant bootstrap for workiq-agent-poc.
 *
 * Idempotently provisions:
 *   1. Microsoft Work IQ enterprise service principal (fdcc1f02-fc51-4226-8753-f668596af7f7)
 *   2. Confidential client app registration ("WorkIQ Shared Memory Backend") + admin consent
 *   3. Optional Entra Agent User chain (Provisioner -> Blueprint -> BlueprintPrincipal ->
 *      Agent Identity -> Agent User -> Work IQ + Graph delegated grants)
 *   4. Writes non-secret configuration to --out-env (mode 0600), with secrets stored either
 *      in macOS Keychain (--keychain-service <name>, default on macOS), a separate file
 *      (--secrets-out <path>), or directly into the gitignored --out-env file (--write-secrets).
 *
 * Tokens and secrets are NEVER hardcoded or printed to stdout/stderr.
 *
 * Usage:
 *   npm run bootstrap -- --domain contoso.onmicrosoft.com --device-code --out-env .env.billed --write-secrets
 *   printf '%s' "$ADMIN_TOKEN" | npm run bootstrap -- --tenant-id <tid> --domain contoso.onmicrosoft.com --admin-token-stdin --out-env .env.billed
 *   npm run bootstrap -- --tenant-id <tid> --domain contoso.onmicrosoft.com --out-env .env.billed --keychain-service workiq-agent-poc/contoso
 */

import { spawnSync } from "node:child_process";
import crypto from "node:crypto";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

export const WORKIQ_APP_ID = "fdcc1f02-fc51-4226-8753-f668596af7f7";
export const GRAPH_APP_ID = "00000003-0000-0000-c000-000000000000";
// Well-known Microsoft Graph Command Line Tools first-party public client ID for interactive device code sign-in.
export const GRAPH_CLI_PUBLIC_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e";

export const DEFAULT_APP_NAME = "WorkIQ Shared Memory Backend";
export const DEFAULT_PROVISIONER_NAME = "WorkIQ Agent Provisioner";
export const DEFAULT_BLUEPRINT_NAME = "WorkIQ Shared Memory Blueprint";
export const DEFAULT_AGENT_IDENTITY_NAME = "WorkIQ Shared Memory Agent Identity";
export const DEFAULT_AGENT_USER_ALIAS = "shared-memory-agent";
export const DEFAULT_AGENT_USER_DISPLAY_NAME = "Shared Memory Agent User";
export const DEFAULT_REDIRECT_URI = "http://localhost:8788/auth/callback";

export const CORE_GRAPH_DELEGATED_SCOPES = ["offline_access", "User.Read", "openid", "profile"];
export const OPTIONAL_COPILOT_GRAPH_SCOPES = [
  "Files.Read.All",
  "Sites.Read.All",
  "Mail.Read",
  "People.Read.All",
  "OnlineMeetingTranscript.Read.All",
  "Chat.Read",
  "ChannelMessage.Read.All",
  "ExternalItem.Read.All",
];
export const WORKIQ_REQUESTED_SCOPES = ["WorkIQAgent.Ask", "WorkIQ.Read", "WorkIQ.Act"];
export const AGENT_USER_GRAPH_SCOPES = ["User.Read", "Mail.Read", "Files.Read.All", "Sites.Read.All", "Chat.Read"];

export const PROVISIONER_ROLE_NAMES = [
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
];

const ADMIN_DEVICE_CODE_SCOPES = [
  "https://graph.microsoft.com/Application.ReadWrite.All",
  "https://graph.microsoft.com/AppRoleAssignment.ReadWrite.All",
  "https://graph.microsoft.com/DelegatedPermissionGrant.ReadWrite.All",
  "https://graph.microsoft.com/Directory.Read.All",
  "https://graph.microsoft.com/Organization.Read.All",
  "https://graph.microsoft.com/User.Read",
];

const defaultSleep = (ms) => new Promise((r) => setTimeout(r, ms));

export function escapeODataString(value) {
  return String(value).replace(/'/g, "''");
}

export function parseEnvFile(filePath) {
  const out = {};
  if (!filePath || !existsSync(filePath)) return out;
  for (const rawLine of readFileSync(filePath, "utf8").split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line || line.startsWith("#")) continue;
    const eq = line.indexOf("=");
    if (eq <= 0) continue;
    const key = line.slice(0, eq).trim();
    let val = line.slice(eq + 1).trim();
    if ((val.startsWith('"') && val.endsWith('"')) || (val.startsWith("'") && val.endsWith("'"))) {
      val = val.slice(1, -1);
    }
    out[key] = val;
  }
  return out;
}

export function createKeychainStore(serviceName, spawnImpl = spawnSync) {
  return {
    mode: "keychain",
    serviceName,
    get(account) {
      const r = spawnImpl("security", ["find-generic-password", "-s", serviceName, "-a", account, "-w"], {
        encoding: "utf8",
        stdio: ["ignore", "pipe", "pipe"],
      });
      if (r.status !== 0) return null;
      return r.stdout.trim() || null;
    },
    set(account, value) {
      const r = spawnImpl(
        "security",
        ["add-generic-password", "-U", "-s", serviceName, "-a", account, "-w", value],
        { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] },
      );
      if (r.status !== 0) {
        throw new Error(`macOS Keychain write failed for ${account}: ${(r.stderr ?? "").trim()}`);
      }
    },
    delete(account) {
      const r = spawnImpl("security", ["delete-generic-password", "-s", serviceName, "-a", account], {
        encoding: "utf8",
        stdio: ["ignore", "pipe", "pipe"],
      });
      return r.status === 0;
    },
  };
}

export function createMemorySecretStore(initial = {}) {
  const map = new Map(Object.entries(initial).filter(([, v]) => Boolean(v)));
  return {
    mode: "memory",
    get(account) {
      return map.get(account) ?? null;
    },
    set(account, value) {
      map.set(account, value);
    },
    delete(account) {
      return map.delete(account);
    },
  };
}

export async function retryAsync(
  label,
  fn,
  {
    maxAttempts = 8,
    delayMs = 4000,
    ok = (r) => r.status >= 200 && r.status < 300,
    sleepImpl = defaultSleep,
    log = console.log,
  } = {},
) {
  let last;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    last = await fn();
    if (ok(last)) return last;
    if (attempt < maxAttempts) {
      log(`  retry ${label} (${attempt}/${maxAttempts}): HTTP ${last.status}`);
      await sleepImpl(delayMs);
    }
  }
  return last;
}

export async function graphRequest(
  method,
  pathOrUrl,
  body,
  token,
  { graphBaseUrl = "https://graph.microsoft.com", extraHeaders = {}, fetchImpl = fetch } = {},
) {
  const base = graphBaseUrl.replace(/\/$/, "");
  const url = pathOrUrl.startsWith("https://") || pathOrUrl.startsWith("http://")
    ? pathOrUrl
    : pathOrUrl.startsWith("/beta/") || pathOrUrl.startsWith("/v1.0/")
      ? `${base}${pathOrUrl}`
      : `${base}/v1.0${pathOrUrl}`;

  const res = await fetchImpl(url, {
    method,
    headers: {
      authorization: `Bearer ${token}`,
      "content-type": "application/json",
      ...extraHeaders,
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  const text = await res.text();
  let json = null;
  try {
    json = text ? JSON.parse(text) : null;
  } catch {
    json = text;
  }
  return { status: res.status, json };
}

export async function mintClientCredentialsToken({
  tenantId,
  clientId,
  clientSecret,
  scope = "https://graph.microsoft.com/.default",
  loginBaseUrl = "https://login.microsoftonline.com",
  fetchImpl = fetch,
}) {
  const base = loginBaseUrl.replace(/\/$/, "");
  const res = await fetchImpl(`${base}/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: clientId,
      client_secret: clientSecret,
      grant_type: "client_credentials",
      scope,
    }),
  });
  const json = await res.json().catch(() => ({}));
  if (!res.ok || !json.access_token) {
    const desc = String(json.error_description ?? "").split(/\r?\n/)[0];
    throw new Error(`App token mint failed (${res.status}): ${json.error ?? "unknown"} - ${desc}`);
  }
  return json.access_token;
}

/**
 * Resolves a tenant GUID from a domain name via Entra's public OpenID discovery document.
 */
export async function resolveTenantIdFromDomain(
  domain,
  { loginBaseUrl = "https://login.microsoftonline.com", fetchImpl = fetch } = {},
) {
  const base = loginBaseUrl.replace(/\/$/, "");
  const res = await fetchImpl(
    `${base}/${encodeURIComponent(domain)}/v2.0/.well-known/openid-configuration`,
  );
  if (!res.ok) {
    throw new Error(`Failed to resolve tenant ID for domain ${domain} (HTTP ${res.status})`);
  }
  const json = await res.json();
  const issuer = String(json.issuer ?? "");
  const match = /([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i.exec(issuer);
  if (!match) {
    throw new Error(`Could not extract tenant GUID from OpenID issuer: ${issuer}`);
  }
  return match[1];
}

/**
 * Interactive OAuth 2.0 Device Code flow for acquiring a delegated Graph token.
 */
export async function acquireDeviceCodeToken({
  tenantId,
  clientId = GRAPH_CLI_PUBLIC_CLIENT_ID,
  scopes = ADMIN_DEVICE_CODE_SCOPES,
  loginBaseUrl = "https://login.microsoftonline.com",
  fetchImpl = fetch,
  sleepImpl = defaultSleep,
  log = console.log,
}) {
  const base = loginBaseUrl.replace(/\/$/, "");
  const dcRes = await fetchImpl(`${base}/${encodeURIComponent(tenantId)}/oauth2/v2.0/devicecode`, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: clientId,
      scope: Array.isArray(scopes) ? scopes.join(" ") : String(scopes),
    }),
  });
  const dc = await dcRes.json().catch(() => ({}));
  if (!dcRes.ok || !dc.device_code) {
    throw new Error(
      `Device code start failed (HTTP ${dcRes.status}): ${dc.error ?? "unknown"} - ${String(dc.error_description ?? "").split(/\r?\n/)[0]}`,
    );
  }

  log(
    `\n${dc.message ?? `Open ${dc.verification_uri} and enter code ${dc.user_code} to sign in.`}\n`,
  );

  const intervalMs = Math.max(2, Number(dc.interval ?? 5)) * 1000;
  const deadline = Date.now() + Math.max(60, Number(dc.expires_in ?? 900)) * 1000;

  while (Date.now() < deadline) {
    await sleepImpl(intervalMs);
    const tokRes = await fetchImpl(`${base}/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        grant_type: "urn:ietf:params:oauth:grant-type:device_code",
        client_id: clientId,
        device_code: dc.device_code,
      }),
    });
    const tok = await tokRes.json().catch(() => ({}));
    if (tokRes.ok && tok.access_token) {
      return tok.access_token;
    }
    if (tok.error === "authorization_pending") continue;
    if (tok.error === "slow_down") {
      await sleepImpl(5000);
      continue;
    }
    throw new Error(
      `Device code sign-in failed: ${tok.error ?? `HTTP ${tokRes.status}`} - ${String(tok.error_description ?? "").split(/\r?\n/)[0]}`,
    );
  }
  throw new Error("Device code sign-in timed out before completion.");
}

export function acquireAzCliGraphToken(tenantId, spawnImpl = spawnSync) {
  const args = [
    "account",
    "get-access-token",
    "--resource",
    "https://graph.microsoft.com",
    "--query",
    "accessToken",
    "-o",
    "tsv",
  ];
  if (tenantId) args.push("--tenant", tenantId);
  const r = spawnImpl("az", args, {
    encoding: "utf8",
    stdio: ["ignore", "pipe", "pipe"],
  });
  if (r.status !== 0 || !r.stdout?.trim()) {
    const errText = (r.stderr ?? "").trim().split(/\r?\n/)[0] || "az CLI not logged in";
    throw new Error(
      `Failed to get Graph token from Azure CLI (${errText}). Pass --device-code, pipe a token with --admin-token-stdin, or run \`az login --tenant ${tenantId ?? "<tenant-id>"}\`.`,
    );
  }
  return r.stdout.trim();
}

export function renderEnvFile({
  tenantId,
  clientId,
  redirectUri,
  agentBlueprintAppId,
  agentIdentityAppId,
  agentUserObjectId,
  agentUserUpn,
  testUserOid,
  testUserUpn,
  secretsMode,
  keychainService,
  secretsOutPath,
  secrets = {},
}) {
  const includeSecrets = secretsMode === "env";
  const lines = [
    "# Generated by scripts/bootstrap-tenant.mjs — never commit .env* files to Git.",
    `TENANT_ID=${tenantId}`,
    `CLIENT_ID=${clientId}`,
    includeSecrets
      ? `CLIENT_SECRET=${secrets.clientSecret ?? ""}`
      : `# CLIENT_SECRET stored outside this file (${secretsMode === "keychain" ? `macOS Keychain service "${keychainService}" account "confidential-client-secret"` : secretsOutPath})`,
    ...(includeSecrets ? [] : ["CLIENT_SECRET="]),
    `REDIRECT_URI=${redirectUri}`,
    includeSecrets
      ? `VAULT_ENCRYPTION_KEY=${secrets.vaultEncryptionKey ?? ""}`
      : `# VAULT_ENCRYPTION_KEY stored outside this file (${secretsMode === "keychain" ? `macOS Keychain service "${keychainService}" account "vault-encryption-key"` : secretsOutPath})`,
    ...(includeSecrets ? [] : ["VAULT_ENCRYPTION_KEY="]),
    "WORKIQ_MCP_ENDPOINT=https://workiq.svc.cloud.microsoft/mcp",
    "VAULT_PATH=data/token-vault.enc.json",
    "TELEMETRY_PATH=data/telemetry.jsonl",
    "FACT_STORE_PATH=data/facts.json",
    "MEMORY_SERVER_HOST=127.0.0.1",
    "MEMORY_SERVER_PORT=8787",
  ];

  if (agentBlueprintAppId || agentIdentityAppId || agentUserObjectId) {
    lines.push("");
    lines.push("# Entra Agent User (recommended for scheduled proactive jobs and T7 verification)");
    lines.push(`AGENT_BLUEPRINT_APP_ID=${agentBlueprintAppId ?? ""}`);
    if (includeSecrets) {
      lines.push(`AGENT_BLUEPRINT_SECRET=${secrets.blueprintSecret ?? ""}`);
    } else {
      lines.push(
        `# AGENT_BLUEPRINT_SECRET stored outside this file (${secretsMode === "keychain" ? `macOS Keychain service "${keychainService}" account "agent-blueprint-secret"` : secretsOutPath})`,
      );
      lines.push("AGENT_BLUEPRINT_SECRET=");
    }
    lines.push(`AGENT_IDENTITY_APP_ID=${agentIdentityAppId ?? ""}`);
    lines.push(`AGENT_USER_OBJECT_ID=${agentUserObjectId ?? ""}`);
    lines.push(`AGENT_USER_UPN=${agentUserUpn ?? ""}`);
  }

  if (testUserOid || testUserUpn) {
    lines.push("");
    lines.push("# Default verification / demo user");
    lines.push(`TEST_USER_OID=${testUserOid ?? ""}`);
    lines.push(`TEST_USER_UPN=${testUserUpn ?? ""}`);
  }

  lines.push("");
  return lines.join("\n");
}

export function renderSecretsEnvFile({ clientSecret, vaultEncryptionKey, blueprintSecret }) {
  const lines = [
    "# Secret companion file generated by scripts/bootstrap-tenant.mjs (mode 0600). Keep outside Git.",
    `CLIENT_SECRET=${clientSecret ?? ""}`,
    `VAULT_ENCRYPTION_KEY=${vaultEncryptionKey ?? ""}`,
    ...(blueprintSecret ? [`AGENT_BLUEPRINT_SECRET=${blueprintSecret}`] : []),
    "",
  ];
  return lines.join("\n");
}

async function upsertPermissionGrant({
  clientSpId,
  resourceSpId,
  scopeStr,
  consentType = "AllPrincipals",
  principalId,
  token,
  fallbackToken,
  label,
  gOpts,
  retryOpts,
  log,
}) {
  const existingRes = await graphRequest(
    "GET",
    `/oauth2PermissionGrants?$filter=clientId eq '${clientSpId}' and resourceId eq '${resourceSpId}'`,
    null,
    token,
    gOpts,
  );
  const existingList = existingRes.json?.value ?? [];
  const match =
    consentType === "Principal"
      ? existingList.find((g) => g.consentType === "Principal" && g.principalId === principalId)
      : existingList.find((g) => g.consentType === "AllPrincipals");

  if (match) {
    const r = await retryAsync(
      `patch ${label} grant`,
      () => graphRequest("PATCH", `/oauth2PermissionGrants/${match.id}`, { scope: scopeStr }, token, gOpts),
      retryOpts,
    );
    log(`  patched ${label} grant (${consentType}): HTTP ${r.status}`);
    if (r.status >= 300) {
      throw new Error(`Failed to patch ${label} grant: HTTP ${r.status} ${JSON.stringify(r.json)}`);
    }
    return { action: "patched", id: match.id, consentType };
  }

  const body = {
    clientId: clientSpId,
    consentType,
    resourceId: resourceSpId,
    scope: scopeStr,
    ...(consentType === "Principal" ? { principalId, startTime: new Date().toISOString() } : {}),
  };
  const r = await retryAsync(
    `create ${label} grant`,
    () => graphRequest("POST", "/oauth2PermissionGrants", body, token, gOpts),
    retryOpts,
  );
  log(`  created ${label} grant (${consentType}): HTTP ${r.status}`);
  if (r.status < 300) {
    return { action: "created", id: r.json?.id ?? null, consentType };
  }

  if (consentType === "Principal") {
    let existingAll = existingList.find((g) => g.consentType === "AllPrincipals");
    if (!existingAll && fallbackToken && fallbackToken !== token) {
      const fbExistingRes = await graphRequest(
        "GET",
        `/oauth2PermissionGrants?$filter=clientId eq '${clientSpId}' and resourceId eq '${resourceSpId}'`,
        null,
        fallbackToken,
        gOpts,
      );
      existingAll = (fbExistingRes.json?.value ?? []).find((g) => g.consentType === "AllPrincipals");
    }

    if (existingAll) {
      const fbPatch = await retryAsync(
        `patch fallback ${label} AllPrincipals grant`,
        () =>
          graphRequest(
            "PATCH",
            `/oauth2PermissionGrants/${existingAll.id}`,
            { scope: scopeStr },
            fallbackToken ?? token,
            gOpts,
          ),
        retryOpts,
      );
      log(`  patched fallback ${label} grant (AllPrincipals): HTTP ${fbPatch.status}`);
      if (fbPatch.status < 300) {
        return { action: "patched_fallback", id: existingAll.id, consentType: "AllPrincipals" };
      }
      throw new Error(
        `Failed to patch fallback ${label} grant: HTTP ${fbPatch.status} ${JSON.stringify(fbPatch.json)}`,
      );
    }

    const fb = await retryAsync(
      `fallback ${label} AllPrincipals grant`,
      () =>
        graphRequest(
          "POST",
          "/oauth2PermissionGrants",
          {
            clientId: clientSpId,
            consentType: "AllPrincipals",
            resourceId: resourceSpId,
            scope: scopeStr,
          },
          fallbackToken ?? token,
          gOpts,
        ),
      retryOpts,
    );
    log(`  fallback ${label} grant (AllPrincipals): HTTP ${fb.status}`);
    if (fb.status < 300) {
      return { action: "created_fallback", id: fb.json?.id ?? null, consentType: "AllPrincipals" };
    }
    throw new Error(`Failed to grant ${label} delegated scopes: HTTP ${fb.status} ${JSON.stringify(fb.json)}`);
  }

  throw new Error(`Failed to create ${label} grant: HTTP ${r.status} ${JSON.stringify(r.json)}`);
}

/**
 * End-to-end idempotent tenant bootstrap orchestration.
 * Designed for direct CLI execution and offline mocked-HTTP unit tests.
 */
export async function bootstrapTenant(options) {
  const {
    adminToken,
    domain: inputDomain,
    tenantId: inputTenantId,
    adminUpn,
    appName = DEFAULT_APP_NAME,
    provisionerName = DEFAULT_PROVISIONER_NAME,
    blueprintName = DEFAULT_BLUEPRINT_NAME,
    agentIdentityName = DEFAULT_AGENT_IDENTITY_NAME,
    agentUserAlias = DEFAULT_AGENT_USER_ALIAS,
    agentUserDisplayName = DEFAULT_AGENT_USER_DISPLAY_NAME,
    redirectUri = DEFAULT_REDIRECT_URI,
    minimalScopes = false,
    skipAgentUser = false,
    cleanupProvisioner = false,
    rotateSecrets = false,
    outEnvPath = null,
    secretsMode = "env",
    keychainService = null,
    secretsOutPath = null,
    secretStore = createMemorySecretStore(),
    graphBaseUrl = "https://graph.microsoft.com",
    loginBaseUrl = "https://login.microsoftonline.com",
    propagationDelayMs = 8000,
    retryDelayMs = 4000,
    maxRetries = 8,
    fetchImpl = fetch,
    sleepImpl = defaultSleep,
    log = console.log,
  } = options;

  if (!adminToken) throw new Error("adminToken is required");

  const gOpts = { graphBaseUrl, fetchImpl };
  const retryOpts = { maxAttempts: maxRetries, delayMs: retryDelayMs, sleepImpl, log };
  const existingEnv = outEnvPath ? parseEnvFile(outEnvPath) : {};

  // Resolve tenantId & domain if omitted
  let tenantId = inputTenantId;
  let domain = inputDomain;
  if (!domain || !tenantId) {
    const orgRes = await graphRequest("GET", "/organization?$select=id,verifiedDomains", null, adminToken, gOpts);
    const org = orgRes.json?.value?.[0];
    if (!tenantId && org?.id) tenantId = org.id;
    if (!domain && Array.isArray(org?.verifiedDomains)) {
      const initial =
        org.verifiedDomains.find((d) => d.isInitial) ??
        org.verifiedDomains.find((d) => d.isDefault) ??
        org.verifiedDomains[0];
      domain = initial?.name;
    }
  }
  if (!tenantId) throw new Error("tenantId could not be resolved; pass --tenant-id <guid>");
  if (!domain) throw new Error("domain could not be resolved; pass --domain <domain>");

  log(`Bootstrapping tenant ${tenantId} (${domain})...`);

  // Look up Microsoft Graph SP & admin user OID
  const gspRes = await graphRequest(
    "GET",
    `/servicePrincipals?$filter=appId eq '${GRAPH_APP_ID}'&$select=id,appRoles,oauth2PermissionScopes`,
    null,
    adminToken,
    gOpts,
  );
  const gsp = gspRes.json?.value?.[0];
  if (!gsp?.id) {
    throw new Error(`Microsoft Graph service principal lookup failed (HTTP ${gspRes.status})`);
  }

  const adminUserPath = adminUpn
    ? `/users/${encodeURIComponent(adminUpn)}?$select=id,userPrincipalName`
    : "/me?$select=id,userPrincipalName";
  const adminUserRes = await graphRequest("GET", adminUserPath, null, adminToken, gOpts);
  const adminUser = adminUserRes.json;
  if (!adminUser?.id) {
    throw new Error(
      `Admin user lookup (${adminUserPath}) failed (HTTP ${adminUserRes.status}). Pass --admin-upn <upn> if using an app-only admin token.`,
    );
  }
  log(`  admin sponsor: ${adminUser.userPrincipalName ?? adminUser.id}`);

  // -------------------------------------------------------------------------
  // Step 1: Ensure Work IQ enterprise service principal exists
  // -------------------------------------------------------------------------
  log("\n[1/4] Ensuring Microsoft Work IQ service principal exists...");
  let wiqSp = (
    await graphRequest(
      "GET",
      `/servicePrincipals?$filter=appId eq '${WORKIQ_APP_ID}'&$select=id,appId,oauth2PermissionScopes`,
      null,
      adminToken,
      gOpts,
    )
  ).json?.value?.[0];

  if (!wiqSp?.id) {
    const createWiq = await graphRequest("POST", "/servicePrincipals", { appId: WORKIQ_APP_ID }, adminToken, gOpts);
    const alreadyExists =
      createWiq.status >= 400 &&
      /already exists|already in use/i.test(JSON.stringify(createWiq.json ?? ""));
    if (createWiq.status >= 300 && !alreadyExists) {
      throw new Error(
        `Work IQ service principal creation failed (HTTP ${createWiq.status}): ${JSON.stringify(createWiq.json)}`,
      );
    }
    log(`  Work IQ SP creation: HTTP ${createWiq.status}${alreadyExists ? " (already existed)" : ""}`);
    const lookupRes = await retryAsync(
      "lookup Work IQ SP",
      () =>
        graphRequest(
          "GET",
          `/servicePrincipals?$filter=appId eq '${WORKIQ_APP_ID}'&$select=id,appId,oauth2PermissionScopes`,
          null,
          adminToken,
          gOpts,
        ),
      {
        ...retryOpts,
        ok: (r) =>
          r.status === 200 &&
          Boolean(r.json?.value?.[0]?.id) &&
          Boolean(
            (r.json?.value?.[0]?.oauth2PermissionScopes ?? []).some((s) => s.value === "WorkIQAgent.Ask"),
          ),
      },
    );
    wiqSp = lookupRes.json?.value?.[0];
  } else {
    log(`  Work IQ SP already exists (${wiqSp.id})`);
  }

  if (!wiqSp?.id) {
    throw new Error("Work IQ service principal could not be verified after creation.");
  }

  const availableWiqScopes = WORKIQ_REQUESTED_SCOPES.filter((name) =>
    (wiqSp.oauth2PermissionScopes ?? []).some((s) => s.value === name),
  );
  if (!availableWiqScopes.includes("WorkIQAgent.Ask")) {
    throw new Error("Work IQ service principal is missing expected scope WorkIQAgent.Ask.");
  }

  const requestedGraphScopes = minimalScopes
    ? [...CORE_GRAPH_DELEGATED_SCOPES]
    : [...CORE_GRAPH_DELEGATED_SCOPES, ...OPTIONAL_COPILOT_GRAPH_SCOPES];
  const availableGraphScopes = requestedGraphScopes.filter((name) =>
    (gsp.oauth2PermissionScopes ?? []).some((s) => s.value === name),
  );

  // -------------------------------------------------------------------------
  // Step 2: Confidential client app registration + admin consent
  // -------------------------------------------------------------------------
  log(`\n[2/4] Ensuring confidential client app "${appName}"...`);
  let confApp = (
    await graphRequest(
      "GET",
      `/applications?$filter=displayName eq '${escapeODataString(appName)}'`,
      null,
      adminToken,
      gOpts,
    )
  ).json?.value?.[0];

  if (!confApp?.id) {
    const redirectUris = [...new Set(["http://localhost", redirectUri])];
    const r = await graphRequest(
      "POST",
      "/applications",
      {
        displayName: appName,
        signInAudience: "AzureADMyOrg",
        web: { redirectUris },
        requiredResourceAccess: [
          {
            resourceAppId: WORKIQ_APP_ID,
            resourceAccess: availableWiqScopes.map((name) => ({
              id: wiqSp.oauth2PermissionScopes.find((s) => s.value === name).id,
              type: "Scope",
            })),
          },
          {
            resourceAppId: GRAPH_APP_ID,
            resourceAccess: availableGraphScopes.map((name) => ({
              id: gsp.oauth2PermissionScopes.find((s) => s.value === name).id,
              type: "Scope",
            })),
          },
        ],
      },
      adminToken,
      gOpts,
    );
    if (r.status >= 300 || !r.json?.id) {
      throw new Error(`Confidential app creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
    }
    confApp = r.json;
    log(`  created app ${confApp.appId}`);
  } else {
    log(`  reusing existing app ${confApp.appId}`);
  }

  let confSp = (
    await graphRequest(
      "GET",
      `/servicePrincipals?$filter=appId eq '${confApp.appId}'`,
      null,
      adminToken,
      gOpts,
    )
  ).json?.value?.[0];
  if (!confSp?.id) {
    const r = await retryAsync(
      "create confidential SP",
      () => graphRequest("POST", "/servicePrincipals", { appId: confApp.appId }, adminToken, gOpts),
      retryOpts,
    );
    if (r.status >= 300 || !r.json?.id) {
      throw new Error(`Confidential SP creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
    }
    confSp = r.json;
    log(`  created service principal ${confSp.id}`);
    if (propagationDelayMs > 0) await sleepImpl(Math.min(propagationDelayMs, 5000));
  }

  let clientSecret = rotateSecrets
    ? null
    : secretStore.get("confidential-client-secret") || existingEnv.CLIENT_SECRET || null;
  if (!clientSecret) {
    const endDateTime = new Date(Date.now() + 90 * 86400_000).toISOString();
    const r = await graphRequest(
      "POST",
      `/applications/${confApp.id}/addPassword`,
      { passwordCredential: { displayName: "workiq-poc-bootstrap", endDateTime } },
      adminToken,
      gOpts,
    );
    if (r.status >= 300 || !r.json?.secretText) {
      throw new Error(`Confidential client secret creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
    }
    clientSecret = r.json.secretText;
    secretStore.set("confidential-client-secret", clientSecret);
    log("  created 90-day confidential client secret (stored securely, never logged)");
  } else {
    secretStore.set("confidential-client-secret", clientSecret);
    log("  reusing existing confidential client secret");
  }

  await upsertPermissionGrant({
    clientSpId: confSp.id,
    resourceSpId: wiqSp.id,
    scopeStr: availableWiqScopes.join(" "),
    consentType: "AllPrincipals",
    token: adminToken,
    label: "WorkIQ confidential app",
    gOpts,
    retryOpts,
    log,
  });

  await upsertPermissionGrant({
    clientSpId: confSp.id,
    resourceSpId: gsp.id,
    scopeStr: availableGraphScopes.join(" "),
    consentType: "AllPrincipals",
    token: adminToken,
    label: "Graph confidential app",
    gOpts,
    retryOpts,
    log,
  });

  // Preserve VAULT_ENCRYPTION_KEY under --rotate-secrets so rotating Entra client secrets never
  // renders existing encrypted data/token-vault.enc.json files unreadable. Rotating the vault key
  // requires re-enrolling users or explicitly re-encrypting the vault file.
  let vaultEncryptionKey =
    secretStore.get("vault-encryption-key") || existingEnv.VAULT_ENCRYPTION_KEY || null;
  if (!vaultEncryptionKey) {
    vaultEncryptionKey = crypto.randomBytes(32).toString("hex");
    secretStore.set("vault-encryption-key", vaultEncryptionKey);
    log("  generated 32-byte AES-256-GCM vault encryption key");
  } else {
    secretStore.set("vault-encryption-key", vaultEncryptionKey);
  }

  // -------------------------------------------------------------------------
  // Step 3: Provisioner app + full Entra Agent User chain
  // -------------------------------------------------------------------------
  let agentUserSummary = null;
  let blueprintSecret = null;

  if (skipAgentUser) {
    log("\n[3/4] Skipping Entra Agent User provisioning (--skip-agent-user).");
  } else {
    log("\n[3/4] Provisioning Entra Agent User chain (Blueprint -> Agent Identity -> Agent User)...");

    let provApp = (
      await graphRequest(
        "GET",
        `/applications?$filter=displayName eq '${escapeODataString(provisionerName)}'`,
        null,
        adminToken,
        gOpts,
      )
    ).json?.value?.[0];
    let provAppCreated = false;

    if (!provApp?.id) {
      const roleRefs = PROVISIONER_ROLE_NAMES
        .map((n) => (gsp.appRoles ?? []).find((r) => r.value === n))
        .filter(Boolean)
        .map((r) => ({ id: r.id, type: "Role" }));
      const r = await graphRequest(
        "POST",
        "/applications",
        {
          displayName: provisionerName,
          signInAudience: "AzureADMyOrg",
          requiredResourceAccess: [{ resourceAppId: GRAPH_APP_ID, resourceAccess: roleRefs }],
        },
        adminToken,
        gOpts,
      );
      if (r.status >= 300 || !r.json?.id) {
        throw new Error(`Provisioner app creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
      }
      provApp = r.json;
      provAppCreated = true;
      log(`  created provisioner app ${provApp.appId}`);
    } else {
      log(`  reusing provisioner app ${provApp.appId}`);
    }

    let provSp = (
      await graphRequest(
        "GET",
        `/servicePrincipals?$filter=appId eq '${provApp.appId}'`,
        null,
        adminToken,
        gOpts,
      )
    ).json?.value?.[0];
    if (!provSp?.id) {
      const r = await retryAsync(
        "create provisioner SP",
        () => graphRequest("POST", "/servicePrincipals", { appId: provApp.appId }, adminToken, gOpts),
        retryOpts,
      );
      if (r.status >= 300 || !r.json?.id) {
        throw new Error(`Provisioner SP creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
      }
      provSp = r.json;
    }

    const existingProvRoles =
      (await graphRequest("GET", `/servicePrincipals/${provSp.id}/appRoleAssignments`, null, adminToken, gOpts))
        .json?.value ?? [];
    const assignedProvSet = new Set(existingProvRoles.map((a) => a.appRoleId));
    let assignedNewProvRole = false;

    for (const roleName of PROVISIONER_ROLE_NAMES) {
      const role = (gsp.appRoles ?? []).find((r) => r.value === roleName);
      if (!role || assignedProvSet.has(role.id)) continue;
      const r = await retryAsync(
        `assign provisioner role ${roleName}`,
        () =>
          graphRequest(
            "POST",
            `/servicePrincipals/${provSp.id}/appRoleAssignments`,
            { principalId: provSp.id, resourceId: gsp.id, appRoleId: role.id },
            adminToken,
            gOpts,
          ),
        {
          ...retryOpts,
          ok: (res) => res.status < 300 || (res.status === 400 && /already exists/i.test(JSON.stringify(res.json))),
        },
      );
      if (r.status < 300) assignedNewProvRole = true;
    }

    if (assignedNewProvRole && propagationDelayMs > 0) {
      log(`  waiting ${propagationDelayMs}ms for provisioner app roles to propagate...`);
      await sleepImpl(propagationDelayMs);
    }

    let provSecret = provAppCreated || rotateSecrets ? null : secretStore.get("provisioner-secret");
    if (!provSecret) {
      const endDateTime = new Date(Date.now() + 7 * 86400_000).toISOString();
      const r = await graphRequest(
        "POST",
        `/applications/${provApp.id}/addPassword`,
        { passwordCredential: { displayName: "workiq-bootstrap-temp", endDateTime } },
        adminToken,
        gOpts,
      );
      if (r.status >= 300 || !r.json?.secretText) {
        throw new Error(`Provisioner secret creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
      }
      provSecret = r.json.secretText;
      secretStore.set("provisioner-secret", provSecret);
      if (propagationDelayMs > 0) await sleepImpl(propagationDelayMs);
    }

    let provToken = null;
    for (let attempt = 1; attempt <= maxRetries; attempt++) {
      try {
        provToken = await mintClientCredentialsToken({
          tenantId,
          clientId: provApp.appId,
          clientSecret: provSecret,
          loginBaseUrl,
          fetchImpl,
        });
        break;
      } catch (err) {
        if (attempt === maxRetries) throw err;
        log(`  retry provisioner token (${attempt}/${maxRetries}): ${err.message}`);
        await sleepImpl(retryDelayMs);
      }
    }

    // 3a. Agent Identity Blueprint
    let blueprint = (
      await graphRequest(
        "GET",
        `/applications?$filter=displayName eq '${escapeODataString(blueprintName)}'`,
        null,
        provToken,
        gOpts,
      )
    ).json?.value?.[0];

    if (!blueprint?.id) {
      const r = await retryAsync(
        "create AgentIdentityBlueprint",
        () =>
          graphRequest(
            "POST",
            "/v1.0/applications/microsoft.graph.agentIdentityBlueprint",
            {
              "@odata.type": "Microsoft.Graph.AgentIdentityBlueprint",
              displayName: blueprintName,
              "sponsors@odata.bind": [`https://graph.microsoft.com/v1.0/users/${adminUser.id}`],
              "owners@odata.bind": [`https://graph.microsoft.com/v1.0/users/${adminUser.id}`],
            },
            provToken,
            { ...gOpts, extraHeaders: { "OData-Version": "4.0" } },
          ),
        retryOpts,
      );
      if (r.status >= 300 || !r.json?.id) {
        throw new Error(`AgentIdentityBlueprint creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
      }
      blueprint = r.json;
      log(`  created AgentIdentityBlueprint ${blueprint.appId}`);
    } else {
      log(`  reusing AgentIdentityBlueprint ${blueprint.appId}`);
    }

    // 3b. Blueprint Principal
    let bpSp = (
      await graphRequest(
        "GET",
        `/servicePrincipals?$filter=appId eq '${blueprint.appId}'`,
        null,
        provToken,
        gOpts,
      )
    ).json?.value?.[0];

    if (!bpSp?.id) {
      const r = await retryAsync(
        "create BlueprintPrincipal",
        () =>
          graphRequest(
            "POST",
            "/v1.0/servicePrincipals/microsoft.graph.agentIdentityBlueprintPrincipal",
            { appId: blueprint.appId },
            provToken,
            { ...gOpts, extraHeaders: { "OData-Version": "4.0" } },
          ),
        retryOpts,
      );
      if (r.status >= 300 || !r.json?.id) {
        throw new Error(`BlueprintPrincipal creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
      }
      bpSp = r.json;
      log(`  created BlueprintPrincipal ${bpSp.id}`);
    }

    // Assign AgentIdUser.ReadWrite.IdentityParentedBy to Blueprint Principal
    const existingBpRoles =
      (await graphRequest("GET", `/servicePrincipals/${bpSp.id}/appRoleAssignments`, null, adminToken, gOpts))
        .json?.value ?? [];
    const bpRoleSet = new Set(existingBpRoles.map((a) => a.appRoleId));
    const parentRole = (gsp.appRoles ?? []).find((r) => r.value === "AgentIdUser.ReadWrite.IdentityParentedBy");
    if (parentRole && !bpRoleSet.has(parentRole.id)) {
      const r = await retryAsync(
        "assign blueprint role AgentIdUser.ReadWrite.IdentityParentedBy",
        () =>
          graphRequest(
            "POST",
            `/servicePrincipals/${bpSp.id}/appRoleAssignments`,
            { principalId: bpSp.id, resourceId: gsp.id, appRoleId: parentRole.id },
            adminToken,
            gOpts,
          ),
        {
          ...retryOpts,
          ok: (res) => res.status < 300 || (res.status === 400 && /already exists/i.test(JSON.stringify(res.json))),
        },
      );
      if (r.status < 300 && propagationDelayMs > 0) {
        log(`  waiting ${propagationDelayMs}ms for blueprint role propagation...`);
        await sleepImpl(propagationDelayMs);
      }
    }

    // Blueprint secret
    blueprintSecret = rotateSecrets
      ? null
      : secretStore.get("agent-blueprint-secret") || existingEnv.AGENT_BLUEPRINT_SECRET || null;
    if (!blueprintSecret) {
      const endDateTime = new Date(Date.now() + 90 * 86400_000).toISOString();
      const r = await graphRequest(
        "POST",
        `/applications/${blueprint.id}/addPassword`,
        { passwordCredential: { displayName: "workiq-blueprint-bootstrap", endDateTime } },
        provToken,
        gOpts,
      );
      if (r.status >= 300 || !r.json?.secretText) {
        throw new Error(`Blueprint secret creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
      }
      blueprintSecret = r.json.secretText;
      secretStore.set("agent-blueprint-secret", blueprintSecret);
      log("  created 90-day Blueprint secret (stored securely, never logged)");
      if (propagationDelayMs > 0) await sleepImpl(propagationDelayMs);
    } else {
      secretStore.set("agent-blueprint-secret", blueprintSecret);
    }

    let bpGraphToken = null;
    for (let attempt = 1; attempt <= maxRetries; attempt++) {
      try {
        bpGraphToken = await mintClientCredentialsToken({
          tenantId,
          clientId: blueprint.appId,
          clientSecret: blueprintSecret,
          loginBaseUrl,
          fetchImpl,
        });
        break;
      } catch (err) {
        if (attempt === maxRetries) throw err;
        log(`  retry blueprint token (${attempt}/${maxRetries}): ${err.message}`);
        await sleepImpl(retryDelayMs);
      }
    }

    // 3c. Agent Identity
    let agentIdentity = (
      await graphRequest(
        "GET",
        `/servicePrincipals?$filter=displayName eq '${escapeODataString(agentIdentityName)}'`,
        null,
        provToken,
        gOpts,
      )
    ).json?.value?.[0];

    if (!agentIdentity?.id) {
      const r1 = await graphRequest(
        "POST",
        "/v1.0/servicePrincipals/microsoft.graph.agentIdentity",
        {
          displayName: agentIdentityName,
          agentIdentityBlueprintId: blueprint.appId,
          "sponsors@odata.bind": [`https://graph.microsoft.com/v1.0/users/${adminUser.id}`],
        },
        provToken,
        { ...gOpts, extraHeaders: { "OData-Version": "4.0" } },
      );
      if (r1.status < 300 && r1.json?.id) {
        agentIdentity = r1.json;
        log(`  created AgentIdentity ${agentIdentity.appId} (v1.0)`);
      } else {
        const r2 = await retryAsync(
          "create AgentIdentity (beta fallback)",
          () =>
            graphRequest(
              "POST",
              "/beta/servicePrincipals/microsoft.graph.agentIdentity",
              {
                displayName: agentIdentityName,
                agentIdentityBlueprintId: blueprint.appId,
                "sponsors@odata.bind": [`https://graph.microsoft.com/v1.0/users/${adminUser.id}`],
              },
              bpGraphToken,
              { ...gOpts, extraHeaders: { "OData-Version": "4.0" } },
            ),
          retryOpts,
        );
        if (r2.status >= 300 || !r2.json?.id) {
          throw new Error(`AgentIdentity creation failed (HTTP ${r2.status}): ${JSON.stringify(r2.json)}`);
        }
        agentIdentity = r2.json;
        log(`  created AgentIdentity ${agentIdentity.appId} (beta)`);
      }
    } else {
      log(`  reusing AgentIdentity ${agentIdentity.appId}`);
    }

    // 3d. Agent User
    const agentUpn = `${agentUserAlias}@${domain}`;
    const mailNickname = agentUserAlias.replace(/[^a-zA-Z0-9]/g, "") || "SharedMemoryAgent";
    let agentUserObj = null;
    const lookupUser = await graphRequest(
      "GET",
      `/users/${encodeURIComponent(agentUpn)}?$select=id,userPrincipalName,displayName`,
      null,
      provToken,
      gOpts,
    );
    if (lookupUser.status === 200 && lookupUser.json?.id) {
      agentUserObj = lookupUser.json;
      log(`  reusing AgentUser ${agentUserObj.userPrincipalName} (${agentUserObj.id})`);
    } else {
      let r = await retryAsync(
        "create AgentUser (v1.0)",
        () =>
          graphRequest(
            "POST",
            "/v1.0/users/microsoft.graph.agentUser",
            {
              accountEnabled: true,
              displayName: agentUserDisplayName,
              mailNickname,
              userPrincipalName: agentUpn,
              identityParentId: agentIdentity.id,
            },
            bpGraphToken,
            { ...gOpts, extraHeaders: { "OData-Version": "4.0" } },
          ),
        { ...retryOpts, maxAttempts: Math.min(maxRetries, 6) },
      );
      if (r.status >= 300 || !r.json?.id) {
        r = await retryAsync(
          "create AgentUser (beta fallback)",
          () =>
            graphRequest(
              "POST",
              "/beta/users",
              {
                "@odata.type": "microsoft.graph.agentUser",
                accountEnabled: true,
                displayName: agentUserDisplayName,
                mailNickname,
                userPrincipalName: agentUpn,
                identityParentId: agentIdentity.id,
              },
              provToken,
              { ...gOpts, extraHeaders: { "OData-Version": "4.0" } },
            ),
          { ...retryOpts, maxAttempts: Math.min(maxRetries, 4) },
        );
      }
      if (r.status >= 300 || !r.json?.id) {
        throw new Error(`AgentUser creation failed (HTTP ${r.status}): ${JSON.stringify(r.json)}`);
      }
      agentUserObj = r.json;
      log(`  created AgentUser ${agentUserObj.userPrincipalName ?? agentUpn} (${agentUserObj.id})`);
      if (propagationDelayMs > 0) {
        log(`  waiting ${propagationDelayMs}ms for AgentUser directory propagation...`);
        await sleepImpl(propagationDelayMs);
      }
    }

    // 3e. Delegated oauth2PermissionGrants for Agent User
    await upsertPermissionGrant({
      clientSpId: agentIdentity.id,
      resourceSpId: wiqSp.id,
      scopeStr: availableWiqScopes.join(" "),
      consentType: "Principal",
      principalId: agentUserObj.id,
      token: provToken,
      fallbackToken: adminToken,
      label: "WorkIQ Agent User",
      gOpts,
      retryOpts,
      log,
    });

    const availableAgentGraphScopes = AGENT_USER_GRAPH_SCOPES.filter((name) =>
      (gsp.oauth2PermissionScopes ?? []).some((s) => s.value === name),
    );
    if (availableAgentGraphScopes.length > 0) {
      await upsertPermissionGrant({
        clientSpId: agentIdentity.id,
        resourceSpId: gsp.id,
        scopeStr: availableAgentGraphScopes.join(" "),
        consentType: "Principal",
        principalId: agentUserObj.id,
        token: provToken,
        fallbackToken: adminToken,
        label: "Graph Agent User",
        gOpts,
        retryOpts,
        log,
      });
    }

    if (cleanupProvisioner) {
      const del = await graphRequest("DELETE", `/applications/${provApp.id}`, null, adminToken, gOpts);
      secretStore.delete?.("provisioner-secret");
      log(`  cleaned up temporary provisioner app: HTTP ${del.status}`);
    }

    agentUserSummary = {
      blueprintObjectId: blueprint.id,
      blueprintAppId: blueprint.appId,
      blueprintSpId: bpSp.id,
      agentIdentityObjectId: agentIdentity.id,
      agentIdentityAppId: agentIdentity.appId,
      agentUserObjectId: agentUserObj.id,
      agentUserUpn: agentUserObj.userPrincipalName ?? agentUpn,
    };
  }

  // -------------------------------------------------------------------------
  // Step 4: Write --out-env (mode 0600) and optional --secrets-out
  // -------------------------------------------------------------------------
  log("\n[4/4] Writing configuration...");
  const effectiveSecretsMode = secretsOutPath ? "separate-file" : secretsMode;

  if (secretsOutPath) {
    const dir = path.dirname(secretsOutPath);
    if (dir && dir !== ".") mkdirSync(dir, { recursive: true });
    writeFileSync(
      secretsOutPath,
      renderSecretsEnvFile({ clientSecret, vaultEncryptionKey, blueprintSecret }),
      { encoding: "utf8", mode: 0o600 },
    );
    log(`  wrote secrets (mode 0600) to ${secretsOutPath}`);
  }

  if (outEnvPath) {
    const dir = path.dirname(outEnvPath);
    if (dir && dir !== ".") mkdirSync(dir, { recursive: true });
    const envContent = renderEnvFile({
      tenantId,
      clientId: confApp.appId,
      redirectUri,
      agentBlueprintAppId: agentUserSummary?.blueprintAppId,
      agentIdentityAppId: agentUserSummary?.agentIdentityAppId,
      agentUserObjectId: agentUserSummary?.agentUserObjectId,
      agentUserUpn: agentUserSummary?.agentUserUpn,
      testUserOid: adminUser.id,
      testUserUpn: adminUser.userPrincipalName ?? adminUpn ?? "",
      secretsMode: effectiveSecretsMode,
      keychainService,
      secretsOutPath,
      secrets: { clientSecret, vaultEncryptionKey, blueprintSecret },
    });
    writeFileSync(outEnvPath, envContent, { encoding: "utf8", mode: 0o600 });
    log(`  wrote config (mode 0600) to ${outEnvPath}`);
  }

  return {
    tenantId,
    domain,
    workiqSpId: wiqSp.id,
    confidentialClient: {
      objectId: confApp.id,
      appId: confApp.appId,
      spId: confSp.id,
      displayName: appName,
      workiqScopes: availableWiqScopes,
      graphScopes: availableGraphScopes,
    },
    agentUser: agentUserSummary,
    outEnvPath,
    secretsMode: effectiveSecretsMode,
    keychainService: effectiveSecretsMode === "keychain" ? keychainService : null,
    secretsOutPath,
  };
}

function printUsage() {
  console.log(`Usage: node scripts/bootstrap-tenant.mjs [options]

Options:
  --tenant-id <guid>           Microsoft Entra tenant ID (auto-resolved from --domain if omitted)
  --domain <domain>            Tenant domain, e.g. contoso.onmicrosoft.com
  --admin-upn <upn>            Admin sponsor UPN (defaults to signed-in /v1.0/me)
  --admin-token-stdin          Read admin Graph access token from stdin
  --device-code                Sign in interactively via OAuth 2.0 Device Code flow
  --device-client-id <guid>    Override public client ID for --device-code
  --out-env <path>             Write env config file (mode 0600), e.g. .env.billed
  --write-secrets              Write secrets directly into the gitignored --out-env file (mode 0600)
  --keychain-service <name>    Store secrets in macOS Keychain (keeps --out-env non-secret)
  --secrets-out <path>         Write secrets to a separate mode-0600 file outside Git
  --app-name <name>            Confidential client display name (default: "${DEFAULT_APP_NAME}")
  --redirect-uri <uri>         Web redirect URI (default: ${DEFAULT_REDIRECT_URI})
  --agent-user-alias <alias>   Agent User UPN prefix (default: ${DEFAULT_AGENT_USER_ALIAS})
  --minimal-scopes             Request only Work IQ + core Graph scopes (omit Copilot comparison scopes)
  --skip-agent-user            Skip Entra Agent User provisioning
  --cleanup-provisioner        Delete the temporary Provisioner app and cached secret after setup
  --rotate-secrets             Rotate Entra client/blueprint/provisioner secrets (keeps VAULT_ENCRYPTION_KEY unchanged so encrypted vaults stay readable)
  --help                       Show this help text
`);
}

function readStdin() {
  return new Promise((resolve, reject) => {
    let data = "";
    process.stdin.setEncoding("utf8");
    process.stdin.on("data", (chunk) => {
      data += chunk;
    });
    process.stdin.on("end", () => resolve(data.trim()));
    process.stdin.on("error", reject);
  });
}

async function runCli() {
  const argv = process.argv.slice(2);
  if (argv.includes("--help") || argv.includes("-h")) {
    printUsage();
    return;
  }
  const opt = (flag, fallback = null) => {
    const idx = argv.indexOf(`--${flag}`);
    return idx >= 0 && argv[idx + 1] && !argv[idx + 1].startsWith("--") ? argv[idx + 1] : fallback;
  };
  const has = (flag) => argv.includes(`--${flag}`);

  let tenantId = opt("tenant-id", process.env.TENANT_ID || null);
  const domain = opt("domain", null);
  const adminUpn = opt("admin-upn", null);
  const outEnvPath = opt("out-env", ".env");
  const secretsOutPath = opt("secrets-out", null);
  const explicitKeychain = opt("keychain-service", null);
  const writeSecrets = has("write-secrets");

  if (!tenantId && domain) {
    tenantId = await resolveTenantIdFromDomain(domain);
    console.log(`Resolved tenant ID from ${domain}: ${tenantId}`);
  }

  let adminToken = null;
  if (has("admin-token-stdin")) {
    adminToken = await readStdin();
  } else if (process.env.ADMIN_GRAPH_TOKEN?.trim()) {
    adminToken = process.env.ADMIN_GRAPH_TOKEN.trim();
  } else if (has("device-code")) {
    if (!tenantId) {
      throw new Error("--device-code requires --tenant-id <guid> or --domain <domain>");
    }
    adminToken = await acquireDeviceCodeToken({
      tenantId,
      clientId: opt("device-client-id", GRAPH_CLI_PUBLIC_CLIENT_ID),
    });
  } else {
    adminToken = acquireAzCliGraphToken(tenantId);
  }

  if (!adminToken) {
    throw new Error("Admin Graph token was empty.");
  }

  // Decide secret storage mode safely:
  // - --keychain-service -> macOS Keychain (non-secret --out-env)
  // - --secrets-out -> separate mode-0600 file (non-secret --out-env)
  // - --write-secrets -> mode-0600 gitignored --out-env
  // - default on macOS -> macOS Keychain; on other OS -> mode-0600 --out-env
  let secretsMode;
  let keychainService = explicitKeychain;
  let secretStore = createMemorySecretStore();

  if (secretsOutPath) {
    secretsMode = "separate-file";
  } else if (explicitKeychain) {
    secretsMode = "keychain";
    secretStore = createKeychainStore(explicitKeychain);
  } else if (writeSecrets) {
    secretsMode = "env";
  } else if (process.platform === "darwin") {
    secretsMode = "keychain";
    keychainService = `workiq-agent-poc/${tenantId ?? domain ?? "default"}`;
    secretStore = createKeychainStore(keychainService);
  } else {
    secretsMode = "env";
  }

  const result = await bootstrapTenant({
    adminToken,
    tenantId,
    domain,
    adminUpn,
    appName: opt("app-name", DEFAULT_APP_NAME),
    redirectUri: opt("redirect-uri", DEFAULT_REDIRECT_URI),
    agentUserAlias: opt("agent-user-alias", DEFAULT_AGENT_USER_ALIAS),
    minimalScopes: has("minimal-scopes"),
    skipAgentUser: has("skip-agent-user"),
    cleanupProvisioner: has("cleanup-provisioner"),
    rotateSecrets: has("rotate-secrets"),
    outEnvPath,
    secretsMode,
    keychainService,
    secretsOutPath,
    secretStore,
  });

  console.log("\n=== Bootstrap complete (non-secret summary) ===");
  console.log(JSON.stringify(result, null, 2));

  if (result.secretsMode === "keychain" && result.keychainService) {
    console.log(
      `\nSecrets were stored in macOS Keychain under service "${result.keychainService}" (NOT written to ${outEnvPath}).`,
    );
    console.log("Export them in your shell before running enroll/verify/demo, or re-run with --write-secrets:");
    console.log(`  export CLIENT_SECRET="$(security find-generic-password -s '${result.keychainService}' -a 'confidential-client-secret' -w)"`);
    console.log(`  export VAULT_ENCRYPTION_KEY="$(security find-generic-password -s '${result.keychainService}' -a 'vault-encryption-key' -w)"`);
    if (result.agentUser) {
      console.log(`  export AGENT_BLUEPRINT_SECRET="$(security find-generic-password -s '${result.keychainService}' -a 'agent-blueprint-secret' -w)"`);
    }
  } else if (result.secretsMode === "separate-file" && result.secretsOutPath) {
    console.log(`\nLoad secrets before running commands: set -a && source "${result.secretsOutPath}" && set +a`);
  }

  console.log("\nNext steps:");
  console.log(
    "  1. In Microsoft 365 admin center > Copilot > Cost management, activate a Copilot Credits spending policy covering Work IQ API and assign both your test user and the Agent User.",
  );
  console.log(`  2. Seed synthetic M365 content: npm run seed -- --env-file ${outEnvPath} --device-code`);
  console.log(`  3. Enroll a user once:          npm run enroll -- --env-file ${outEnvPath}`);
  console.log(`  4. Verify & run demo:           npm run verify -- --env-file ${outEnvPath} && npm run demo -- --env-file ${outEnvPath}`);
}

if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))) {
  runCli().catch((err) => {
    console.error("Bootstrap failed:", err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
