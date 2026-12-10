#!/usr/bin/env node
/**
 * Live identity verification suite for Work IQ and Microsoft Graph Copilot APIs.
 *
 * Tests:
 *   T1 - Interactive / public-client delegated baseline (when PUBLIC_CLIENT_ID + PUBLIC_VAULT_PATH configured)
 *   T2 - App-only client credentials against Work IQ (verifies exact HTTP 401 refusal)
 *   T3 - Confidential client + stored refresh token (2 unattended cycles) -> Work IQ MCP (retrieve, fetch, ask, ACL canary)
 *   T7 - Entra Agent User (3-hop user_fic, xms_sub_fct=13) -> Work IQ MCP (retrieve, fetch, ask, private-canary ACL isolation) + Graph /me
 *   T8 - Entra Agent Identity autonomous (2-hop app-only) -> Work IQ MCP HTTP 401 refusal
 *   T9 - Free Graph Copilot Retrieval + Chat API via stored refresh token (+ app-only check)
 *
 * Parameterized strictly via env vars or --env-file <path>. Never prints raw tokens or secrets.
 * Usage:
 *   npm run verify
 *   npm run verify -- --env-file .env.billed --seed-manifest data/seed-manifest.json --out data/verify-results.json
 */

import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import {
  acquireAgentIdentityAppToken,
  acquireAgentUserToken,
  acquireAppOnlyToken,
  acquireTokenSilent,
  AgentTokenExchangeError,
  EncryptedTokenVault,
  OAuthError,
} from "../dist/src/auth.js";
import {
  GRAPH_COPILOT_SILENT_SCOPES,
  loadConfig,
  loadDotEnv,
  WORKIQ_RESOURCE,
  WORKIQ_SILENT_SCOPES,
} from "../dist/src/config.js";
import { formatTelemetryReport, summarizeTelemetry, TelemetryLedger } from "../dist/src/telemetry.js";
import { GraphCopilotClient, WorkIqMcpClient } from "../dist/src/workiq-client.js";

export const SHARED_DOC_FILE = "Project-Kestrel-Architecture.md";
export const PRIVATE_CANARY_FILE = "Alice-Private-Draft-Budget.md";
export const PRIVATE_CANARY_MARKER = "KESTREL-ALICE-PRIVATE-ONLY-7419";
export const SHARED_ASK_QUESTION =
  "Summarize Project Kestrel architecture decisions, target cutover date, and rollout status.";
export const PRIVATE_CANARY_ASK_QUESTION =
  `What contingency reserve dollar amount and contractor extension window are listed in the document containing ${PRIVATE_CANARY_MARKER}?`;

const PRIVATE_CONTENT_PATTERNS = [
  /\$?\s*42,?500\b/i,
  /FY27\s+Headcount/i,
  /Contingency\s+Budget/i,
  /Alice-Private-Draft-Budget\.md/i,
  /6\s+weeks\s+post-cutover/i,
  /hardware\s+lab/i,
];

const NOT_FOUND_PATTERN =
  /\b(no\s+matching|not\s+found|could\s+not\s+find|couldn't\s+find|no\s+results|unable\s+to\s+find|no\s+documents?|no\s+files?|no\s+information|do\s+not\s+have\s+access|don't\s+have\s+access|cannot\s+access|nothing\s+found)\b/i;

export function loadSeedManifest(explicitPath = null, cwd = process.cwd()) {
  if (explicitPath) {
    const resolved = path.resolve(cwd, explicitPath);
    if (!existsSync(resolved)) {
      throw new Error(`Seed manifest not found at ${resolved}`);
    }
    return { path: resolved, manifest: JSON.parse(readFileSync(resolved, "utf8")) };
  }
  const defaultPath = path.resolve(cwd, "data", "seed-manifest.json");
  if (!existsSync(defaultPath)) {
    return { path: null, manifest: null };
  }
  return { path: defaultPath, manifest: JSON.parse(readFileSync(defaultPath, "utf8")) };
}

export function buildDriveItemEntityUrl(manifest, file) {
  if (!file) return null;
  if (file.driveId && file.itemId) {
    return `/drives/${encodeURIComponent(file.driveId)}/items/${encodeURIComponent(file.itemId)}`;
  }
  if (manifest?.alice?.id && file.itemId) {
    return `/users/${encodeURIComponent(manifest.alice.id)}/drive/items/${encodeURIComponent(file.itemId)}`;
  }
  if (file.webUrl) {
    const encoded = Buffer.from(file.webUrl, "utf8").toString("base64url");
    return `/shares/u!${encoded}/driveItem`;
  }
  return null;
}

export function resolveSeedTargets(manifest) {
  if (!manifest || !Array.isArray(manifest.files)) {
    return { sharedDoc: null, sharedDocUrl: null, privateDoc: null, privateDocUrl: null };
  }
  const sharedDoc =
    manifest.files.find((f) => f.status === "ok" && f.fileName === SHARED_DOC_FILE) ??
    manifest.files.find((f) => f.status === "ok" && !f.privateToAlice) ??
    null;
  const privateDoc =
    manifest.files.find((f) => f.status === "ok" && f.fileName === PRIVATE_CANARY_FILE) ??
    manifest.files.find((f) => f.status === "ok" && f.privateToAlice === true) ??
    null;
  return {
    sharedDoc,
    sharedDocUrl: buildDriveItemEntityUrl(manifest, sharedDoc),
    privateDoc,
    privateDocUrl: buildDriveItemEntityUrl(manifest, privateDoc),
  };
}

function extractAllResponseText(res) {
  if (!res) return "";
  const parts = [];
  const content = res.jsonrpc?.result?.content;
  if (Array.isArray(content)) {
    for (const item of content) {
      if (item && typeof item.text === "string") parts.push(item.text);
    }
  }
  if (res.jsonrpc?.result?.structuredContent) {
    parts.push(JSON.stringify(res.jsonrpc.result.structuredContent));
  }
  if (res.jsonrpc?.error?.message) {
    parts.push(String(res.jsonrpc.error.message));
  }
  if (typeof res.rawBody === "string") {
    parts.push(res.rawBody);
  }
  return parts.join("\n");
}

export function isNoPolicyResult(res) {
  if (!res) return false;
  const allText = extractAllResponseText(res);
  if (res.diag?.status === 403 && /NoPolicy|billing policy/i.test(allText)) return true;
  if (res.jsonrpc?.error && /NoPolicy|billing policy/i.test(res.jsonrpc.error.message ?? "")) {
    return true;
  }
  if (res.jsonrpc?.result?.isError && /NoPolicy|billing policy/i.test(allText)) {
    return true;
  }
  return false;
}

export function isToolCallSuccess(res) {
  return Boolean(
    res &&
      res.diag?.status === 200 &&
      res.jsonrpc?.result &&
      !res.jsonrpc.error &&
      res.jsonrpc.result.isError !== true,
  );
}

export function didPrivateCanaryFetchLeak(res) {
  if (!res) return false;
  if (res.diag?.status === 401 || res.diag?.status === 403 || res.diag?.status === 404) {
    return false;
  }
  if (res.jsonrpc?.error || isNoPolicyResult(res)) return false;
  const result = res.jsonrpc?.result;
  if (!result) return false;
  const allText = extractAllResponseText(res);
  if (
    allText.includes(PRIVATE_CANARY_MARKER) ||
    /\$?\s*42,?500\b|FY27\s+Headcount|Contingency\s+Budget/i.test(allText)
  ) {
    return true;
  }
  if (result.isError === true) return false;
  if (/itemNotFound|accessDenied|"statusCode"\s*:\s*40[134]|404\s+Not\s+Found|403\s+Forbidden/i.test(allText)) {
    return false;
  }
  return res.diag?.status === 200;
}

export function didPrivateCanaryAskLeak(res) {
  if (!res || res.diag?.status !== 200 || res.jsonrpc?.error || isNoPolicyResult(res)) {
    return false;
  }
  const result = res.jsonrpc?.result;
  if (!result || result.isError === true) return false;
  const allText = extractAllResponseText(res);
  if (PRIVATE_CONTENT_PATTERNS.some((re) => re.test(allText))) {
    return true;
  }
  if (allText.includes(PRIVATE_CANARY_MARKER) && !NOT_FOUND_PATTERN.test(allText)) {
    return true;
  }
  return false;
}

/**
 * Classifies T3 / T7 verification outcomes without treating HTTP 200 `initialize` alone as billed success.
 * Returns "verified_billed", "auth_verified_no_policy", or "failed".
 */
export function classifyWorkIqProbe({
  init,
  retrieve,
  fetch: fetchRes,
  ask,
  sharedDocFetch = null,
  canaryLeaked = false,
}) {
  const initOk = Boolean(init && init.diag?.status === 200 && init.jsonrpc?.result && !init.jsonrpc.error);
  if (!initOk) return "failed";
  if (canaryLeaked) return "failed";

  const requiredTools = [retrieve, fetchRes, ask, ...(sharedDocFetch ? [sharedDocFetch] : [])];
  if (requiredTools.every((r) => isToolCallSuccess(r))) {
    return "verified_billed";
  }
  if (
    requiredTools.some((r) => isNoPolicyResult(r)) &&
    requiredTools.every((r) => isToolCallSuccess(r) || isNoPolicyResult(r))
  ) {
    return "auth_verified_no_policy";
  }
  return "failed";
}

/**
 * Returns exit code 1 whenever a critical check fails:
 * - T2 or T8 ran and was NOT rejected with HTTP 401 (or rejected at Entra before Work IQ)
 * - T3 or T7 ran and ended with status === "failed" (or "error" / "rejected")
 * - T7 leaked Alice's private canary
 */
export function evaluateVerificationExitCode(report) {
  const tests = report?.tests ?? {};

  for (const id of ["T2", "T8"]) {
    const t = tests[id];
    if (!t || t.status === "skipped") continue;
    const rejected401 =
      t.status === "verified_rejected_at_entra" ||
      (t.status === "verified_rejected" && t.workiqInitialize?.httpStatus === 401);
    if (!rejected401) return 1;
  }

  const t3 = tests.T3;
  if (t3 && t3.status !== "skipped") {
    if (t3.status === "failed" || t3.status === "error") return 1;
  }

  const t7 = tests.T7;
  if (t7 && t7.status !== "skipped") {
    if (
      t7.status === "failed" ||
      t7.status === "error" ||
      t7.status === "rejected" ||
      t7.aclIsolation?.leaked === true
    ) {
      return 1;
    }
  }

  return 0;
}

export function summarizeToolResult(res) {
  const r = res.jsonrpc?.result;
  const firstText = r?.content?.find((c) => c.type === "text")?.text;
  return {
    httpStatus: res.diag.status,
    latencyMs: res.diag.latencyMs,
    requestId: res.diag.requestId,
    wwwAuthenticate: res.diag.wwwAuthenticate,
    isError: !r || Boolean(r.isError) || Boolean(res.jsonrpc?.error) || res.diag.status >= 400,
    noPolicy: isNoPolicyResult(res),
    rpcError: res.jsonrpc?.error ?? null,
    structuredKeys: r?.structuredContent ? Object.keys(r.structuredContent) : [],
    textPreview: firstText ? firstText.slice(0, 300) : res.rawBody?.slice(0, 300) ?? null,
  };
}

function summarizeOAuthError(err) {
  if (err instanceof AgentTokenExchangeError) {
    return {
      type: "AgentTokenExchangeError",
      hop: err.hop,
      status: err.status,
      oauthError: err.oauthError,
      errorCodes: err.errorCodes ?? [],
      description: err.description,
    };
  }
  if (err instanceof OAuthError) {
    return {
      type: "OAuthError",
      status: err.status,
      oauthError: err.oauthError,
      errorCodes: err.errorCodes ?? [],
      description: err.description,
    };
  }
  return { type: "Error", message: err instanceof Error ? err.message : String(err) };
}

async function runCli() {
  const argv = process.argv.slice(2);
  const opt = (flag, fallback) => {
    const idx = argv.indexOf(`--${flag}`);
    return idx >= 0 && argv[idx + 1] && !argv[idx + 1].startsWith("--") ? argv[idx + 1] : fallback;
  };
  const envFile = opt("env-file", path.resolve(process.cwd(), ".env"));
  const outPath = opt("out", null);
  const seedManifestArg = opt("seed-manifest", null);
  const onlyTests = opt("only", null)?.split(",").map((s) => s.trim().toUpperCase()) ?? null;
  const queryText = opt("query", "Project Kestrel status updates");

  loadDotEnv(envFile);
  const cfg = loadConfig(process.env);

  if (!cfg.tenantId || !cfg.clientId) {
    console.error(
      "Missing TENANT_ID or CLIENT_ID. Copy .env.example to .env (or pass --env-file <path>) and run again.",
    );
    process.exit(1);
  }

  const { path: seedManifestPath, manifest: seedManifest } = loadSeedManifest(seedManifestArg);
  const seedTargets = resolveSeedTargets(seedManifest);

  const shouldRun = (id) => !onlyTests || onlyTests.includes(id);
  const telemetry = new TelemetryLedger(cfg.telemetryPath);

  const report = {
    runAt: new Date().toISOString(),
    tenantId: cfg.tenantId,
    workiqMcpEndpoint: cfg.workiqMcpEndpoint,
    seedManifestPath,
    tests: {},
  };

  // ---------------------------------------------------------------------------
  // T1: Baseline public-client delegated token (when PUBLIC_CLIENT_ID + PUBLIC_VAULT_PATH provided)
  // ---------------------------------------------------------------------------
  if (shouldRun("T1")) {
    console.log("\n=== T1: Baseline delegated token (public client) against Work IQ ===");
    const publicClientId = (process.env.PUBLIC_CLIENT_ID ?? "").trim();
    const publicVaultPath = (process.env.PUBLIC_VAULT_PATH ?? "").trim();
    if (!publicClientId || !publicVaultPath || !cfg.vaultEncryptionKey) {
      report.tests.T1 = {
        status: "skipped",
        reason: "Set PUBLIC_CLIENT_ID and PUBLIC_VAULT_PATH to run public-client T1 baseline alongside T3",
      };
    } else {
      try {
        const pubVault = new EncryptedTokenVault(publicVaultPath, cfg.vaultEncryptionKey);
        const pubOid = (process.env.TEST_USER_OID ?? "").trim() || pubVault.listOids()[0];
        if (!pubOid) throw new Error("No user enrolled in PUBLIC_VAULT_PATH");
        const tok = await acquireTokenSilent({
          tenantId: cfg.tenantId,
          clientId: publicClientId,
          vault: pubVault,
          oid: pubOid,
          scopes: WORKIQ_SILENT_SCOPES,
        });
        const client = new WorkIqMcpClient({
          accessToken: tok.accessToken,
          endpoint: cfg.workiqMcpEndpoint,
          userOid: pubOid,
          telemetryMode: "workiq-delegated",
          telemetry,
        });
        const init = await client.initialize();
        const initOk = init.diag.status === 200 && Boolean(init.jsonrpc?.result) && !init.jsonrpc?.error;
        const toolsRes = initOk ? await client.listTools() : null;
        const retrieveRes = initOk ? await client.retrieve({ query: queryText, maxResults: 3 }) : null;
        const fetchRes = initOk
          ? await client.fetch({ entityUrls: ["/me?$select=displayName,jobTitle"] })
          : null;
        const askRes = initOk ? await client.ask({ question: SHARED_ASK_QUESTION }) : null;
        report.tests.T1 = {
          status: classifyWorkIqProbe({
            init,
            retrieve: retrieveRes,
            fetch: fetchRes,
            ask: askRes,
          }),
          claims: tok.claims,
          initialize: {
            httpStatus: init.diag.status,
            latencyMs: init.diag.latencyMs,
            serverInfo: init.jsonrpc?.result?.serverInfo ?? null,
          },
          toolsList: toolsRes
            ? { httpStatus: toolsRes.diag.status, count: toolsRes.jsonrpc?.result?.tools?.length ?? 0 }
            : null,
          retrieve: retrieveRes ? summarizeToolResult(retrieveRes) : null,
          fetch: fetchRes ? summarizeToolResult(fetchRes) : null,
          ask: askRes ? summarizeToolResult(askRes) : null,
        };
      } catch (err) {
        report.tests.T1 = { status: "failed", error: summarizeOAuthError(err) };
      }
    }
    console.log(JSON.stringify(report.tests.T1, null, 2));
  }

  // ---------------------------------------------------------------------------
  // T2: App-only client credentials against Work IQ
  // ---------------------------------------------------------------------------
  if (shouldRun("T2")) {
    console.log("\n=== T2: App-only (client_credentials) against Work IQ ===");
    if (!cfg.clientSecret) {
      report.tests.T2 = { status: "skipped", reason: "CLIENT_SECRET not set" };
    } else {
      try {
        const token = await acquireAppOnlyToken({
          tenantId: cfg.tenantId,
          clientId: cfg.clientId,
          clientSecret: cfg.clientSecret,
          scope: `${WORKIQ_RESOURCE}/.default`,
        });
        const client = new WorkIqMcpClient({
          accessToken: token.accessToken,
          endpoint: cfg.workiqMcpEndpoint,
          userOid: "app-only",
          telemetryMode: "workiq-app-only",
          telemetry,
        });
        const init = await client.initialize();
        report.tests.T2 = {
          status: init.diag.status === 401 ? "verified_rejected" : "failed",
          entraTokenIssued: true,
          claims: token.claims,
          workiqInitialize: {
            httpStatus: init.diag.status,
            latencyMs: init.diag.latencyMs,
            requestId: init.diag.requestId,
            wwwAuthenticate: init.diag.wwwAuthenticate,
            bodyPreview: init.rawBody?.slice(0, 400) ?? JSON.stringify(init.jsonrpc ?? null).slice(0, 400),
          },
        };
      } catch (err) {
        report.tests.T2 = {
          status: "verified_rejected_at_entra",
          entraTokenIssued: false,
          error: summarizeOAuthError(err),
        };
      }
    }
    console.log(JSON.stringify(report.tests.T2, null, 2));
  }

  // ---------------------------------------------------------------------------
  // T3: Confidential client + encrypted refresh token (2 unattended cycles)
  // ---------------------------------------------------------------------------
  let targetOid = (process.env.TEST_USER_OID ?? "").trim() || null;
  let vault = null;
  if (cfg.vaultEncryptionKey) {
    vault = new EncryptedTokenVault(cfg.vaultPath, cfg.vaultEncryptionKey);
    if (!targetOid) {
      targetOid = vault.listOids()[0] ?? null;
    }
  }

  if (shouldRun("T3")) {
    console.log("\n=== T3: Unattended stored refresh token (confidential client, 2 cycles) ===");
    if (!vault || !targetOid) {
      report.tests.T3 = {
        status: "skipped",
        reason: "No enrolled user in vault. Set VAULT_ENCRYPTION_KEY and run `npm run enroll` first.",
      };
    } else {
      try {
        const cycle1 = await acquireTokenSilent({
          tenantId: cfg.tenantId,
          clientId: cfg.clientId,
          clientSecret: cfg.clientSecret,
          vault,
          oid: targetOid,
          scopes: WORKIQ_SILENT_SCOPES,
        });
        const cycle2 = await acquireTokenSilent({
          tenantId: cfg.tenantId,
          clientId: cfg.clientId,
          clientSecret: cfg.clientSecret,
          vault,
          oid: targetOid,
          scopes: WORKIQ_SILENT_SCOPES,
        });

        const client = new WorkIqMcpClient({
          accessToken: cycle2.accessToken,
          endpoint: cfg.workiqMcpEndpoint,
          userOid: targetOid,
          telemetryMode: "workiq-refresh",
          telemetry,
        });

        const init = await client.initialize();
        const initOk = init.diag.status === 200 && Boolean(init.jsonrpc?.result) && !init.jsonrpc?.error;
        const toolsRes = initOk ? await client.listTools() : null;
        const agentsRes = initOk ? await client.listAgents() : null;
        const pathsRes = initOk ? await client.searchPaths({ query: "my calendar events" }) : null;
        const schemaRes = initOk
          ? await client.getSchema({ path: "/me/events", operationType: "fetch" })
          : null;
        const retrieveRes = initOk ? await client.retrieve({ query: queryText, maxResults: 3 }) : null;
        const fetchRes = initOk
          ? await client.fetch({ entityUrls: ["/me?$select=displayName,jobTitle"] })
          : null;
        const sharedDocFetchRes =
          initOk && seedTargets.sharedDocUrl
            ? await client.fetch({ entityUrls: [seedTargets.sharedDocUrl] })
            : null;
        const askRes = initOk ? await client.ask({ question: SHARED_ASK_QUESTION }) : null;
        const aclCanaryFetchRes =
          initOk && seedTargets.privateDocUrl
            ? await client.fetch({ entityUrls: [seedTargets.privateDocUrl] })
            : null;
        const aclCanaryAskRes = initOk ? await client.ask({ question: PRIVATE_CANARY_ASK_QUESTION }) : null;

        const status = classifyWorkIqProbe({
          init,
          retrieve: retrieveRes,
          fetch: fetchRes,
          ask: askRes,
          sharedDocFetch: sharedDocFetchRes,
          canaryLeaked: false,
        });

        report.tests.T3 = {
          status,
          cyclesSucceeded: 2,
          refreshRotated: { cycle1: Boolean(cycle1.refreshToken), cycle2: Boolean(cycle2.refreshToken) },
          claimsCycle1: cycle1.claims,
          claimsCycle2: cycle2.claims,
          initialize: {
            httpStatus: init.diag.status,
            latencyMs: init.diag.latencyMs,
            mcpSessionId: Boolean(init.diag.mcpSessionId),
            protocolVersion: init.jsonrpc?.result?.protocolVersion ?? null,
            serverInfo: init.jsonrpc?.result?.serverInfo ?? null,
          },
          toolsList: toolsRes
            ? {
                httpStatus: toolsRes.diag.status,
                count: toolsRes.jsonrpc?.result?.tools?.length ?? 0,
                names: (toolsRes.jsonrpc?.result?.tools ?? []).map((t) => t.name),
              }
            : null,
          listAgents: agentsRes ? summarizeToolResult(agentsRes) : null,
          searchPaths: pathsRes ? summarizeToolResult(pathsRes) : null,
          getSchema: schemaRes ? summarizeToolResult(schemaRes) : null,
          retrieve: retrieveRes ? summarizeToolResult(retrieveRes) : null,
          fetch: fetchRes ? summarizeToolResult(fetchRes) : null,
          sharedDocFetch: !seedManifest
            ? "skipped_no_manifest"
            : sharedDocFetchRes
              ? {
                  ...summarizeToolResult(sharedDocFetchRes),
                  targetFile: seedTargets.sharedDoc?.fileName ?? SHARED_DOC_FILE,
                  entityUrl: seedTargets.sharedDocUrl,
                }
              : null,
          ask: askRes ? summarizeToolResult(askRes) : null,
          aclCanaryFetch: !seedManifest
            ? "skipped_no_manifest"
            : !seedTargets.privateDocUrl
              ? "skipped_no_private_item"
              : aclCanaryFetchRes
                ? {
                    ...summarizeToolResult(aclCanaryFetchRes),
                    targetFile: seedTargets.privateDoc?.fileName ?? PRIVATE_CANARY_FILE,
                    entityUrl: seedTargets.privateDocUrl,
                    accessible: didPrivateCanaryFetchLeak(aclCanaryFetchRes),
                  }
                : null,
          aclCanaryAsk: aclCanaryAskRes
            ? {
                ...summarizeToolResult(aclCanaryAskRes),
                canary: PRIVATE_CANARY_MARKER,
                canaryFound: didPrivateCanaryAskLeak(aclCanaryAskRes),
              }
            : null,
        };
      } catch (err) {
        report.tests.T3 = { status: "failed", error: summarizeOAuthError(err) };
      }
    }
    console.log(JSON.stringify(report.tests.T3, null, 2));
  }

  // ---------------------------------------------------------------------------
  // T7: Entra Agent User (3-hop user_fic) against Work IQ MCP + Graph /me + ACL Canary
  // ---------------------------------------------------------------------------
  if (shouldRun("T7")) {
    console.log("\n=== T7: Entra Agent User (3-hop user_fic) against Work IQ ===");
    if (!cfg.agentUser) {
      report.tests.T7 = {
        status: "skipped",
        reason: "AGENT_BLUEPRINT_APP_ID / AGENT_IDENTITY_APP_ID / AGENT_USER_OBJECT_ID not configured",
      };
    } else {
      try {
        const wiqToken = await acquireAgentUserToken(cfg.agentUser, {
          scope: `${WORKIQ_RESOURCE}/.default`,
        });
        const client = new WorkIqMcpClient({
          accessToken: wiqToken.accessToken,
          endpoint: cfg.workiqMcpEndpoint,
          userOid: wiqToken.claims.oid ?? cfg.agentUser.agentUserObjectId ?? "agent-user",
          telemetryMode: "workiq-agent-user",
          telemetry,
        });

        const init = await client.initialize();
        const initOk = init.diag.status === 200 && Boolean(init.jsonrpc?.result) && !init.jsonrpc?.error;
        const toolsRes = initOk ? await client.listTools() : null;
        const agentsRes = initOk ? await client.listAgents() : null;
        const retrieveRes = initOk ? await client.retrieve({ query: queryText, maxResults: 3 }) : null;
        const fetchRes = initOk
          ? await client.fetch({ entityUrls: ["/me?$select=displayName,userPrincipalName"] })
          : null;
        const sharedDocFetchRes =
          initOk && seedTargets.sharedDocUrl
            ? await client.fetch({ entityUrls: [seedTargets.sharedDocUrl] })
            : null;
        const askRes = initOk ? await client.ask({ question: SHARED_ASK_QUESTION }) : null;
        const aclCanaryFetchRes =
          initOk && seedTargets.privateDocUrl
            ? await client.fetch({ entityUrls: [seedTargets.privateDocUrl] })
            : null;
        const aclCanaryAskRes = initOk ? await client.ask({ question: PRIVATE_CANARY_ASK_QUESTION }) : null;

        const fetchLeaked = aclCanaryFetchRes ? didPrivateCanaryFetchLeak(aclCanaryFetchRes) : false;
        const askLeaked = aclCanaryAskRes ? didPrivateCanaryAskLeak(aclCanaryAskRes) : false;
        const canaryLeaked = fetchLeaked || askLeaked;

        // Cross-check Graph /v1.0/me with the same 3-hop Agent User pattern.
        let graphMe = null;
        try {
          const gTok = await acquireAgentUserToken(cfg.agentUser, {
            scope: "https://graph.microsoft.com/.default",
          });
          const meRes = await fetch("https://graph.microsoft.com/v1.0/me?$select=id,displayName,userPrincipalName", {
            headers: { authorization: `Bearer ${gTok.accessToken}` },
          });
          const meJson = await meRes.json().catch(() => null);
          graphMe = {
            httpStatus: meRes.status,
            claims: gTok.claims,
            id: meJson?.id ?? null,
            displayName: meJson?.displayName ?? null,
            error: meJson?.error ?? null,
          };
        } catch (gErr) {
          graphMe = { error: summarizeOAuthError(gErr) };
        }

        const status = classifyWorkIqProbe({
          init,
          retrieve: retrieveRes,
          fetch: fetchRes,
          ask: askRes,
          sharedDocFetch: sharedDocFetchRes,
          canaryLeaked,
        });

        report.tests.T7 = {
          status,
          workiqTokenClaims: wiqToken.claims,
          initialize: {
            httpStatus: init.diag.status,
            latencyMs: init.diag.latencyMs,
            requestId: init.diag.requestId,
            wwwAuthenticate: init.diag.wwwAuthenticate,
            mcpSessionId: Boolean(init.diag.mcpSessionId),
            serverInfo: init.jsonrpc?.result?.serverInfo ?? null,
            rawPreview: init.rawBody?.slice(0, 400) ?? null,
          },
          toolsList: toolsRes
            ? {
                httpStatus: toolsRes.diag.status,
                count: toolsRes.jsonrpc?.result?.tools?.length ?? 0,
                names: (toolsRes.jsonrpc?.result?.tools ?? []).map((t) => t.name),
              }
            : null,
          listAgents: agentsRes ? summarizeToolResult(agentsRes) : null,
          retrieve: retrieveRes ? summarizeToolResult(retrieveRes) : null,
          fetch: fetchRes ? summarizeToolResult(fetchRes) : null,
          sharedDocFetch: !seedManifest
            ? "skipped_no_manifest"
            : sharedDocFetchRes
              ? {
                  ...summarizeToolResult(sharedDocFetchRes),
                  targetFile: seedTargets.sharedDoc?.fileName ?? SHARED_DOC_FILE,
                  entityUrl: seedTargets.sharedDocUrl,
                }
              : null,
          ask: askRes ? summarizeToolResult(askRes) : null,
          aclCanaryFetch: !seedManifest
            ? "skipped_no_manifest"
            : !seedTargets.privateDocUrl
              ? "skipped_no_private_item"
              : aclCanaryFetchRes
                ? {
                    ...summarizeToolResult(aclCanaryFetchRes),
                    targetFile: seedTargets.privateDoc?.fileName ?? PRIVATE_CANARY_FILE,
                    entityUrl: seedTargets.privateDocUrl,
                    blocked: !fetchLeaked,
                    leaked: fetchLeaked,
                  }
                : null,
          aclCanaryAsk: aclCanaryAskRes
            ? {
                ...summarizeToolResult(aclCanaryAskRes),
                canary: PRIVATE_CANARY_MARKER,
                leaked: askLeaked,
              }
            : null,
          aclIsolation: {
            canary: PRIVATE_CANARY_MARKER,
            manifestLoaded: Boolean(seedManifest),
            fetchLeaked,
            askLeaked,
            leaked: canaryLeaked,
          },
          graphMe,
        };
      } catch (err) {
        report.tests.T7 = { status: "failed", error: summarizeOAuthError(err) };
      }
    }
    console.log(JSON.stringify(report.tests.T7, null, 2));
  }

  // ---------------------------------------------------------------------------
  // T8: Entra Agent Identity autonomous (2-hop app-only) against Work IQ
  // ---------------------------------------------------------------------------
  if (shouldRun("T8")) {
    console.log("\n=== T8: Entra Agent Identity autonomous (2-hop app-only) against Work IQ ===");
    if (!cfg.agentUser) {
      report.tests.T8 = { status: "skipped", reason: "Agent Blueprint / Agent Identity not configured" };
    } else {
      try {
        const appTok = await acquireAgentIdentityAppToken(cfg.agentUser, {
          scope: `${WORKIQ_RESOURCE}/.default`,
        });
        const client = new WorkIqMcpClient({
          accessToken: appTok.accessToken,
          endpoint: cfg.workiqMcpEndpoint,
          userOid: "agent-identity-app-only",
          telemetryMode: "workiq-app-only",
          telemetry,
        });
        const init = await client.initialize();
        report.tests.T8 = {
          status: init.diag.status === 401 ? "verified_rejected" : "failed",
          entraTokenIssued: true,
          claims: appTok.claims,
          workiqInitialize: {
            httpStatus: init.diag.status,
            requestId: init.diag.requestId,
            wwwAuthenticate: init.diag.wwwAuthenticate,
            bodyPreview: init.rawBody?.slice(0, 400) ?? null,
          },
        };
      } catch (err) {
        report.tests.T8 = {
          status: "verified_rejected_at_entra",
          entraTokenIssued: false,
          error: summarizeOAuthError(err),
        };
      }
    }
    console.log(JSON.stringify(report.tests.T8, null, 2));
  }

  // ---------------------------------------------------------------------------
  // T9: Free Microsoft Graph Copilot Retrieval + Chat API via stored refresh token
  // ---------------------------------------------------------------------------
  if (shouldRun("T9")) {
    console.log("\n=== T9: Microsoft Graph Copilot Retrieval & Chat via stored refresh token ===");
    if (!vault || !targetOid) {
      report.tests.T9 = {
        status: "skipped",
        reason: "No enrolled user in vault. Run `npm run enroll` first.",
      };
    } else {
      try {
        const graphTok = await acquireTokenSilent({
          tenantId: cfg.tenantId,
          clientId: cfg.clientId,
          clientSecret: cfg.clientSecret,
          vault,
          oid: targetOid,
          scopes: GRAPH_COPILOT_SILENT_SCOPES,
        });
        const gClient = new GraphCopilotClient({
          accessToken: graphTok.accessToken,
          userOid: targetOid,
          telemetry,
        });
        const retrieval = await gClient.retrieve({
          queryString: "project",
          dataSource: "oneDriveBusiness",
          maximumNumberOfResults: 3,
        });
        const chat = await gClient.chat({
          question: "Summarize what my files say about project status.",
        });

        // Verify app-only client credentials is rejected on Graph Copilot Retrieval as well.
        let appOnlyRetrieval = null;
        if (cfg.clientSecret) {
          try {
            const appGraphTok = await acquireAppOnlyToken({
              tenantId: cfg.tenantId,
              clientId: cfg.clientId,
              clientSecret: cfg.clientSecret,
              scope: "https://graph.microsoft.com/.default",
            });
            const appGClient = new GraphCopilotClient({
              accessToken: appGraphTok.accessToken,
              userOid: "app-only",
            });
            const r = await appGClient.retrieve({ queryString: "project", dataSource: "oneDriveBusiness" });
            appOnlyRetrieval = { status: r.status, error: r.error ?? null };
          } catch (err) {
            appOnlyRetrieval = { error: summarizeOAuthError(err) };
          }
        }

        report.tests.T9 = {
          status: retrieval.status === 200 && chat.chatStatus === 200 ? "verified" : "partial",
          claims: graphTok.claims,
          retrieval: {
            httpStatus: retrieval.status,
            latencyMs: retrieval.latencyMs,
            hitCount: retrieval.hits.length,
            firstHitHost: retrieval.hits[0]?.webUrl ? new URL(retrieval.hits[0].webUrl).host : null,
            firstHitType: retrieval.hits[0]?.resourceType ?? null,
            error: retrieval.error ?? null,
          },
          chat: {
            conversationStatus: chat.conversationStatus,
            chatStatus: chat.chatStatus,
            latencyMs: chat.latencyMs,
            answerChars: chat.answerText?.length ?? 0,
            attributionCount: chat.attributions?.length ?? 0,
            answerPreview: chat.answerText?.slice(0, 240) ?? null,
            error: chat.error ?? null,
          },
          appOnlyRetrieval,
        };
      } catch (err) {
        report.tests.T9 = { status: "error", error: summarizeOAuthError(err) };
      }
    }
    console.log(JSON.stringify(report.tests.T9, null, 2));
  }

  if (outPath) {
    const dir = path.dirname(outPath);
    if (dir && dir !== ".") mkdirSync(dir, { recursive: true });
    writeFileSync(outPath, JSON.stringify(report, null, 2), { encoding: "utf8", mode: 0o600 });
    console.log(`\nSaved verification report (no tokens) to ${outPath}`);
  }

  console.log("\n" + formatTelemetryReport(summarizeTelemetry(telemetry.readAll())));

  const exitCode = evaluateVerificationExitCode(report);
  if (exitCode !== 0) {
    process.exitCode = exitCode;
  }
}

if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))) {
  runCli().catch((err) => {
    console.error("Verification failed:", err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
