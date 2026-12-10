import crypto from "node:crypto";
import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { ENTRA_LOGIN_BASE, loadDotEnv, resolveEnvFileArg } from "./config.js";
import { JsonFactStore } from "./memory-worker.js";

export const MICROSOFT_ENTERPRISE_TOKEN_STORE_APP_ID = "ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b";
export const SUPPORTED_MCP_PROTOCOL_VERSIONS = ["2025-03-26", "2025-06-18"] as const;
export const DEFAULT_REQUIRED_SCOPE = "access_as_user";
export const DEFAULT_JWKS_TTL_MS = 10 * 60 * 1000;
export const DEFAULT_JWKS_TIMEOUT_MS = 15_000;
export const DEFAULT_CLOCK_SKEW_MS = 5_000;
export const MAX_REQUEST_BODY_BYTES = 1024 * 1024;
export const FEDERATED_SERVER_NAME = "shared-memory-federated-mcp";
export const FEDERATED_SERVER_VERSION = "0.1.0";

const BASE64URL_RE = /^[A-Za-z0-9_-]+$/;

const STOP_WORDS = new Set([
  "a",
  "an",
  "and",
  "are",
  "as",
  "at",
  "be",
  "by",
  "did",
  "do",
  "does",
  "for",
  "from",
  "has",
  "have",
  "how",
  "in",
  "is",
  "it",
  "me",
  "my",
  "of",
  "on",
  "or",
  "our",
  "that",
  "the",
  "their",
  "them",
  "there",
  "these",
  "they",
  "this",
  "to",
  "us",
  "was",
  "we",
  "were",
  "what",
  "when",
  "where",
  "which",
  "who",
  "why",
  "with",
]);

export interface EntraJwk {
  kty?: string;
  kid?: string;
  use?: string;
  alg?: string;
  n?: string;
  e?: string;
  [key: string]: unknown;
}

export interface VerifiedEntraCaller {
  oid: string;
  tid: string;
  aud: string;
  azp: string;
  scp: string[];
  exp: number;
  nbf?: number;
  iat?: number;
  sub?: string;
  upn?: string;
  preferredUsername?: string;
  name?: string;
  kid: string;
}

export class BearerAuthError extends Error {
  readonly code: string;
  readonly status = 401;

  constructor(code: string, message: string) {
    super(message);
    this.name = "BearerAuthError";
    this.code = code;
  }
}

export interface JwksKeyCacheOptions {
  tenantId: string;
  jwksBaseUrl?: string;
  ttlMs?: number;
  timeoutMs?: number;
  fetchImpl?: typeof fetch;
}

/**
 * Fetches, parses, and caches Microsoft Entra v2 RS256 JWKS public keys.
 * Refreshes automatically when TTL expires or an unknown `kid` appears (key rotation).
 */
export class JwksKeyCache {
  readonly tenantId: string;
  readonly jwksUrl: string;
  private readonly ttlMs: number;
  private readonly timeoutMs: number;
  private readonly fetchImpl: typeof fetch;
  private keysByKid = new Map<string, crypto.KeyObject>();
  private loadedAt = 0;
  private lastUnknownKidRefreshAt = 0;
  private readonly unknownKidCooldownMs: number;
  private pendingRefresh: Promise<void> | null = null;

  constructor(options: JwksKeyCacheOptions & { unknownKidCooldownMs?: number }) {
    const tenantId = options.tenantId.trim();
    if (!tenantId) {
      throw new Error("JwksKeyCache requires a non-empty tenantId");
    }
    this.tenantId = tenantId;
    const base = (options.jwksBaseUrl ?? ENTRA_LOGIN_BASE).trim().replace(/\/+$/, "");
    this.jwksUrl = `${base}/${encodeURIComponent(tenantId)}/discovery/v2.0/keys`;
    this.ttlMs = options.ttlMs ?? DEFAULT_JWKS_TTL_MS;
    this.timeoutMs = options.timeoutMs ?? DEFAULT_JWKS_TIMEOUT_MS;
    this.unknownKidCooldownMs = options.unknownKidCooldownMs ?? 30_000;
    this.fetchImpl = options.fetchImpl ?? fetch;
  }

  private async fetchAndPopulate(): Promise<void> {
    if (this.pendingRefresh) {
      return this.pendingRefresh;
    }
    const run = (async () => {
      let res: Response;
      try {
        res = await this.fetchImpl(this.jwksUrl, {
          method: "GET",
          headers: { accept: "application/json" },
          signal: AbortSignal.timeout(this.timeoutMs),
        });
      } catch (err) {
        throw new BearerAuthError(
          "jwks_fetch_failed",
          `Failed to fetch Entra JWKS: ${err instanceof Error ? err.message : String(err)}`,
        );
      }
      if (!res.ok) {
        throw new BearerAuthError(
          "jwks_http_error",
          `Entra JWKS endpoint returned HTTP ${res.status}`,
        );
      }

      let body: unknown;
      try {
        body = await res.json();
      } catch {
        throw new BearerAuthError("jwks_invalid_json", "Entra JWKS response was not valid JSON");
      }

      const rawKeys =
        body && typeof body === "object" && Array.isArray((body as { keys?: unknown }).keys)
          ? ((body as { keys: unknown[] }).keys as EntraJwk[])
          : null;
      if (!rawKeys) {
        throw new BearerAuthError("jwks_missing_keys", "Entra JWKS response missing keys array");
      }

      const nextKeys = new Map<string, crypto.KeyObject>();
      for (const jwk of rawKeys) {
        if (!jwk || typeof jwk !== "object") continue;
        if (jwk.kty !== "RSA") continue;
        if (typeof jwk.kid !== "string" || !jwk.kid.trim()) continue;
        if (typeof jwk.n !== "string" || typeof jwk.e !== "string") continue;
        if (jwk.use && jwk.use !== "sig") continue;
        try {
          const publicKey = crypto.createPublicKey({
            key: { kty: "RSA", n: jwk.n, e: jwk.e },
            format: "jwk",
          });
          nextKeys.set(jwk.kid, publicKey);
        } catch {
          // Skip malformed individual key entries without discarding valid keys.
        }
      }

      if (nextKeys.size === 0) {
        throw new BearerAuthError("jwks_no_rsa_keys", "Entra JWKS returned zero usable RSA signing keys");
      }

      this.keysByKid = nextKeys;
      this.loadedAt = Date.now();
    })();

    this.pendingRefresh = run;
    try {
      await run;
    } finally {
      this.pendingRefresh = null;
    }
  }

  async getPublicKey(kid: string, nowMs = Date.now()): Promise<crypto.KeyObject> {
    const expired = this.loadedAt === 0 || nowMs - this.loadedAt >= this.ttlMs;
    let refreshedNow = false;
    if (expired) {
      await this.fetchAndPopulate();
      refreshedNow = true;
    }

    const existing = this.keysByKid.get(kid);
    if (existing) {
      return existing;
    }

    // Automatic cache refresh on unknown kid to support seamless Entra signing key rotation,
    // with a negative-cache cooldown after a miss so random unauthenticated kids cannot force per-request JWKS fetches.
    const canRefreshForUnknownKid =
      !refreshedNow &&
      (this.lastUnknownKidRefreshAt === 0 || nowMs - this.lastUnknownKidRefreshAt >= this.unknownKidCooldownMs);
    if (canRefreshForUnknownKid) {
      await this.fetchAndPopulate();
      const rotated = this.keysByKid.get(kid);
      if (rotated) {
        this.lastUnknownKidRefreshAt = 0;
        return rotated;
      }
      this.lastUnknownKidRefreshAt = nowMs;
    }

    throw new BearerAuthError("unknown_kid", `Signing key '${kid}' not found in Entra JWKS`);
  }
}

export interface VerifyEntraTokenOptions {
  tenantId: string;
  allowedAudiences: readonly string[];
  expectedAzp?: string | readonly string[];
  requiredScope?: string;
  jwksCache?: JwksKeyCache;
  jwksBaseUrl?: string;
  jwksTtlMs?: number;
  jwksTimeoutMs?: number;
  clockSkewMs?: number;
  nowMs?: number;
  fetchImpl?: typeof fetch;
}

function parseJsonObjectFromBase64Url(segment: string, label: string): Record<string, unknown> {
  let decoded: string;
  try {
    decoded = Buffer.from(segment, "base64url").toString("utf8");
  } catch {
    throw new BearerAuthError("malformed_token", `Invalid base64url encoding in JWT ${label}`);
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(decoded);
  } catch {
    throw new BearerAuthError("malformed_token", `Invalid JSON in JWT ${label}`);
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    throw new BearerAuthError("malformed_token", `JWT ${label} must be a JSON object`);
  }
  return parsed as Record<string, unknown>;
}

/**
 * Verifies an inbound Microsoft Entra v2 RS256 bearer token fail-closed:
 * pins `alg === "RS256"`, verifies the RSA-SHA256 signature against tenant JWKS,
 * and enforces `tid`, `aud`, `exp`, optional `nbf`, `azp`/`appid`, `scp`, and `oid`.
 */
export async function verifyEntraBearerToken(
  token: string,
  options: VerifyEntraTokenOptions,
): Promise<VerifiedEntraCaller> {
  const tenantId = options.tenantId.trim();
  if (!tenantId) {
    throw new BearerAuthError("misconfigured_tenant", "Server tenantId is not configured");
  }

  const allowedAudiences = new Set(
    options.allowedAudiences.map((a) => a.trim()).filter((a) => a.length > 0),
  );
  if (allowedAudiences.size === 0) {
    throw new BearerAuthError("misconfigured_audience", "Server allowedAudiences is empty");
  }

  const expectedAzpList =
    options.expectedAzp === undefined
      ? [MICROSOFT_ENTERPRISE_TOKEN_STORE_APP_ID]
      : Array.isArray(options.expectedAzp)
        ? options.expectedAzp
        : [options.expectedAzp];
  const expectedAzpSet = new Set(
    expectedAzpList.map((a) => a.trim()).filter((a) => a.length > 0),
  );
  if (expectedAzpSet.size === 0) {
    throw new BearerAuthError("misconfigured_azp", "Server expectedAzp is empty");
  }

  const requiredScope = (options.requiredScope ?? DEFAULT_REQUIRED_SCOPE).trim();
  if (!requiredScope) {
    throw new BearerAuthError("misconfigured_scope", "Server requiredScope is empty");
  }

  if (typeof token !== "string" || !token.trim()) {
    throw new BearerAuthError("missing_token", "Missing bearer token");
  }
  const parts = token.trim().split(".");
  if (
    parts.length !== 3 ||
    !parts[0] ||
    !parts[1] ||
    !parts[2] ||
    !BASE64URL_RE.test(parts[0]) ||
    !BASE64URL_RE.test(parts[1]) ||
    !BASE64URL_RE.test(parts[2])
  ) {
    throw new BearerAuthError("malformed_token", "Bearer token is not a valid compact JWS");
  }

  const [headerB64, payloadB64, signatureB64] = parts;
  const header = parseJsonObjectFromBase64Url(headerB64, "header");
  if (header.alg !== "RS256") {
    throw new BearerAuthError(
      "unsupported_alg",
      `Unsupported JWT alg '${String(header.alg ?? "")}'; only RS256 is accepted`,
    );
  }

  const kid = typeof header.kid === "string" ? header.kid.trim() : "";
  if (!kid) {
    throw new BearerAuthError("missing_kid", "JWT header missing kid");
  }

  const payload = parseJsonObjectFromBase64Url(payloadB64, "payload");
  const signatureBuf = Buffer.from(signatureB64, "base64url");
  if (signatureBuf.length === 0) {
    throw new BearerAuthError("invalid_signature", "JWT signature is empty");
  }

  const nowMs = options.nowMs ?? Date.now();
  const clockSkewMs = options.clockSkewMs ?? DEFAULT_CLOCK_SKEW_MS;
  const cache =
    options.jwksCache ??
    new JwksKeyCache({
      tenantId,
      jwksBaseUrl: options.jwksBaseUrl,
      ttlMs: options.jwksTtlMs,
      timeoutMs: options.jwksTimeoutMs,
      fetchImpl: options.fetchImpl,
    });

  const publicKey = await cache.getPublicKey(kid, nowMs);
  const signatureValid = crypto.verify(
    "RSA-SHA256",
    Buffer.from(`${headerB64}.${payloadB64}`),
    publicKey,
    signatureBuf,
  );
  if (!signatureValid) {
    throw new BearerAuthError("invalid_signature", "JWT RS256 signature verification failed");
  }

  const tid = typeof payload.tid === "string" ? payload.tid.trim() : "";
  if (tid !== tenantId) {
    throw new BearerAuthError("invalid_tid", "Token tenant (tid) does not match configured tenant");
  }

  const aud = typeof payload.aud === "string" ? payload.aud.trim() : "";
  if (!aud || !allowedAudiences.has(aud)) {
    throw new BearerAuthError("invalid_aud", "Token audience (aud) is not allowed");
  }

  const exp = payload.exp;
  if (typeof exp !== "number" || !Number.isFinite(exp)) {
    throw new BearerAuthError("invalid_exp", "Token missing finite numeric exp claim");
  }
  if (exp * 1000 <= nowMs - clockSkewMs) {
    throw new BearerAuthError("token_expired", "Token has expired");
  }

  let nbf: number | undefined;
  if (payload.nbf !== undefined) {
    if (typeof payload.nbf !== "number" || !Number.isFinite(payload.nbf)) {
      throw new BearerAuthError("invalid_nbf", "Token nbf claim must be a finite number");
    }
    if (payload.nbf * 1000 > nowMs + clockSkewMs) {
      throw new BearerAuthError("token_not_yet_valid", "Token is not valid yet (nbf)");
    }
    nbf = payload.nbf;
  }

  const azp =
    typeof payload.azp === "string" && payload.azp.trim()
      ? payload.azp.trim()
      : typeof payload.appid === "string" && payload.appid.trim()
        ? payload.appid.trim()
        : "";
  if (!azp || !expectedAzpSet.has(azp)) {
    throw new BearerAuthError(
      "invalid_azp",
      "Token authorized party (azp/appid) is not permitted",
    );
  }

  const scopes =
    typeof payload.scp === "string"
      ? payload.scp
          .trim()
          .split(/\s+/)
          .filter(Boolean)
      : [];
  if (!scopes.includes(requiredScope)) {
    throw new BearerAuthError(
      "insufficient_scope",
      `Token missing required delegated scope '${requiredScope}'`,
    );
  }

  const oid = typeof payload.oid === "string" ? payload.oid.trim() : "";
  if (!oid) {
    throw new BearerAuthError("missing_oid", "Token missing non-empty caller oid claim");
  }

  return {
    oid,
    tid,
    aud,
    azp,
    scp: scopes,
    exp,
    nbf,
    iat: typeof payload.iat === "number" && Number.isFinite(payload.iat) ? payload.iat : undefined,
    sub: typeof payload.sub === "string" ? payload.sub : undefined,
    upn: typeof payload.upn === "string" ? payload.upn : undefined,
    preferredUsername:
      typeof payload.preferred_username === "string" ? payload.preferred_username : undefined,
    name: typeof payload.name === "string" ? payload.name : undefined,
    kid,
  };
}

export type FederatedMemorySourceType =
  | "mcp-retain"
  | "note"
  | "workiq-retrieve"
  | "workiq-fetch"
  | "graph-copilot";

export interface FederatedMemoryRecord {
  id: string;
  ownerOid: string;
  ownerName?: string;
  partition: string;
  sourceType: FederatedMemorySourceType;
  sourceId: string;
  sourceUrl?: string;
  topic?: string;
  content: string;
  retrievedAt: string;
  createdAt: string;
}

export interface AccessiblePartitionQuery {
  callerOid: string;
  allowedPartitions: readonly string[];
}

export interface FederatedMemoryStore {
  listAccessible(
    query: AccessiblePartitionQuery,
  ): FederatedMemoryRecord[] | Promise<FederatedMemoryRecord[]>;
  add(
    input: Omit<FederatedMemoryRecord, "id" | "createdAt"> & { id?: string; createdAt?: string },
  ): FederatedMemoryRecord | Promise<FederatedMemoryRecord>;
}

/**
 * Atomic JSON-backed shared-memory store sharing the same on-disk JSON array contract
 * as `JsonFactStore` (`src/memory-worker.ts`), so Direction A and Direction B can read
 * and write the same store with strict partition-scoped access control.
 */
export class JsonFederatedMemoryStore implements FederatedMemoryStore {
  readonly filePath: string;

  constructor(filePath = "data/facts.json") {
    this.filePath = filePath;
  }

  private readAll(): FederatedMemoryRecord[] {
    if (!existsSync(this.filePath)) return [];
    const raw = readFileSync(this.filePath, "utf8");
    const parsed = JSON.parse(raw) as unknown;
    return Array.isArray(parsed) ? (parsed as FederatedMemoryRecord[]) : [];
  }

  private writeAll(records: FederatedMemoryRecord[]): void {
    const dir = path.dirname(this.filePath);
    if (dir && dir !== ".") mkdirSync(dir, { recursive: true });
    const tmp = `${this.filePath}.tmp.${process.pid}.${crypto.randomBytes(4).toString("hex")}`;
    writeFileSync(tmp, JSON.stringify(records, null, 2), { encoding: "utf8", mode: 0o600 });
    renameSync(tmp, this.filePath);
  }

  listAccessible(query: AccessiblePartitionQuery): FederatedMemoryRecord[] {
    const allowed = new Set(query.allowedPartitions);
    return this.readAll().filter((rec) => {
      if (typeof rec.partition === "string" && rec.partition.length > 0) {
        return allowed.has(rec.partition);
      }
      return rec.ownerOid === query.callerOid && allowed.has(`user:${query.callerOid}`);
    });
  }

  add(
    input: Omit<FederatedMemoryRecord, "id" | "createdAt"> & { id?: string; createdAt?: string },
  ): FederatedMemoryRecord {
    const records = this.readAll();
    const record: FederatedMemoryRecord = {
      ...input,
      id: input.id ?? `mem_${crypto.randomUUID()}`,
      createdAt: input.createdAt ?? new Date().toISOString(),
    };
    records.push(record);
    this.writeAll(records);
    return record;
  }
}

export type TeamMembershipSource =
  | ReadonlyMap<string, readonly string[]>
  | Record<string, readonly string[]>
  | ((caller: VerifiedEntraCaller) => readonly string[] | Promise<readonly string[]>);

export interface FederatedMcpServerOptions {
  tenantId: string;
  allowedAudiences: readonly string[];
  expectedAzp?: string | readonly string[];
  requiredScope?: string;
  /**
   * Maps each caller `oid` to the team IDs they belong to (for `team:<teamId>` partitions),
   * or resolves memberships dynamically from Entra/Graph. Defaults to no team memberships.
   */
  teamMembership?: TeamMembershipSource;
  /**
   * Accepts a `JsonFactStore` (from Direction A), `JsonFederatedMemoryStore`, or any custom
   * `FederatedMemoryStore` implementation (Postgres, DynamoDB, vector DB).
   */
  store?: FederatedMemoryStore | JsonFactStore;
  /**
   * Public HTTPS base URL advertised in RFC 9728 `/.well-known/oauth-protected-resource`
   * and `WWW-Authenticate: Bearer resource_metadata="..."` headers.
   */
  publicBaseUrl?: string;
  /**
   * When `false` (default), `initialize` and `tools/list` respond without a bearer token so
   * connector setup discovery probes succeed while `tools/call` always enforces RS256 auth.
   */
  requireAuthForDiscovery?: boolean;
  jwksCache?: JwksKeyCache;
  jwksBaseUrl?: string;
  jwksTtlMs?: number;
  jwksTimeoutMs?: number;
  clockSkewMs?: number;
  fetchImpl?: typeof fetch;
}

interface JsonRpcResponse {
  jsonrpc: "2.0";
  id: number | string | null;
  result?: unknown;
  error?: { code: number; message: string; data?: unknown };
}

function normalizeStore(store: FederatedMemoryStore | JsonFactStore | undefined): FederatedMemoryStore {
  if (!store) {
    return new JsonFederatedMemoryStore();
  }
  if (store instanceof JsonFactStore) {
    return new JsonFederatedMemoryStore(store.filePath);
  }
  return store;
}

function tokenizeQuery(text: string): string[] {
  const rawTokens = text
    .toLowerCase()
    .split(/[^a-z0-9_-]+/)
    .filter((t) => t.length >= 2);
  const filtered = rawTokens.filter((t) => !STOP_WORDS.has(t));
  const selected = filtered.length > 0 ? filtered : rawTokens;
  return [...new Set(selected)];
}

function scoreRecords(
  records: readonly FederatedMemoryRecord[],
  queryText: string | undefined,
): FederatedMemoryRecord[] {
  const trimmed = (queryText ?? "").trim();
  const byNewest = [...records].sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  if (!trimmed || trimmed === "*" || trimmed.toLowerCase() === "all") {
    return byNewest;
  }

  const tokens = tokenizeQuery(trimmed);
  if (tokens.length === 0) {
    return byNewest;
  }

  const lowerPhrase = trimmed.toLowerCase();
  const scored: Array<{ record: FederatedMemoryRecord; score: number }> = [];
  for (const record of byNewest) {
    const haystack = [
      record.topic ?? "",
      record.content,
      record.sourceId,
      record.sourceUrl ?? "",
      record.partition,
      record.ownerName ?? "",
    ]
      .join(" ")
      .toLowerCase();

    let score = 0;
    if (haystack.includes(lowerPhrase)) {
      score += 5;
    }
    for (const token of tokens) {
      if (haystack.includes(token)) {
        score += 1;
      }
    }
    if (score > 0) {
      scored.push({ record, score });
    }
  }

  scored.sort((a, b) => {
    if (b.score !== a.score) return b.score - a.score;
    return b.record.createdAt.localeCompare(a.record.createdAt);
  });
  return scored.map((entry) => entry.record);
}

function toPublicMemoryView(record: FederatedMemoryRecord): Record<string, unknown> {
  const isTeam = record.partition.startsWith("team:");
  return {
    id: record.id,
    partition: record.partition,
    scope: isTeam ? "team" : "private",
    ...(isTeam ? { teamId: record.partition.slice("team:".length) } : {}),
    ownerOid: record.ownerOid,
    ...(record.ownerName ? { ownerName: record.ownerName } : {}),
    ...(record.topic ? { topic: record.topic } : {}),
    content: record.content,
    sourceType: record.sourceType,
    sourceId: record.sourceId,
    ...(record.sourceUrl ? { sourceUrl: record.sourceUrl } : {}),
    retrievedAt: record.retrievedAt,
    createdAt: record.createdAt,
  };
}

function formatRecallMarkdown(records: readonly FederatedMemoryRecord[]): string {
  if (records.length === 0) {
    return "No matching memories found in your accessible private or team partitions.";
  }
  return records
    .map((rec) => {
      const scopeLabel = rec.partition.startsWith("team:")
        ? `team ${rec.partition.slice("team:".length)}`
        : "private";
      const topicPart = rec.topic ? ` — ${rec.topic}` : "";
      const authorPart = rec.ownerName ? ` by ${rec.ownerName}` : "";
      return `- **[${rec.id}] (${scopeLabel}${topicPart})**: ${rec.content} _(source: ${rec.sourceType}/${rec.sourceId}${authorPart}, recorded ${rec.retrievedAt})_`;
    })
    .join("\n");
}

function classifySignals(records: readonly FederatedMemoryRecord[]): {
  decisions: string[];
  timelines: string[];
  risks: string[];
} {
  const decisions: string[] = [];
  const timelines: string[] = [];
  const risks: string[] = [];

  for (const rec of records) {
    const label = `[${rec.id}${rec.topic ? ` ${rec.topic}` : ""}] ${rec.content}`;
    if (/\b(decid|approv|reject|select|chosen|adopt|deprecat|sunset|migrat)\w*/i.test(rec.content)) {
      decisions.push(label);
    }
    if (
      /\b(deadline|cutover|freeze|rollout|milestone|schedule|target|launch|q[1-4]|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|20\d{2})\b/i.test(
        rec.content,
      )
    ) {
      timelines.push(label);
    }
    if (
      /\b(risk|blocker|caveat|latency|threshold|cap|limit|fallback|security|audit|outage|incident|ceiling|warn)\w*/i.test(
        rec.content,
      )
    ) {
      risks.push(label);
    }
  }

  return { decisions, timelines, risks };
}

function extractBearerToken(authorizationHeader: string | undefined): string | null {
  if (!authorizationHeader) return null;
  const match = /^Bearer\s+(\S+)$/i.exec(authorizationHeader.trim());
  return match ? match[1] : null;
}

/**
 * Stateless Streamable HTTP MCP server for Direction B (Custom Federated Copilot Connector).
 * Implements Entra v2 RS256 JWKS verification, RFC 9728 discovery metadata, Microsoft 365
 * Copilot's per-turn MCP handshake, and `recall`, `reflect`, and `retain` scoped strictly
 * to the verified caller `oid` and authorized team partitions.
 */
export class FederatedMcpServer {
  private readonly tenantId: string;
  private readonly allowedAudiences: readonly string[];
  private readonly expectedAzp: string | readonly string[];
  private readonly requiredScope: string;
  private readonly teamMembership?: TeamMembershipSource;
  private readonly store: FederatedMemoryStore;
  private readonly publicBaseUrl?: string;
  private readonly requireAuthForDiscovery: boolean;
  private readonly jwksCache: JwksKeyCache;
  private readonly clockSkewMs: number;

  constructor(options: FederatedMcpServerOptions) {
    const tenantId = options.tenantId.trim();
    if (!tenantId) {
      throw new Error("FederatedMcpServer requires a non-empty tenantId");
    }
    const allowedAudiences = options.allowedAudiences
      .map((a) => a.trim())
      .filter((a) => a.length > 0);
    if (allowedAudiences.length === 0) {
      throw new Error("FederatedMcpServer requires at least one allowed audience");
    }

    this.tenantId = tenantId;
    this.allowedAudiences = allowedAudiences;
    this.expectedAzp = options.expectedAzp ?? MICROSOFT_ENTERPRISE_TOKEN_STORE_APP_ID;
    this.requiredScope = (options.requiredScope ?? DEFAULT_REQUIRED_SCOPE).trim();
    this.teamMembership = options.teamMembership;
    this.store = normalizeStore(options.store);
    this.publicBaseUrl = options.publicBaseUrl?.trim().replace(/\/+$/, "") || undefined;
    this.requireAuthForDiscovery = options.requireAuthForDiscovery ?? false;
    this.clockSkewMs = options.clockSkewMs ?? DEFAULT_CLOCK_SKEW_MS;
    this.jwksCache =
      options.jwksCache ??
      new JwksKeyCache({
        tenantId,
        jwksBaseUrl: options.jwksBaseUrl,
        ttlMs: options.jwksTtlMs,
        timeoutMs: options.jwksTimeoutMs,
        fetchImpl: options.fetchImpl,
      });
  }

  private resolvePublicBaseUrl(req: http.IncomingMessage): string {
    if (this.publicBaseUrl) {
      return this.publicBaseUrl;
    }
    const forwardedProto = req.headers["x-forwarded-proto"];
    const proto =
      typeof forwardedProto === "string" && forwardedProto.split(",")[0].trim() === "https"
        ? "https"
        : "http";
    const host = (req.headers["x-forwarded-host"] ?? req.headers.host ?? "127.0.0.1").toString().split(",")[0].trim();
    return `${proto}://${host}`;
  }

  private buildProtectedResourceMetadata(baseUrl: string): Record<string, unknown> {
    const scopesSupported = [
      ...new Set(
        this.allowedAudiences.map((aud) =>
          aud.includes("://")
            ? `${aud.replace(/\/+$/, "")}/${this.requiredScope}`
            : `api://${aud}/${this.requiredScope}`,
        ),
      ),
    ];
    return {
      resource: `${baseUrl}/mcp`,
      authorization_servers: [`${ENTRA_LOGIN_BASE}/${this.tenantId}/v2.0`],
      scopes_supported: scopesSupported,
      bearer_methods_supported: ["header"],
    };
  }

  private async resolveCallerTeams(caller: VerifiedEntraCaller): Promise<string[]> {
    if (!this.teamMembership) return [];
    let raw: readonly string[] | undefined;
    if (typeof this.teamMembership === "function") {
      raw = await this.teamMembership(caller);
    } else if (this.teamMembership instanceof Map) {
      raw = this.teamMembership.get(caller.oid);
    } else {
      raw = (this.teamMembership as Record<string, readonly string[] | undefined>)[caller.oid];
    }
    if (!Array.isArray(raw)) return [];
    return [...new Set(raw.map((t) => String(t).trim()).filter((t) => t.length > 0))];
  }

  private buildAllowedPartitions(params: {
    callerOid: string;
    callerTeams: readonly string[];
    scope: "all" | "private" | "team";
    teamId?: string;
  }): string[] {
    const privatePartition = `user:${params.callerOid}`;
    const teamSet = new Set(params.callerTeams);

    if (params.scope === "private") {
      return [privatePartition];
    }
    if (params.scope === "team") {
      if (params.teamId) {
        return teamSet.has(params.teamId) ? [`team:${params.teamId}`] : [];
      }
      return params.callerTeams.map((t) => `team:${t}`);
    }

    const partitions = [privatePartition];
    if (params.teamId) {
      if (teamSet.has(params.teamId)) {
        partitions.push(`team:${params.teamId}`);
      }
    } else {
      for (const t of params.callerTeams) {
        partitions.push(`team:${t}`);
      }
    }
    return partitions;
  }

  private async listScopedMemories(params: {
    callerOid: string;
    callerTeams: readonly string[];
    scope: "all" | "private" | "team";
    teamId?: string;
  }): Promise<FederatedMemoryRecord[]> {
    const allowedPartitions = this.buildAllowedPartitions(params);
    if (allowedPartitions.length === 0) return [];
    const allowedSet = new Set(allowedPartitions);
    const records = await this.store.listAccessible({
      callerOid: params.callerOid,
      allowedPartitions,
    });
    // Defense-in-depth enforcement even when backed by a custom store implementation.
    return records.filter((rec) => {
      if (typeof rec.partition === "string" && rec.partition.length > 0) {
        return allowedSet.has(rec.partition);
      }
      return rec.ownerOid === params.callerOid && allowedSet.has(`user:${params.callerOid}`);
    });
  }

  getToolDefinitions(): Array<Record<string, unknown>> {
    return [
      {
        name: "recall",
        description:
          "Search the signed-in caller's private notes and authorized team shared memories for prior engineering decisions, project timelines, architecture tradeoffs, vendor terms, rollout owners, and recorded team facts. Use whenever a question asks about internal project status, prior decisions, owners, thresholds, or recorded notes.",
        annotations: {
          readOnlyHint: true,
          idempotentHint: true,
          openWorldHint: false,
        },
        inputSchema: {
          type: "object",
          properties: {
            query: {
              type: "string",
              description:
                "Keywords, project name, topic, or question to search in accessible memories. Use 'all' or omit to list recent accessible memories.",
            },
            scope: {
              type: "string",
              enum: ["all", "private", "team"],
              description:
                "Visibility filter: 'all' (default, caller private + authorized teams), 'private', or 'team'.",
            },
            teamId: {
              type: "string",
              description: "Optional team identifier to filter team-shared memories.",
            },
            limit: {
              type: "integer",
              minimum: 1,
              maximum: 50,
              description: "Maximum number of matching memories to return (default: 10).",
            },
          },
        },
      },
      {
        name: "reflect",
        description:
          "Synthesize and summarize accessible private and team memories across a project, planning horizon, or theme — surfacing key decisions, open risks, deadlines, dependencies, and owners across multiple stored records. Use for broad planning, status rollups, or cross-cutting questions.",
        annotations: {
          readOnlyHint: true,
          idempotentHint: true,
          openWorldHint: false,
        },
        inputSchema: {
          type: "object",
          properties: {
            topic: {
              type: "string",
              description:
                "Project, planning period, theme, or broad question to synthesize across accessible memories.",
            },
            query: {
              type: "string",
              description: "Optional alias for topic.",
            },
            scope: {
              type: "string",
              enum: ["all", "private", "team"],
              description:
                "Visibility filter: 'all' (default, caller private + authorized teams), 'private', or 'team'.",
            },
            teamId: {
              type: "string",
              description: "Optional team identifier to focus synthesis.",
            },
            limit: {
              type: "integer",
              minimum: 1,
              maximum: 100,
              description: "Maximum number of memories to synthesize (default: 25).",
            },
          },
        },
      },
      {
        name: "retain",
        description:
          "Save a new decision, milestone, owner assignment, architectural note, or takeaway into shared team memory or the caller's private memory so it can be recalled in future conversations. Specify scope ('private' or 'team') and teamId when sharing with a team.",
        annotations: {
          readOnlyHint: false,
          destructiveHint: false,
          idempotentHint: false,
          openWorldHint: false,
        },
        inputSchema: {
          type: "object",
          required: ["content"],
          properties: {
            content: {
              type: "string",
              description: "The decision, fact, milestone, or note to record.",
            },
            topic: {
              type: "string",
              description: "Optional short project or topic label.",
            },
            scope: {
              type: "string",
              enum: ["private", "team"],
              description:
                "Target visibility: 'private' (default, caller-only) or 'team' (shared with authorized teamId).",
            },
            teamId: {
              type: "string",
              description: "Target team identifier when scope is 'team'. Caller must be a member.",
            },
            sourceId: {
              type: "string",
              description: "Optional external reference or ticket identifier.",
            },
          },
        },
      },
    ];
  }

  private async executeToolCall(
    reqId: number | string | null,
    toolName: string,
    rawArgs: Record<string, unknown>,
    caller: VerifiedEntraCaller,
  ): Promise<JsonRpcResponse> {
    const callerTeams = await this.resolveCallerTeams(caller);

    if (toolName === "recall") {
      const scopeRaw = rawArgs.scope ?? "all";
      if (scopeRaw !== "all" && scopeRaw !== "private" && scopeRaw !== "team") {
        return {
          jsonrpc: "2.0",
          id: reqId,
          error: { code: -32602, message: "Invalid params: scope must be 'all', 'private', or 'team'" },
        };
      }
      if (rawArgs.limit !== undefined && (typeof rawArgs.limit !== "number" || !Number.isInteger(rawArgs.limit) || rawArgs.limit < 1 || rawArgs.limit > 50)) {
        return {
          jsonrpc: "2.0",
          id: reqId,
          error: { code: -32602, message: "Invalid params: limit must be an integer between 1 and 50" },
        };
      }
      const query = typeof rawArgs.query === "string" ? rawArgs.query : undefined;
      const teamId =
        typeof rawArgs.teamId === "string" && rawArgs.teamId.trim()
          ? rawArgs.teamId.trim()
          : undefined;
      const limit = typeof rawArgs.limit === "number" ? rawArgs.limit : 10;

      const accessible = await this.listScopedMemories({
        callerOid: caller.oid,
        callerTeams,
        scope: scopeRaw,
        teamId,
      });
      const matches = scoreRecords(accessible, query).slice(0, limit);
      const memories = matches.map(toPublicMemoryView);

      return {
        jsonrpc: "2.0",
        id: reqId,
        result: {
          isError: false,
          content: [{ type: "text", text: formatRecallMarkdown(matches) }],
          structuredContent: {
            callerOid: caller.oid,
            accessibleTeams: callerTeams,
            count: memories.length,
            memories,
          },
        },
      };
    }

    if (toolName === "reflect") {
      const scopeRaw = rawArgs.scope ?? "all";
      if (scopeRaw !== "all" && scopeRaw !== "private" && scopeRaw !== "team") {
        return {
          jsonrpc: "2.0",
          id: reqId,
          error: { code: -32602, message: "Invalid params: scope must be 'all', 'private', or 'team'" },
        };
      }
      if (rawArgs.limit !== undefined && (typeof rawArgs.limit !== "number" || !Number.isInteger(rawArgs.limit) || rawArgs.limit < 1 || rawArgs.limit > 100)) {
        return {
          jsonrpc: "2.0",
          id: reqId,
          error: { code: -32602, message: "Invalid params: limit must be an integer between 1 and 100" },
        };
      }

      const topic =
        typeof rawArgs.topic === "string" && rawArgs.topic.trim()
          ? rawArgs.topic.trim()
          : typeof rawArgs.query === "string" && rawArgs.query.trim()
            ? rawArgs.query.trim()
            : undefined;
      const teamId =
        typeof rawArgs.teamId === "string" && rawArgs.teamId.trim()
          ? rawArgs.teamId.trim()
          : undefined;
      const limit = typeof rawArgs.limit === "number" ? rawArgs.limit : 25;

      const accessible = await this.listScopedMemories({
        callerOid: caller.oid,
        callerTeams,
        scope: scopeRaw,
        teamId,
      });
      const matched = scoreRecords(accessible, topic).slice(0, limit);
      const signals = classifySignals(matched);
      const partitionCounts: Record<string, number> = {};
      for (const rec of matched) {
        partitionCounts[rec.partition] = (partitionCounts[rec.partition] ?? 0) + 1;
      }

      const summary =
        matched.length === 0
          ? topic
            ? `No accessible memories matched '${topic}'.`
            : "No accessible memories recorded yet."
          : `Synthesized ${matched.length} accessible memor${matched.length === 1 ? "y" : "ies"}${topic ? ` for '${topic}'` : ""} across ${Object.keys(partitionCounts).length} partition(s).`;

      const lines = [summary];
      if (signals.decisions.length > 0) {
        lines.push("", "### Key decisions", ...signals.decisions.map((d) => `- ${d}`));
      }
      if (signals.timelines.length > 0) {
        lines.push("", "### Timelines & milestones", ...signals.timelines.map((t) => `- ${t}`));
      }
      if (signals.risks.length > 0) {
        lines.push("", "### Risks & constraints", ...signals.risks.map((r) => `- ${r}`));
      }
      if (matched.length > 0) {
        lines.push("", "### Grounding records", formatRecallMarkdown(matched));
      }

      return {
        jsonrpc: "2.0",
        id: reqId,
        result: {
          isError: false,
          content: [{ type: "text", text: lines.join("\n") }],
          structuredContent: {
            callerOid: caller.oid,
            accessibleTeams: callerTeams,
            topic: topic ?? "all",
            count: matched.length,
            summary,
            partitions: partitionCounts,
            signals,
            memories: matched.map(toPublicMemoryView),
          },
        },
      };
    }

    if (toolName === "retain") {
      const content = typeof rawArgs.content === "string" ? rawArgs.content.trim() : "";
      if (!content) {
        return {
          jsonrpc: "2.0",
          id: reqId,
          error: { code: -32602, message: "Invalid params: content must be a non-empty string" },
        };
      }

      const scopeRaw = rawArgs.scope ?? "private";
      if (scopeRaw !== "private" && scopeRaw !== "team") {
        return {
          jsonrpc: "2.0",
          id: reqId,
          error: { code: -32602, message: "Invalid params: scope must be 'private' or 'team'" },
        };
      }

      let resolvedTeamId: string | undefined;
      if (scopeRaw === "team") {
        const requestedTeamId =
          typeof rawArgs.teamId === "string" && rawArgs.teamId.trim()
            ? rawArgs.teamId.trim()
            : undefined;
        if (requestedTeamId) {
          if (!callerTeams.includes(requestedTeamId)) {
            return {
              jsonrpc: "2.0",
              id: reqId,
              result: {
                isError: true,
                content: [
                  {
                    type: "text",
                    text: `Access denied: caller is not an authorized member of team '${requestedTeamId}'.`,
                  },
                ],
                structuredContent: {
                  saved: false,
                  error: "forbidden_team",
                  teamId: requestedTeamId,
                },
              },
            };
          }
          resolvedTeamId = requestedTeamId;
        } else if (callerTeams.length === 1) {
          resolvedTeamId = callerTeams[0];
        } else {
          return {
            jsonrpc: "2.0",
            id: reqId,
            error: {
              code: -32602,
              message:
                callerTeams.length === 0
                  ? "Invalid params: caller belongs to no teams; cannot retain with scope 'team'"
                  : "Invalid params: teamId is required when caller belongs to multiple teams",
            },
          };
        }
      }

      const retrievedAt = new Date().toISOString();
      const partition =
        scopeRaw === "team" ? `team:${resolvedTeamId}` : `user:${caller.oid}`;
      const sourceId =
        typeof rawArgs.sourceId === "string" && rawArgs.sourceId.trim()
          ? rawArgs.sourceId.trim()
          : `mcp-retain-${crypto.randomUUID()}`;
      const topic =
        typeof rawArgs.topic === "string" && rawArgs.topic.trim()
          ? rawArgs.topic.trim()
          : undefined;

      // Authoritative identity comes exclusively from the verified RS256 Entra JWT `oid`.
      const saved = await this.store.add({
        ownerOid: caller.oid,
        ownerName: caller.name ?? caller.preferredUsername ?? caller.upn,
        partition,
        sourceType: "mcp-retain",
        sourceId,
        topic,
        content,
        retrievedAt,
      });

      return {
        jsonrpc: "2.0",
        id: reqId,
        result: {
          isError: false,
          content: [
            {
              type: "text",
              text: `Saved memory ${saved.id} to ${saved.partition} (ownerOid=${saved.ownerOid}, sourceId=${saved.sourceId}).`,
            },
          ],
          structuredContent: {
            saved: true,
            id: saved.id,
            ownerOid: saved.ownerOid,
            partition: saved.partition,
            scope: scopeRaw,
            ...(resolvedTeamId ? { teamId: resolvedTeamId } : {}),
            sourceType: saved.sourceType,
            sourceId: saved.sourceId,
            ...(saved.topic ? { topic: saved.topic } : {}),
            retrievedAt: saved.retrievedAt,
            createdAt: saved.createdAt,
          },
        },
      };
    }

    return {
      jsonrpc: "2.0",
      id: reqId,
      error: { code: -32601, message: `Unknown tool: ${toolName}` },
    };
  }

  private async authenticateRequest(req: http.IncomingMessage): Promise<VerifiedEntraCaller> {
    const bearer = extractBearerToken(req.headers.authorization);
    if (!bearer) {
      throw new BearerAuthError("missing_token", "Missing or malformed Authorization: Bearer header");
    }
    return verifyEntraBearerToken(bearer, {
      tenantId: this.tenantId,
      allowedAudiences: this.allowedAudiences,
      expectedAzp: this.expectedAzp,
      requiredScope: this.requiredScope,
      jwksCache: this.jwksCache,
      clockSkewMs: this.clockSkewMs,
    });
  }

  private writeUnauthorized(
    res: http.ServerResponse,
    baseUrl: string,
    err: BearerAuthError,
  ): void {
    const metadataUrl = `${baseUrl}/.well-known/oauth-protected-resource`;
    const wwwAuthenticate =
      err.code === "missing_token"
        ? `Bearer resource_metadata="${metadataUrl}"`
        : `Bearer resource_metadata="${metadataUrl}", error="invalid_token"`;
    res.writeHead(401, {
      "content-type": "application/json",
      "www-authenticate": wwwAuthenticate,
      "cache-control": "no-store",
    });
    res.end(
      JSON.stringify({
        error: "unauthorized",
        error_code: err.code,
        error_description: err.message,
      }),
    );
  }

  createHttpServer(): http.Server {
    return http.createServer(async (req, res) => {
      const baseUrl = this.resolvePublicBaseUrl(req);
      const pathname = new URL(req.url ?? "/", baseUrl).pathname;

      if (req.method === "GET" && pathname === "/healthz") {
        res.writeHead(200, { "content-type": "application/json" });
        res.end(JSON.stringify({ status: "ok", server: FEDERATED_SERVER_NAME }));
        return;
      }

      if (
        req.method === "GET" &&
        (pathname === "/.well-known/oauth-protected-resource" ||
          pathname === "/.well-known/oauth-protected-resource/mcp")
      ) {
        res.writeHead(200, { "content-type": "application/json" });
        res.end(JSON.stringify(this.buildProtectedResourceMetadata(baseUrl)));
        return;
      }

      if (pathname === "/mcp" && req.method !== "POST") {
        res.writeHead(405, { "content-type": "application/json", allow: "POST" });
        res.end(JSON.stringify({ error: "Method not allowed. Use POST /mcp." }));
        return;
      }

      if (pathname !== "/mcp") {
        res.writeHead(404, { "content-type": "application/json" });
        res.end(
          JSON.stringify({
            error: "Not found. Available endpoints: POST /mcp, GET /healthz, GET /.well-known/oauth-protected-resource",
          }),
        );
        return;
      }

      const chunks: Buffer[] = [];
      let totalBytes = 0;
      let tooLarge = false;
      for await (const chunk of req) {
        const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
        totalBytes += buf.length;
        if (totalBytes > MAX_REQUEST_BODY_BYTES) {
          tooLarge = true;
          break;
        }
        chunks.push(buf);
      }
      if (tooLarge) {
        res.writeHead(413, { "content-type": "application/json", connection: "close" });
        res.end(
          JSON.stringify({
            jsonrpc: "2.0",
            id: null,
            error: { code: -32600, message: "Request body exceeds 1 MiB limit" },
          }),
        );
        req.resume();
        return;
      }

      let body: Record<string, unknown>;
      try {
        const parsed: unknown = JSON.parse(Buffer.concat(chunks).toString("utf8"));
        if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
          throw new SyntaxError("JSON-RPC payload must be a JSON object");
        }
        body = parsed as Record<string, unknown>;
      } catch (err) {
        res.writeHead(400, { "content-type": "application/json" });
        res.end(
          JSON.stringify({
            jsonrpc: "2.0",
            id: null,
            error: {
              code: -32700,
              message: err instanceof Error ? err.message : "Parse error",
            },
          }),
        );
        return;
      }

      const reqId: number | string | null =
        typeof body.id === "string" || typeof body.id === "number" || body.id === null
          ? body.id
          : null;
      const method = typeof body.method === "string" ? body.method : "";
      const params =
        body.params && typeof body.params === "object" && !Array.isArray(body.params)
          ? (body.params as Record<string, unknown>)
          : {};

      if (method === "notifications/initialized") {
        if (this.requireAuthForDiscovery) {
          try {
            await this.authenticateRequest(req);
          } catch (err) {
            this.writeUnauthorized(
              res,
              baseUrl,
              err instanceof BearerAuthError
                ? err
                : new BearerAuthError("auth_error", "Authentication failed"),
            );
            return;
          }
        }
        res.writeHead(202);
        res.end();
        return;
      }

      if (method === "server/discover") {
        res.writeHead(200, { "content-type": "application/json" });
        res.end(
          JSON.stringify({
            jsonrpc: "2.0",
            id: reqId,
            error: { code: -32601, message: "Method not found: server/discover" },
          }),
        );
        return;
      }

      if (method === "initialize") {
        if (this.requireAuthForDiscovery) {
          try {
            await this.authenticateRequest(req);
          } catch (err) {
            this.writeUnauthorized(
              res,
              baseUrl,
              err instanceof BearerAuthError
                ? err
                : new BearerAuthError("auth_error", "Authentication failed"),
            );
            return;
          }
        }
        const requestedVersion =
          typeof params.protocolVersion === "string" ? params.protocolVersion.trim() : "";
        const negotiatedVersion = (SUPPORTED_MCP_PROTOCOL_VERSIONS as readonly string[]).includes(
          requestedVersion,
        )
          ? requestedVersion
          : SUPPORTED_MCP_PROTOCOL_VERSIONS[SUPPORTED_MCP_PROTOCOL_VERSIONS.length - 1];
        res.writeHead(200, {
          "content-type": "application/json",
          "mcp-protocol-version": negotiatedVersion,
        });
        res.end(
          JSON.stringify({
            jsonrpc: "2.0",
            id: reqId,
            result: {
              protocolVersion: negotiatedVersion,
              capabilities: { tools: {} },
              serverInfo: {
                name: FEDERATED_SERVER_NAME,
                version: FEDERATED_SERVER_VERSION,
              },
            },
          }),
        );
        return;
      }

      if (method === "tools/list") {
        if (this.requireAuthForDiscovery) {
          try {
            await this.authenticateRequest(req);
          } catch (err) {
            this.writeUnauthorized(
              res,
              baseUrl,
              err instanceof BearerAuthError
                ? err
                : new BearerAuthError("auth_error", "Authentication failed"),
            );
            return;
          }
        }
        res.writeHead(200, { "content-type": "application/json" });
        res.end(
          JSON.stringify({
            jsonrpc: "2.0",
            id: reqId,
            result: { tools: this.getToolDefinitions() },
          }),
        );
        return;
      }

      if (method === "ping") {
        res.writeHead(200, { "content-type": "application/json" });
        res.end(JSON.stringify({ jsonrpc: "2.0", id: reqId, result: {} }));
        return;
      }

      if (method === "tools/call") {
        let caller: VerifiedEntraCaller;
        try {
          caller = await this.authenticateRequest(req);
        } catch (err) {
          this.writeUnauthorized(
            res,
            baseUrl,
            err instanceof BearerAuthError
              ? err
              : new BearerAuthError("auth_error", "Authentication failed"),
          );
          return;
        }

        const toolName = typeof params.name === "string" ? params.name.trim() : "";
        if (!toolName) {
          res.writeHead(200, { "content-type": "application/json" });
          res.end(
            JSON.stringify({
              jsonrpc: "2.0",
              id: reqId,
              error: { code: -32602, message: "Invalid params: tool name is required" },
            }),
          );
          return;
        }
        if (
          params.arguments !== undefined &&
          (typeof params.arguments !== "object" ||
            params.arguments === null ||
            Array.isArray(params.arguments))
        ) {
          res.writeHead(200, { "content-type": "application/json" });
          res.end(
            JSON.stringify({
              jsonrpc: "2.0",
              id: reqId,
              error: { code: -32602, message: "Invalid params: arguments must be a JSON object" },
            }),
          );
          return;
        }
        const toolArgs = (params.arguments ?? {}) as Record<string, unknown>;

        try {
          const response = await this.executeToolCall(reqId, toolName, toolArgs, caller);
          res.writeHead(200, { "content-type": "application/json" });
          res.end(JSON.stringify(response));
        } catch (err) {
          res.writeHead(500, { "content-type": "application/json" });
          res.end(
            JSON.stringify({
              jsonrpc: "2.0",
              id: reqId,
              error: {
                code: -32603,
                message: err instanceof Error ? err.message : "Internal error",
              },
            }),
          );
        }
        return;
      }

      res.writeHead(200, { "content-type": "application/json" });
      res.end(
        JSON.stringify({
          jsonrpc: "2.0",
          id: reqId,
          error: { code: -32601, message: `Method not found: ${method}` },
        }),
      );
    });
  }
}

export interface FederatedServerEnvConfig {
  host: string;
  port: number;
  tenantId: string;
  allowedAudiences: string[];
  expectedAzp: string[];
  requiredScope: string;
  publicBaseUrl?: string;
  requireAuthForDiscovery: boolean;
  teamMembership: Record<string, string[]>;
  factStorePath: string;
  jwksBaseUrl: string;
}

function splitCsv(value: string | undefined): string[] {
  return (value ?? "")
    .split(",")
    .map((v) => v.trim())
    .filter((v) => v.length > 0);
}

/**
 * Loads Direction B federated MCP server settings from environment variables.
 */
export function loadFederatedServerConfig(
  env: NodeJS.ProcessEnv = process.env,
): FederatedServerEnvConfig {
  const host = (env.CONNECTOR_HOST ?? "127.0.0.1").trim() || "127.0.0.1";
  const parsedPort = Number(env.CONNECTOR_PORT ?? "8790");
  const port = Number.isFinite(parsedPort) ? parsedPort : 8790;
  const tenantId = (env.CONNECTOR_TENANT_ID ?? env.TENANT_ID ?? "").trim();

  const configuredAudiences = splitCsv(env.CONNECTOR_ALLOWED_AUDIENCES);
  const fallbackClientId = (env.CLIENT_ID ?? "").trim();
  const allowedAudiences =
    configuredAudiences.length > 0
      ? configuredAudiences
      : fallbackClientId
        ? [fallbackClientId]
        : [];

  const configuredAzp = splitCsv(env.CONNECTOR_EXPECTED_AZP);
  const expectedAzp =
    configuredAzp.length > 0 ? configuredAzp : [MICROSOFT_ENTERPRISE_TOKEN_STORE_APP_ID];

  const requiredScope =
    (env.CONNECTOR_REQUIRED_SCOPE ?? DEFAULT_REQUIRED_SCOPE).trim() || DEFAULT_REQUIRED_SCOPE;
  const publicBaseUrl = (env.CONNECTOR_PUBLIC_BASE_URL ?? "").trim() || undefined;
  const requireAuthForDiscovery =
    (env.CONNECTOR_REQUIRE_AUTH_FOR_DISCOVERY ?? "false").trim().toLowerCase() === "true";
  const factStorePath =
    (env.CONNECTOR_FACT_STORE_PATH ?? env.FACT_STORE_PATH ?? "data/facts.json").trim() ||
    "data/facts.json";
  const jwksBaseUrl =
    (env.CONNECTOR_JWKS_BASE_URL ?? ENTRA_LOGIN_BASE).trim() || ENTRA_LOGIN_BASE;

  let teamMembership: Record<string, string[]> = {};
  const rawTeams = (env.CONNECTOR_TEAM_MEMBERSHIPS_JSON ?? "").trim();
  if (rawTeams) {
    const parsed: unknown = JSON.parse(rawTeams);
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
      throw new Error("CONNECTOR_TEAM_MEMBERSHIPS_JSON must be a JSON object mapping OID to team ID arrays");
    }
    teamMembership = {};
    for (const [oid, teams] of Object.entries(parsed as Record<string, unknown>)) {
      if (!Array.isArray(teams)) {
        throw new Error(`CONNECTOR_TEAM_MEMBERSHIPS_JSON entry for '${oid}' must be an array of team IDs`);
      }
      teamMembership[oid.trim()] = teams
        .map((t) => String(t).trim())
        .filter((t) => t.length > 0);
    }
  }

  return {
    host,
    port,
    tenantId,
    allowedAudiences,
    expectedAzp,
    requiredScope,
    publicBaseUrl,
    requireAuthForDiscovery,
    teamMembership,
    factStorePath,
    jwksBaseUrl,
  };
}

async function main(): Promise<void> {
  loadDotEnv(resolveEnvFileArg());
  const cfg = loadFederatedServerConfig();
  if (!cfg.tenantId || cfg.allowedAudiences.length === 0) {
    console.error(
      "Missing required env vars for federated MCP server: set CONNECTOR_TENANT_ID (or TENANT_ID) and CONNECTOR_ALLOWED_AUDIENCES (or CLIENT_ID).",
    );
    process.exit(1);
  }

  const store = new JsonFederatedMemoryStore(cfg.factStorePath);
  const federatedServer = new FederatedMcpServer({
    tenantId: cfg.tenantId,
    allowedAudiences: cfg.allowedAudiences,
    expectedAzp: cfg.expectedAzp,
    requiredScope: cfg.requiredScope,
    teamMembership: cfg.teamMembership,
    store,
    publicBaseUrl: cfg.publicBaseUrl,
    requireAuthForDiscovery: cfg.requireAuthForDiscovery,
    jwksBaseUrl: cfg.jwksBaseUrl,
  });

  const server = federatedServer.createHttpServer();
  const shutdown = (): void => {
    server.close(() => process.exit(0));
  };
  process.on("SIGINT", shutdown);
  process.on("SIGTERM", shutdown);

  server.listen(cfg.port, cfg.host, () => {
    console.log(
      `${FEDERATED_SERVER_NAME} listening on http://${cfg.host}:${cfg.port}/mcp ` +
        `(tenant=${cfg.tenantId}, audiences=${cfg.allowedAudiences.length}, authForDiscovery=${cfg.requireAuthForDiscovery})`,
    );
  });
}

if (
  process.argv[1] &&
  path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))
) {
  main().catch((err) => {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
