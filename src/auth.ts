import crypto from "node:crypto";
import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import http from "node:http";
import path from "node:path";
import {
  AgentUserConfig,
  ENTRA_LOGIN_BASE,
  WORKIQ_DELEGATED_SCOPES,
  WORKIQ_RESOURCE,
  WORKIQ_SILENT_SCOPES,
} from "./config.js";

/**
 * Strict allowlist of non-secret JWT metadata claims. Never returns raw tokens,
 * signatures, or arbitrary uninspected fields.
 */
export interface SafeTokenClaims {
  idtyp?: string;
  scp?: string;
  roles?: string[];
  azp?: string;
  appid?: string;
  oid?: string;
  sub?: string;
  tid?: string;
  aud?: string;
  xms_sub_fct?: number[];
  xms_act_fct?: number[];
  xms_par_app_azp?: string;
  iat?: number;
  exp?: number;
  expiresAt?: string;
}

export interface TokenResponse {
  accessToken: string;
  refreshToken?: string;
  idToken?: string;
  tokenType: string;
  expiresIn: number;
  scope?: string;
  claims: SafeTokenClaims;
}

export interface VaultEntry {
  oid: string;
  tenantId: string;
  upn?: string;
  refreshToken: string;
  scopes: string[];
  enrolledAt: string;
  lastRefreshedAt: string;
  refreshCount: number;
}

export type VaultEntryMetadata = Omit<VaultEntry, "refreshToken">;

export class OAuthError extends Error {
  readonly oauthError: string;
  readonly description: string;
  readonly status: number;
  readonly errorCodes?: number[];

  constructor(params: {
    oauthError: string;
    description: string;
    status: number;
    errorCodes?: number[];
  }) {
    super(`OAuth error (${params.status}) ${params.oauthError}: ${params.description}`);
    this.name = "OAuthError";
    this.oauthError = params.oauthError;
    this.description = params.description;
    this.status = params.status;
    this.errorCodes = params.errorCodes;
  }
}

export class ReenrollmentRequiredError extends OAuthError {
  readonly oid: string;

  constructor(oid: string, cause: OAuthError) {
    super({
      oauthError: cause.oauthError,
      description: cause.description,
      status: cause.status,
      errorCodes: cause.errorCodes,
    });
    this.name = "ReenrollmentRequiredError";
    this.oid = oid;
  }
}

export class AgentTokenExchangeError extends OAuthError {
  readonly hop: "hop1:blueprint" | "hop2:agent_identity" | "hop3:agent_user";

  constructor(
    hop: "hop1:blueprint" | "hop2:agent_identity" | "hop3:agent_user",
    cause: OAuthError,
  ) {
    super({
      oauthError: cause.oauthError,
      description: `[${hop}] ${cause.description}`,
      status: cause.status,
      errorCodes: cause.errorCodes,
    });
    this.name = "AgentTokenExchangeError";
    this.hop = hop;
  }
}

const INTERACTION_ERRORS = new Set([
  "interaction_required",
  "invalid_grant",
  "consent_required",
  "login_required",
]);

/**
 * Decodes JWT payload claims and projects ONLY non-secret metadata.
 * Throws if the string is not a syntactically valid 3-part JWT.
 */
export function inspectTokenClaims(jwt: string): SafeTokenClaims {
  if (!jwt || typeof jwt !== "string") {
    throw new Error("Expected a non-empty JWT string");
  }
  const parts = jwt.split(".");
  if (parts.length !== 3 || !parts[1]) {
    throw new Error("Invalid JWT format: expected three dot-separated segments");
  }
  const payloadJson = Buffer.from(parts[1], "base64url").toString("utf8");
  const raw = JSON.parse(payloadJson) as Record<string, unknown>;

  const str = (k: string): string | undefined =>
    typeof raw[k] === "string" ? (raw[k] as string) : undefined;
  const num = (k: string): number | undefined =>
    typeof raw[k] === "number" ? (raw[k] as number) : undefined;
  const strArr = (k: string): string[] | undefined =>
    Array.isArray(raw[k]) && raw[k].every((x) => typeof x === "string")
      ? (raw[k] as string[])
      : undefined;
  const numArr = (k: string): number[] | undefined => {
    const v = raw[k];
    if (Array.isArray(v)) {
      const nums = v.map((x) => Number(x)).filter((x) => Number.isFinite(x));
      return nums.length > 0 ? nums : undefined;
    }
    if (typeof v === "string") {
      // Entra v2 tokens serialize xms_sub_fct / xms_act_fct as space-separated integers (e.g. "3 13").
      const nums = v
        .trim()
        .split(/\s+/)
        .filter(Boolean)
        .map((x) => Number(x))
        .filter((x) => Number.isFinite(x));
      return nums.length > 0 ? nums : undefined;
    }
    if (typeof v === "number" && Number.isFinite(v)) return [v];
    return undefined;
  };

  const exp = num("exp");
  const claims: SafeTokenClaims = {};
  if (str("idtyp")) claims.idtyp = str("idtyp");
  if (str("scp")) claims.scp = str("scp");
  if (strArr("roles")) claims.roles = strArr("roles");
  if (str("azp")) claims.azp = str("azp");
  if (str("appid")) claims.appid = str("appid");
  if (str("oid")) claims.oid = str("oid");
  if (str("sub")) claims.sub = str("sub");
  if (str("tid")) claims.tid = str("tid");
  if (str("aud")) claims.aud = str("aud");
  if (numArr("xms_sub_fct")) claims.xms_sub_fct = numArr("xms_sub_fct");
  if (numArr("xms_act_fct")) claims.xms_act_fct = numArr("xms_act_fct");
  if (str("xms_par_app_azp")) claims.xms_par_app_azp = str("xms_par_app_azp");
  if (num("iat") !== undefined) claims.iat = num("iat");
  if (exp !== undefined) {
    claims.exp = exp;
    claims.expiresAt = new Date(exp * 1000).toISOString();
  }
  return claims;
}

/**
 * Replaces any secret strings, JWTs, 5-part JWEs, and opaque Entra refresh tokens in log messages.
 */
export function redactSecrets(text: string, secrets: Iterable<string | undefined> = []): string {
  let out = text;
  for (const s of secrets) {
    if (s && s.length >= 6) {
      out = out.split(s).join("[REDACTED]");
    }
  }
  return out
    .replace(
      /eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]*\.[A-Za-z0-9_-]{6,}\.[A-Za-z0-9_-]{6,}\.[A-Za-z0-9_-]{6,}/g,
      "[REDACTED_JWE]",
    )
    .replace(
      /eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}/g,
      "[REDACTED_JWT]",
    )
    .replace(
      /(?<![A-Za-z0-9_.-])[01]\.A[A-Za-z0-9_.-]{19,}[A-Za-z0-9_-]/g,
      "[REDACTED_RT]",
    );
}

/**
 * Generates a PKCE verifier and S256 challenge per RFC 7636.
 */
export function generatePkce(): { verifier: string; challenge: string; method: "S256" } {
  const verifier = crypto.randomBytes(32).toString("base64url");
  const challenge = crypto.createHash("sha256").update(verifier).digest("base64url");
  return { verifier, challenge, method: "S256" };
}

export interface EnrollmentUrlOptions {
  tenantId: string;
  clientId: string;
  redirectUri: string;
  scopes?: readonly string[];
  state?: string;
  loginHint?: string;
  prompt?: "consent" | "login" | "select_account";
  loginBaseUrl?: string;
}

export interface EnrollmentRequest {
  url: string;
  state: string;
  verifier: string;
  challenge: string;
  scopes: string[];
}

/**
 * Builds the Entra OAuth 2.0 authorization code + PKCE enrollment URL.
 * Requests WorkIQAgent.Ask + offline_access + User.Read by default so the backend
 * receives a refresh token for unattended background calls.
 */
export function buildEnrollmentUrl(options: EnrollmentUrlOptions): EnrollmentRequest {
  if (!options.tenantId) throw new Error("tenantId is required");
  if (!options.clientId) throw new Error("clientId is required");
  if (!options.redirectUri) throw new Error("redirectUri is required");

  const pkce = generatePkce();
  const state = options.state ?? crypto.randomBytes(16).toString("base64url");
  const scopes = [...(options.scopes ?? WORKIQ_DELEGATED_SCOPES)];
  const base = (options.loginBaseUrl ?? ENTRA_LOGIN_BASE).replace(/\/$/, "");
  const url = new URL(`${base}/${encodeURIComponent(options.tenantId)}/oauth2/v2.0/authorize`);
  url.searchParams.set("client_id", options.clientId);
  url.searchParams.set("response_type", "code");
  url.searchParams.set("redirect_uri", options.redirectUri);
  url.searchParams.set("response_mode", "query");
  url.searchParams.set("scope", scopes.join(" "));
  url.searchParams.set("state", state);
  url.searchParams.set("code_challenge", pkce.challenge);
  url.searchParams.set("code_challenge_method", pkce.method);
  if (options.loginHint) url.searchParams.set("login_hint", options.loginHint);
  if (options.prompt) url.searchParams.set("prompt", options.prompt);

  return {
    url: url.toString(),
    state,
    verifier: pkce.verifier,
    challenge: pkce.challenge,
    scopes,
  };
}

/**
 * Parses a 32-byte AES-256 key supplied as 64 hex chars or 44 base64 chars.
 */
export function parseEncryptionKey(rawKey: string): Buffer {
  const trimmed = rawKey.trim();
  if (/^[0-9a-fA-F]{64}$/.test(trimmed)) {
    return Buffer.from(trimmed, "hex");
  }
  if (/^[A-Za-z0-9+/]{43}=?$/.test(trimmed)) {
    const b64 = Buffer.from(trimmed, "base64");
    if (b64.length === 32) {
      return b64;
    }
  }
  throw new Error(
    "VAULT_ENCRYPTION_KEY must be a 32-byte key encoded as 64 hex characters or 44 base64 characters",
  );
}

interface EncryptedVaultEnvelope {
  version: 1;
  alg: "aes-256-gcm";
  iv: string;
  authTag: string;
  ciphertext: string;
}

/**
 * AES-256-GCM encrypted on-disk refresh-token vault keyed by Entra object ID (oid).
 * Every write uses a fresh 96-bit IV, authenticated encryption, mode 0600, and atomic rename.
 */
export class EncryptedTokenVault {
  readonly filePath: string;
  private readonly key: Buffer;

  constructor(filePath: string, encryptionKey: string | Buffer) {
    this.filePath = filePath;
    this.key = Buffer.isBuffer(encryptionKey)
      ? encryptionKey
      : parseEncryptionKey(encryptionKey);
    if (this.key.length !== 32) {
      throw new Error("Vault encryption key must be exactly 32 bytes for AES-256-GCM");
    }
  }

  private readStore(): Record<string, VaultEntry> {
    if (!existsSync(this.filePath)) return {};
    const raw = readFileSync(this.filePath, "utf8");
    const env = JSON.parse(raw) as EncryptedVaultEnvelope;
    if (env.version !== 1 || env.alg !== "aes-256-gcm") {
      throw new Error(`Unsupported token vault format: version=${String(env.version)} alg=${String(env.alg)}`);
    }
    const decipher = crypto.createDecipheriv(
      "aes-256-gcm",
      this.key,
      Buffer.from(env.iv, "base64"),
    );
    decipher.setAuthTag(Buffer.from(env.authTag, "base64"));
    const plaintext = Buffer.concat([
      decipher.update(Buffer.from(env.ciphertext, "base64")),
      decipher.final(),
    ]).toString("utf8");
    const parsed = JSON.parse(plaintext) as Record<string, VaultEntry>;
    return parsed && typeof parsed === "object" ? parsed : {};
  }

  private writeStore(store: Record<string, VaultEntry>): void {
    const dir = path.dirname(this.filePath);
    if (dir && dir !== ".") mkdirSync(dir, { recursive: true });
    const iv = crypto.randomBytes(12);
    const cipher = crypto.createCipheriv("aes-256-gcm", this.key, iv);
    const plaintext = Buffer.from(JSON.stringify(store), "utf8");
    const ciphertext = Buffer.concat([cipher.update(plaintext), cipher.final()]);
    const authTag = cipher.getAuthTag();
    const envelope: EncryptedVaultEnvelope = {
      version: 1,
      alg: "aes-256-gcm",
      iv: iv.toString("base64"),
      authTag: authTag.toString("base64"),
      ciphertext: ciphertext.toString("base64"),
    };
    const tmpPath = `${this.filePath}.tmp.${process.pid}.${crypto.randomBytes(4).toString("hex")}`;
    writeFileSync(tmpPath, JSON.stringify(envelope, null, 2), { encoding: "utf8", mode: 0o600 });
    renameSync(tmpPath, this.filePath);
  }

  put(input: {
    oid: string;
    tenantId: string;
    upn?: string;
    refreshToken: string;
    scopes: string[];
  }): VaultEntryMetadata {
    if (!input.oid) throw new Error("oid is required");
    if (!input.refreshToken) throw new Error("refreshToken is required");
    const store = this.readStore();
    const now = new Date().toISOString();
    const existing = store[input.oid];
    const entry: VaultEntry = {
      oid: input.oid,
      tenantId: input.tenantId,
      ...(input.upn ? { upn: input.upn } : existing?.upn ? { upn: existing.upn } : {}),
      refreshToken: input.refreshToken,
      scopes: [...new Set(input.scopes)],
      enrolledAt: existing?.enrolledAt ?? now,
      lastRefreshedAt: now,
      refreshCount: existing?.refreshCount ?? 0,
    };
    store[input.oid] = entry;
    this.writeStore(store);
    const { refreshToken: _omit, ...meta } = entry;
    return meta;
  }

  get(oid: string): VaultEntry | undefined {
    const store = this.readStore();
    return store[oid];
  }

  recordRefresh(oid: string, rotatedRefreshToken?: string): VaultEntryMetadata | undefined {
    const store = this.readStore();
    const existing = store[oid];
    if (!existing) return undefined;
    existing.lastRefreshedAt = new Date().toISOString();
    existing.refreshCount += 1;
    if (rotatedRefreshToken) {
      existing.refreshToken = rotatedRefreshToken;
    }
    this.writeStore(store);
    const { refreshToken: _omit, ...meta } = existing;
    return meta;
  }

  delete(oid: string): boolean {
    const store = this.readStore();
    if (!(oid in store)) return false;
    delete store[oid];
    this.writeStore(store);
    return true;
  }

  listOids(): string[] {
    return Object.keys(this.readStore()).sort();
  }

  listMetadata(): VaultEntryMetadata[] {
    const store = this.readStore();
    return Object.values(store)
      .map(({ refreshToken: _omit, ...meta }) => meta)
      .sort((a, b) => a.oid.localeCompare(b.oid));
  }
}

export async function postTokenEndpoint(
  tenantId: string,
  form: Record<string, string>,
  options: { loginBaseUrl?: string; fetchImpl?: typeof fetch; timeoutMs?: number } = {},
): Promise<TokenResponse> {
  const base = (options.loginBaseUrl ?? ENTRA_LOGIN_BASE).replace(/\/$/, "");
  const url = `${base}/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
  const fetchFn = options.fetchImpl ?? fetch;
  const res = await fetchFn(url, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams(form),
    signal: AbortSignal.timeout(options.timeoutMs ?? 30_000),
  });

  const text = await res.text();
  let json: Record<string, unknown>;
  try {
    json = text ? (JSON.parse(text) as Record<string, unknown>) : {};
  } catch {
    throw new OAuthError({
      oauthError: "non_json_response",
      description: `Token endpoint returned HTTP ${res.status} with non-JSON body`,
      status: res.status,
    });
  }

  // Always check "error" before reading access_token.
  if (typeof json.error === "string" || !res.ok || typeof json.access_token !== "string") {
    const rawDesc = typeof json.error_description === "string" ? json.error_description : "";
    const firstLine = rawDesc.split(/\r?\n/)[0] || `HTTP ${res.status}`;
    const errorCodes = Array.isArray(json.error_codes)
      ? json.error_codes.map((x) => Number(x)).filter((x) => Number.isFinite(x))
      : undefined;
    throw new OAuthError({
      oauthError: typeof json.error === "string" ? json.error : `http_${res.status}`,
      description: firstLine,
      status: res.status,
      errorCodes,
    });
  }

  const accessToken = json.access_token;
  const claims = inspectTokenClaims(accessToken);
  return {
    accessToken,
    refreshToken: typeof json.refresh_token === "string" ? json.refresh_token : undefined,
    idToken: typeof json.id_token === "string" ? json.id_token : undefined,
    tokenType: typeof json.token_type === "string" ? json.token_type : "Bearer",
    expiresIn: typeof json.expires_in === "number" ? json.expires_in : 3600,
    scope: typeof json.scope === "string" ? json.scope : undefined,
    claims,
  };
}

export interface ExchangeCodeOptions {
  tenantId: string;
  clientId: string;
  clientSecret?: string;
  code: string;
  redirectUri: string;
  codeVerifier: string;
  scopes?: readonly string[];
  loginBaseUrl?: string;
  fetchImpl?: typeof fetch;
}

export async function exchangeAuthorizationCode(
  options: ExchangeCodeOptions,
): Promise<TokenResponse> {
  const form: Record<string, string> = {
    client_id: options.clientId,
    grant_type: "authorization_code",
    code: options.code,
    redirect_uri: options.redirectUri,
    code_verifier: options.codeVerifier,
    scope: (options.scopes ?? WORKIQ_DELEGATED_SCOPES).join(" "),
  };
  if (options.clientSecret) {
    form.client_secret = options.clientSecret;
  }
  return postTokenEndpoint(options.tenantId, form, {
    loginBaseUrl: options.loginBaseUrl,
    fetchImpl: options.fetchImpl,
  });
}

export interface SilentTokenOptions {
  tenantId: string;
  clientId: string;
  clientSecret?: string;
  vault: EncryptedTokenVault;
  oid: string;
  scopes?: readonly string[];
  loginBaseUrl?: string;
  fetchImpl?: typeof fetch;
}

/**
 * Unattended background token acquisition using a user's stored refresh token.
 * Rotates the stored refresh token whenever Entra returns a new one.
 */
export async function acquireTokenSilent(options: SilentTokenOptions): Promise<TokenResponse> {
  const entry = options.vault.get(options.oid);
  if (!entry) {
    throw new Error(`No enrolled refresh token in vault for oid=${options.oid}`);
  }
  const scopes = options.scopes ?? WORKIQ_SILENT_SCOPES;
  const form: Record<string, string> = {
    client_id: options.clientId,
    grant_type: "refresh_token",
    refresh_token: entry.refreshToken,
    scope: scopes.join(" "),
  };
  if (options.clientSecret) {
    form.client_secret = options.clientSecret;
  }
  try {
    const token = await postTokenEndpoint(options.tenantId, form, {
      loginBaseUrl: options.loginBaseUrl,
      fetchImpl: options.fetchImpl,
    });
    options.vault.recordRefresh(options.oid, token.refreshToken);
    return token;
  } catch (err) {
    if (err instanceof OAuthError && INTERACTION_ERRORS.has(err.oauthError)) {
      throw new ReenrollmentRequiredError(options.oid, err);
    }
    throw err;
  }
}

export interface AppOnlyTokenOptions {
  tenantId: string;
  clientId: string;
  clientSecret: string;
  scope?: string;
  loginBaseUrl?: string;
  fetchImpl?: typeof fetch;
}

/**
 * Client-credentials flow (app-only). Used in T2 to demonstrate that Work IQ
 * rejects app-only tokens (and for Graph admin/app calls where supported).
 */
export async function acquireAppOnlyToken(options: AppOnlyTokenOptions): Promise<TokenResponse> {
  return postTokenEndpoint(
    options.tenantId,
    {
      client_id: options.clientId,
      client_secret: options.clientSecret,
      grant_type: "client_credentials",
      scope: options.scope ?? `${WORKIQ_RESOURCE}/.default`,
    },
    { loginBaseUrl: options.loginBaseUrl, fetchImpl: options.fetchImpl },
  );
}

export interface OboTokenOptions {
  tenantId: string;
  clientId: string;
  clientSecret: string;
  userAssertion: string;
  scopes?: readonly string[];
  loginBaseUrl?: string;
  fetchImpl?: typeof fetch;
}

/**
 * OAuth 2.0 On-Behalf-Of (OBO) exchange. Used by the Bot SSO bridge to swap a
 * Teams SSO user token for a Work IQ delegated token + refresh token.
 */
export async function exchangeTokenOnBehalfOf(options: OboTokenOptions): Promise<TokenResponse> {
  return postTokenEndpoint(
    options.tenantId,
    {
      client_id: options.clientId,
      client_secret: options.clientSecret,
      grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
      assertion: options.userAssertion,
      requested_token_use: "on_behalf_of",
      scope: (options.scopes ?? WORKIQ_SILENT_SCOPES).join(" "),
    },
    { loginBaseUrl: options.loginBaseUrl, fetchImpl: options.fetchImpl },
  );
}

/**
 * Signs an RS256 client assertion JWT with x5t#S256 header for certificate-backed
 * Blueprint authentication (RFC 7523 / RFC 7515).
 */
export function buildCertificateClientAssertion(params: {
  tenantId: string;
  clientId: string;
  privateKeyPem: string;
  certThumbprintSha256Base64Url: string;
  loginBaseUrl?: string;
  lifetimeSeconds?: number;
}): string {
  const base = (params.loginBaseUrl ?? ENTRA_LOGIN_BASE).replace(/\/$/, "");
  const now = Math.floor(Date.now() / 1000);
  const header = {
    alg: "RS256",
    typ: "JWT",
    "x5t#S256": params.certThumbprintSha256Base64Url,
  };
  const payload = {
    aud: `${base}/${params.tenantId}/oauth2/v2.0/token`,
    iss: params.clientId,
    sub: params.clientId,
    jti: crypto.randomUUID(),
    nbf: now,
    iat: now,
    exp: now + (params.lifetimeSeconds ?? 600),
  };
  const encodedHeader = Buffer.from(JSON.stringify(header)).toString("base64url");
  const encodedPayload = Buffer.from(JSON.stringify(payload)).toString("base64url");
  const signingInput = `${encodedHeader}.${encodedPayload}`;
  const signature = crypto
    .sign("RSA-SHA256", Buffer.from(signingInput), params.privateKeyPem)
    .toString("base64url");
  return `${signingInput}.${signature}`;
}

function addBlueprintCredential(
  form: Record<string, string>,
  config: AgentUserConfig,
  loginBaseUrl?: string,
): void {
  if (config.blueprintPrivateKeyPem && config.blueprintCertThumbprintSha256) {
    form.client_assertion_type = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer";
    form.client_assertion = buildCertificateClientAssertion({
      tenantId: config.tenantId,
      clientId: config.blueprintAppId,
      privateKeyPem: config.blueprintPrivateKeyPem,
      certThumbprintSha256Base64Url: config.blueprintCertThumbprintSha256,
      loginBaseUrl,
    });
    return;
  }
  if (config.blueprintClientSecret) {
    form.client_secret = config.blueprintClientSecret;
    return;
  }
  throw new Error(
    "Agent blueprint requires either blueprintClientSecret or blueprintPrivateKeyPem + blueprintCertThumbprintSha256",
  );
}

/**
 * Two-hop Entra Agent Identity autonomous (app-only) token exchange.
 * Hop 1: Blueprint -> exchange token T1 scoped to agentIdentityAppId (fmi_path).
 * Hop 2: Agent Identity presents T1 -> app-only token for target scope.
 */
export async function acquireAgentIdentityAppToken(
  config: Omit<AgentUserConfig, "agentUserObjectId" | "agentUserUpn">,
  options: { scope?: string; loginBaseUrl?: string; fetchImpl?: typeof fetch } = {},
): Promise<TokenResponse> {
  const scope = options.scope ?? `${WORKIQ_RESOURCE}/.default`;
  const hop1Form: Record<string, string> = {
    client_id: config.blueprintAppId,
    scope: "api://AzureADTokenExchange/.default",
    fmi_path: config.agentIdentityAppId,
    grant_type: "client_credentials",
  };
  addBlueprintCredential(hop1Form, config, options.loginBaseUrl);

  let t1: TokenResponse;
  try {
    t1 = await postTokenEndpoint(config.tenantId, hop1Form, options);
  } catch (err) {
    throw err instanceof OAuthError
      ? new AgentTokenExchangeError("hop1:blueprint", err)
      : err;
  }

  try {
    return await postTokenEndpoint(
      config.tenantId,
      {
        client_id: config.agentIdentityAppId,
        scope,
        grant_type: "client_credentials",
        client_assertion_type: "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
        client_assertion: t1.accessToken,
      },
      options,
    );
  } catch (err) {
    throw err instanceof OAuthError
      ? new AgentTokenExchangeError("hop2:agent_identity", err)
      : err;
  }
}

/**
 * Three-hop Entra Agent User impersonation flow (user_fic).
 * Produces a token with idtyp=user, oid=<agentUserObjectId>, and xms_sub_fct=[13].
 *
 * Hop 1: Blueprint -> T1 (scope=api://AzureADTokenExchange/.default, fmi_path=agentIdentityAppId)
 * Hop 2: Agent Identity -> T2 (scope=api://AzureADTokenExchange/.default, client_assertion=T1)
 * Hop 3: Agent User -> resource token (grant_type=user_fic, user_federated_identity_credential=T2)
 */
export async function acquireAgentUserToken(
  config: AgentUserConfig,
  options: { scope?: string; loginBaseUrl?: string; fetchImpl?: typeof fetch } = {},
): Promise<TokenResponse> {
  if (!config.agentUserObjectId && !config.agentUserUpn) {
    throw new Error("AgentUserConfig requires agentUserObjectId or agentUserUpn");
  }
  const targetScope = options.scope ?? `${WORKIQ_RESOURCE}/.default`;

  const hop1Form: Record<string, string> = {
    client_id: config.blueprintAppId,
    scope: "api://AzureADTokenExchange/.default",
    fmi_path: config.agentIdentityAppId,
    grant_type: "client_credentials",
  };
  addBlueprintCredential(hop1Form, config, options.loginBaseUrl);

  let t1: TokenResponse;
  try {
    t1 = await postTokenEndpoint(config.tenantId, hop1Form, options);
  } catch (err) {
    throw err instanceof OAuthError
      ? new AgentTokenExchangeError("hop1:blueprint", err)
      : err;
  }

  let t2: TokenResponse;
  try {
    t2 = await postTokenEndpoint(
      config.tenantId,
      {
        client_id: config.agentIdentityAppId,
        scope: "api://AzureADTokenExchange/.default",
        grant_type: "client_credentials",
        client_assertion_type: "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
        client_assertion: t1.accessToken,
      },
      options,
    );
  } catch (err) {
    throw err instanceof OAuthError
      ? new AgentTokenExchangeError("hop2:agent_identity", err)
      : err;
  }

  const hop3Form: Record<string, string> = {
    client_id: config.agentIdentityAppId,
    scope: targetScope,
    grant_type: "user_fic",
    client_assertion_type: "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
    client_assertion: t1.accessToken,
    user_federated_identity_credential: t2.accessToken,
    requested_token_use: "on_behalf_of",
  };
  if (config.agentUserObjectId) {
    hop3Form.user_id = config.agentUserObjectId;
  } else if (config.agentUserUpn) {
    hop3Form.username = config.agentUserUpn;
  }

  try {
    return await postTokenEndpoint(config.tenantId, hop3Form, options);
  } catch (err) {
    throw err instanceof OAuthError
      ? new AgentTokenExchangeError("hop3:agent_user", err)
      : err;
  }
}

export interface CallbackServerOptions {
  tenantId: string;
  clientId: string;
  clientSecret?: string;
  redirectUri: string;
  expectedState: string;
  codeVerifier: string;
  scopes: readonly string[];
  vault: EncryptedTokenVault;
  timeoutMs?: number;
}

/**
 * Runs a one-shot local HTTP callback server matching redirectUri, exchanges the
 * authorization code for tokens, persists the refresh token in EncryptedTokenVault,
 * and returns safe metadata.
 */
export function startEnrollmentCallbackServer(
  options: CallbackServerOptions,
): Promise<{ claims: SafeTokenClaims; vaultEntry: VaultEntryMetadata }> {
  const parsed = new URL(options.redirectUri);
  const host = parsed.hostname === "localhost" ? "127.0.0.1" : parsed.hostname;
  const port = parsed.port ? Number(parsed.port) : 80;
  const expectedPath = parsed.pathname || "/";
  const timeoutMs = options.timeoutMs ?? 180_000;

  return new Promise((resolve, reject) => {
    let settled = false;
    const finish = (err: Error | null, result?: { claims: SafeTokenClaims; vaultEntry: VaultEntryMetadata }) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      server.close(() => {
        if (err) reject(err);
        else resolve(result!);
      });
    };

    const server = http.createServer(async (req, res) => {
      try {
        const reqUrl = new URL(req.url ?? "/", `http://${host}:${port}`);
        if (reqUrl.pathname !== expectedPath) {
          res.writeHead(404, { "content-type": "text/plain" });
          res.end("Not found");
          return;
        }
        const errCode = reqUrl.searchParams.get("error");
        if (errCode) {
          const desc = reqUrl.searchParams.get("error_description") ?? errCode;
          res.writeHead(400, { "content-type": "text/plain" });
          res.end(`Enrollment failed: ${errCode}`);
          finish(new Error(`Authorization error ${errCode}: ${desc}`));
          return;
        }
        const state = reqUrl.searchParams.get("state");
        const code = reqUrl.searchParams.get("code");
        if (state !== options.expectedState || !code) {
          res.writeHead(400, { "content-type": "text/plain" });
          res.end("Invalid state or missing authorization code");
          finish(new Error("Invalid OAuth state or missing authorization code"));
          return;
        }

        const token = await exchangeAuthorizationCode({
          tenantId: options.tenantId,
          clientId: options.clientId,
          clientSecret: options.clientSecret,
          code,
          redirectUri: options.redirectUri,
          codeVerifier: options.codeVerifier,
          scopes: options.scopes,
        });
        if (!token.refreshToken) {
          throw new Error("Token response omitted refresh_token; confirm offline_access scope is consented");
        }
        const oid = token.claims.oid ?? token.claims.sub;
        if (!oid) {
          throw new Error("Access token missing oid/sub claim");
        }
        const vaultEntry = options.vault.put({
          oid,
          tenantId: token.claims.tid ?? options.tenantId,
          refreshToken: token.refreshToken,
          scopes: [...options.scopes],
        });

        res.writeHead(200, { "content-type": "text/html; charset=utf-8" });
        res.end(
          `<!doctype html><html><body><h2>Enrollment complete</h2><p>User OID <code>${oid}</code> is enrolled for background Work IQ enrichment. You can close this window.</p></body></html>`,
        );
        finish(null, { claims: token.claims, vaultEntry });
      } catch (err) {
        res.writeHead(500, { "content-type": "text/plain" });
        res.end("Enrollment token exchange failed; see server console");
        finish(err instanceof Error ? err : new Error(String(err)));
      }
    });

    const timer = setTimeout(() => {
      finish(new Error(`Enrollment callback timed out after ${timeoutMs}ms`));
    }, timeoutMs);

    server.on("error", (err) => finish(err));
    server.listen(port, host);
  });
}
