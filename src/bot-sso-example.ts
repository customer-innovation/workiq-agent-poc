/**
 * Minimal Bot Framework Teams SSO -> shared-memory backend OBO bridge.
 *
 * Design boundary:
 * - Your Teams bot handles Teams SSO (signin/tokenExchange or OAuthPrompt)
 *   to obtain an inbound user token audienced to your shared-memory backend API.
 * - The bot forwards that single assertion to your backend's /api/auth/bot-sso-enroll
 *   endpoint. No Work IQ client, refresh token, or MCP logic lives inside the bot.
 * - The backend exchanges the assertion via OAuth 2.0 On-Behalf-Of (OBO) for
 *   WorkIQAgent.Ask + offline_access and stores the encrypted refresh token keyed
 *   by the user's Entra OID. Subsequent background enrichment runs directly
 *   from the backend with no bot in the loop.
 *
 * Teams scope note:
 * - Bot SSO works in 1:1 and group chats, not in Teams channels. For channel-only
 *   users, have the bot DM an enrollment link built by buildEnrollmentUrl().
 * - In a group chat, the SSO token belongs to the person who @mentioned the bot;
 *   the backend tags any fetched facts with that ownerOid so you control whether
 *   they stay private or are shared into the group chat.
 */

import http from "node:http";
import {
  EncryptedTokenVault,
  exchangeTokenOnBehalfOf,
  inspectTokenClaims,
  SafeTokenClaims,
  VaultEntryMetadata,
} from "./auth.js";
import { WORKIQ_SILENT_SCOPES } from "./config.js";

export interface BotSsoBridgeConfig {
  tenantId: string;
  backendClientId: string;
  backendClientSecret: string;
  /**
   * Expected "aud" claim on the inbound Teams SSO token (for example,
   * "api://<backend-client-id>" or the app ID GUID).
   */
  expectedAudience: string;
  vault: EncryptedTokenVault;
  scopes?: readonly string[];
  loginBaseUrl?: string;
  fetchImpl?: typeof fetch;
}

export interface BotSsoEnrollmentResult {
  enrolled: boolean;
  oid: string;
  hasRefreshToken: boolean;
  downstreamClaims: SafeTokenClaims;
  vaultEntry?: VaultEntryMetadata;
}

/**
 * Validates the inbound Teams SSO assertion's tenant and audience metadata,
 * runs the OBO exchange for Work IQ + offline_access, and persists the refresh token.
 *
 * Production hardening note: before calling OBO in production, verify the inbound
 * JWT's RS256 signature against Entra's JWKS keys at
 * https://login.microsoftonline.com/<tenantId>/discovery/v2.0/keys. Entra's OBO
 * endpoint also validates the assertion's signature and expiry server-side.
 */
export async function handleBotSsoTokenExchange(
  inboundUserAssertion: string,
  config: BotSsoBridgeConfig,
): Promise<BotSsoEnrollmentResult> {
  if (!inboundUserAssertion) {
    throw new Error("Missing inbound Teams SSO user assertion");
  }
  const inboundClaims = inspectTokenClaims(inboundUserAssertion);
  if (!inboundClaims.tid || inboundClaims.tid !== config.tenantId) {
    throw new Error(
      `Inbound token tenant mismatch: expected ${config.tenantId}, got ${inboundClaims.tid ?? "(missing)"}`,
    );
  }
  if (!inboundClaims.aud || inboundClaims.aud !== config.expectedAudience) {
    throw new Error(
      `Inbound token audience mismatch: expected ${config.expectedAudience}, got ${inboundClaims.aud ?? "(missing)"}`,
    );
  }
  if (typeof inboundClaims.exp !== "number" || inboundClaims.exp * 1000 <= Date.now()) {
    throw new Error(
      typeof inboundClaims.exp !== "number"
        ? "Inbound Teams SSO token is missing exp claim"
        : "Inbound Teams SSO token is expired",
    );
  }

  const scopes = config.scopes ?? WORKIQ_SILENT_SCOPES;
  const oboToken = await exchangeTokenOnBehalfOf({
    tenantId: config.tenantId,
    clientId: config.backendClientId,
    clientSecret: config.backendClientSecret,
    userAssertion: inboundUserAssertion,
    scopes,
    loginBaseUrl: config.loginBaseUrl,
    fetchImpl: config.fetchImpl,
  });

  const oid = oboToken.claims.oid ?? inboundClaims.oid ?? oboToken.claims.sub;
  if (!oid) {
    throw new Error("OBO response token missing oid/sub claim");
  }

  let vaultEntry: VaultEntryMetadata | undefined;
  if (oboToken.refreshToken) {
    vaultEntry = config.vault.put({
      oid,
      tenantId: oboToken.claims.tid ?? config.tenantId,
      refreshToken: oboToken.refreshToken,
      scopes: [...scopes],
    });
  }

  return {
    enrolled: Boolean(vaultEntry),
    oid,
    hasRefreshToken: Boolean(oboToken.refreshToken),
    downstreamClaims: oboToken.claims,
    vaultEntry,
  };
}

/**
 * Minimal HTTP route handler for the shared-memory backend:
 *   POST /api/auth/bot-sso-enroll
 *   Authorization: Bearer <teams-sso-user-token>
 */
export function createBotSsoEnrollHandler(config: BotSsoBridgeConfig): http.RequestListener {
  return async (req, res) => {
    if (req.method !== "POST" || req.url !== "/api/auth/bot-sso-enroll") {
      res.writeHead(404, { "content-type": "application/json" });
      res.end(JSON.stringify({ error: "POST /api/auth/bot-sso-enroll" }));
      return;
    }
    const authHeader = req.headers.authorization ?? "";
    const match = /^Bearer\s+(.+)$/i.exec(authHeader.trim());
    if (!match) {
      res.writeHead(401, { "content-type": "application/json" });
      res.end(JSON.stringify({ error: "Missing Bearer Teams SSO token" }));
      return;
    }
    try {
      const result = await handleBotSsoTokenExchange(match[1], config);
      res.writeHead(200, { "content-type": "application/json" });
      res.end(JSON.stringify(result));
    } catch (err) {
      res.writeHead(400, { "content-type": "application/json" });
      res.end(JSON.stringify({ error: err instanceof Error ? err.message : String(err) }));
    }
  };
}

/**
 * Reference Bot Framework handler snippet (pseudo-adapter, zero botbuilder dependency):
 * call this inside your TeamsActivityHandler after Teams returns an SSO token.
 */
export async function forwardTeamsSsoTokenToBackend(params: {
  backendEnrollUrl: string;
  teamsSsoToken: string;
  fetchImpl?: typeof fetch;
}): Promise<BotSsoEnrollmentResult> {
  const fetchFn = params.fetchImpl ?? fetch;
  const res = await fetchFn(params.backendEnrollUrl, {
    method: "POST",
    headers: {
      authorization: `Bearer ${params.teamsSsoToken}`,
      "content-type": "application/json",
    },
    body: "{}",
  });
  const json = (await res.json()) as BotSsoEnrollmentResult & { error?: string };
  if (!res.ok) {
    throw new Error(`Backend SSO enrollment failed (HTTP ${res.status}): ${json.error ?? "unknown"}`);
  }
  return json;
}
