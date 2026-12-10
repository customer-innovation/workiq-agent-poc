# Example: What Your Coding Agent Generates From `AGENTS.md`

When you point Claude Code, GitHub Copilot, or Codex at [`AGENTS.md`](../AGENTS.md) with the prompt below, your agent inspects your codebase and produces a repository-specific adoption plan, a SQL and file-by-file change list, a ready-to-send IT admin checklist, and verification criteria in under a minute.

```text
Read AGENTS.md in https://github.com/customer-innovation/workiq-agent-poc, inspect my codebase, and give me an adoption plan + IT admin checklist for integrating Work IQ and a Custom Federated Copilot Connector
```

The output below comes from running that exact prompt cold against a fictional **Acme Shared-Memory Service** (`@acme/shared-memory-service`): an Express TypeScript MCP server backed by Postgres, a Bot Framework Teams bot with Teams SSO in 1:1 and group chats, AWS Secrets Manager and KMS, and a nightly `node-cron` script calling Microsoft Graph with an app-only service account.

---

## 1. Host repository discovery (`@acme/shared-memory-service`)

| Area | What exists in the repository today | Gaps to close |
| --- | --- | --- |
| **MCP server (`server/mcp.ts`)** | Node 22+ TypeScript (`express`) exposing `POST /mcp` (JSON-RPC 2.0, `2025-03-26`) with `recall`, `reflect`, and `retain`, plus `GET /health`. | Missing `annotations.readOnlyHint` on all three tools; returns HTTP `400` on `server/discover` and `notifications/initialized` instead of JSON-RPC `-32601` and HTTP `202`; returns HTTP `404` on `GET /mcp` instead of HTTP `405` (`Allow: POST`); descriptions are generic and require caller-supplied `team_id`. |
| **Caller auth (`server/mcp.ts`)** | Static `x-api-key` header checked against `MCP_API_KEY`. | No Entra RS256 JWT signature verification against tenant JWKS, no `tid`/`aud`/`exp`/`azp`/`scp` checks, and no caller `oid` extraction. |
| **Data model (`db/schema.sql`, `db/pool.ts`)** | Single Postgres table `memories(id, content, team_id, created_at)` queried by caller-supplied `team_id`. | Missing `owner_oid`, `partition`, `source_type`, `source_id`, `source_url`, and `retrieved_at`; no separation between private (`user:<oid>`) and team-shared (`team:<agentOid>` / `team:<teamId>`) facts; no `team_memberships` lookup and no encrypted refresh-token table. |
| **Teams bot (`bot/teams-bot.ts`)** | `botbuilder` `TeamsActivityHandler` active in `personal` (1:1) and `groupChat` conversations with Teams SSO configured (`AcmeTeamsSSO` / `handleTeamsSigninTokenExchange`). | Discards the Teams SSO token after logging verification and calls `/mcp` with the shared `x-api-key`. Ready for the Bot SSO -> backend OBO bridge (note: Teams Bot SSO does not run in Teams channels). |
| **Secrets & jobs (`config/secrets.ts`, `jobs/nightly-sync.ts`)** | Runtime secrets load from AWS Secrets Manager (`ACME_SECRET_ID`) with `@aws-sdk/client-kms` (`ACME_KMS_KEY_ARN`) already in `package.json`. `jobs/nightly-sync.ts` runs `node-cron` (`0 2 * * *`) using a `client_credentials` app-only Graph token against one mailbox and one M365 group drive. | Work IQ rejects `client_credentials` app-only tokens with HTTP `401`. Raw Graph dumps also lack `{ ownerOid, partition, sourceId, retrievedAt }` provenance and per-user access scoping. |

### Open questions absent from source files

Before implementing, confirm four decisions with the Acme engineering team:

1. **Entra tenants:** Which tenant ID is your isolated dev/test tenant for bootstrap and verification, and which is production?
2. **Team membership source:** Should `server/mcp.ts` authorize `team_id` access from a Postgres `team_memberships(team_id, user_oid)` table or from Entra security group claims?
3. **Private scheduled sweeps:** Does `jobs/nightly-sync.ts` only need team-shared chats, channels, and folders (handled cleanly by an Entra Agent User with zero stored user refresh tokens), or must it also sweep individual users' private mail and OneDrive?
4. **Legacy API-key callers:** Should internal services keep calling an internal `/internal/mcp` route with `x-api-key`, or will all callers migrate to Entra bearer JWTs?

---

## 2. Recommended two-way architecture

Adopt both directions so Acme's shared memory pulls workplace context proactively and answers directly inside Microsoft 365 Copilot without indexing Acme's Postgres data into Microsoft 365.

### Direction A: Acme backend -> Microsoft Work IQ

Work IQ (`https://workiq.svc.cloud.microsoft/mcp`, protocol `2025-06-18`) enforces Microsoft 365 permissions per caller and rejects app-only tokens (`client_credentials` and autonomous Entra Agent Identities) with HTTP `401`. Both delegated user tokens and unlicensed Entra Agent Users run on pay-as-you-go Copilot Credits (`$0.01`/credit) with **zero Microsoft 365 Copilot seats required**.

- **Nightly team sweeps (`jobs/nightly-sync.ts`) -> Entra Agent User (recommended):** Replace the app-only Graph crawler with `acquireAgentUserToken` (3-hop `user_fic`: Blueprint -> Agent Identity -> Agent User, producing `idtyp=user`, `oid=<agentUserOid>`, `xms_sub_fct=[3, 13]`). Add the Agent User only to the Teams group chats, channels, shared folders, and shared mailboxes it should read, call Work IQ `retrieve` (`$0.01`) and `fetch` (`$0.001`) instead of `ask` (`$0.20`), and store results in `partition = 'team:<agentUserOid>'`. This eliminates broad Graph application permissions and avoids managing expiring human refresh tokens.
- **On-demand user enrichment (`bot/teams-bot.ts` + `server/mcp.ts`) -> Delegated user token via Teams Bot SSO -> OBO:** Keep all Work IQ and token logic off `bot/teams-bot.ts`. Inside `handleTeamsSigninTokenExchange`, forward the inbound Teams SSO assertion to a new backend route `POST /api/auth/bot-sso-enroll`, verify its RS256 signature against Entra JWKS, exchange it via OAuth 2.0 On-Behalf-Of (`exchangeTokenOnBehalfOf`) for `api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask` + `offline_access`, and store the KMS-encrypted refresh token keyed by caller `oid`. When `retain` detects missing Microsoft 365 context (`detectMissingM365Context`), run `BackgroundEnricher` asynchronously and write facts strictly to `partition = 'user:<oid>'`. Provide `buildEnrollmentUrl` as a DM fallback if the bot later expands into Teams channels where Bot SSO is unsupported.
- **Optional zero-credit baseline for Copilot-licensed users:** If pilot users hold Microsoft 365 Copilot seats, `GraphCopilotClient` (`/v1.0/copilot/retrieval` and `/beta/copilot/conversations`) can serve SharePoint and OneDrive retrieval at zero extra Copilot Credits (and returns HTTP `403` when no Copilot seat is assigned).

### Direction B: Microsoft 365 Copilot & Work IQ -> Acme MCP server (`server/mcp.ts`)

Register `https://<acme-api-host>/mcp` as an org-wide **Custom Federated Copilot Connector** with Entra SSO (`OAuthPluginVault`) so Copilot Chat, Cowork, and Office apps invoke `recall`, `reflect`, and `retain` live with zero data copied into Microsoft 365.

- **Stateless Streamable HTTP handshake:** Support `POST /mcp` (`2025-03-26` or `2025-06-18`) without sticky sessions; return JSON-RPC `-32601` for `server/discover`, HTTP `202` with an empty body for `notifications/initialized`, and HTTP `405` (`Allow: POST`) for `GET /mcp`.
- **RS256 Entra JWT verification and caller-bound scoping:** Verify every bearer token against `https://login.microsoftonline.com/<tenantId>/discovery/v2.0/keys` (RS256), enforcing `tid`, `aud` (both `<connector-app-id>` and the Teams Developer Portal URI `api://auth-<config-guid>/<connector-app-id>`), `exp`, `azp=ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b` (Microsoft Enterprise Token Store), and `scp` containing `access_as_user`. Derive caller `oid` solely from the verified JWT — never from tool arguments — and authorize every `recall`, `reflect`, and `retain` query against `owner_oid = callerOid` plus verified `team_memberships`.
- **Tool annotations and descriptions:** Mark `recall` and `reflect` with `annotations: { readOnlyHint: true }` and `retain` with `annotations: { readOnlyHint: false }`. Give each tool and the connector clear, domain-specific descriptions so Copilot triggers `recall` and `reflect` unprompted without hardcoding test keywords.

---

## 3. File-by-file change list

### Database migration (`db/migrations/002_workiq_and_acl_boundaries.sql`)

```sql
ALTER TABLE memories
  ADD COLUMN IF NOT EXISTS owner_oid TEXT,
  ADD COLUMN IF NOT EXISTS partition TEXT,
  ADD COLUMN IF NOT EXISTS source_type TEXT NOT NULL DEFAULT 'note',
  ADD COLUMN IF NOT EXISTS source_id TEXT,
  ADD COLUMN IF NOT EXISTS source_url TEXT,
  ADD COLUMN IF NOT EXISTS enriched_from UUID REFERENCES memories(id) ON DELETE SET NULL,
  ADD COLUMN IF NOT EXISTS retrieved_at TIMESTAMPTZ NOT NULL DEFAULT now();

UPDATE memories
   SET owner_oid = COALESCE(owner_oid, 'legacy-team-sync'),
       partition = COALESCE(partition, 'team:' || team_id),
       source_id = COALESCE(source_id, 'legacy-' || id::text)
 WHERE owner_oid IS NULL OR partition IS NULL OR source_id IS NULL;

ALTER TABLE memories
  ALTER COLUMN owner_oid SET NOT NULL,
  ALTER COLUMN partition SET NOT NULL,
  ALTER COLUMN source_id SET NOT NULL;

CREATE INDEX IF NOT EXISTS idx_memories_partition_created
  ON memories (partition, created_at DESC);

CREATE INDEX IF NOT EXISTS idx_memories_owner_oid
  ON memories (owner_oid, created_at DESC);

CREATE TABLE IF NOT EXISTS team_memberships (
  team_id TEXT NOT NULL,
  user_oid TEXT NOT NULL,
  role TEXT NOT NULL DEFAULT 'member',
  PRIMARY KEY (team_id, user_oid)
);

-- KMS envelope-encrypted delegated refresh tokens keyed by Entra OID (replaces file-based EncryptedTokenVault)
CREATE TABLE IF NOT EXISTS user_workiq_tokens (
  oid TEXT PRIMARY KEY,
  tenant_id TEXT NOT NULL,
  encrypted_data_key BYTEA NOT NULL,
  iv BYTEA NOT NULL,
  auth_tag BYTEA NOT NULL,
  ciphertext BYTEA NOT NULL,
  scopes TEXT[] NOT NULL,
  enrolled_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  last_refreshed_at TIMESTAMPTZ NOT NULL DEFAULT now(),
  refresh_count INTEGER NOT NULL DEFAULT 0
);
```

### Codebase mapping from `workiq-agent-poc` into `@acme/shared-memory-service`

| Target file in Acme repo | Reference source | Action & exact changes |
| --- | --- | --- |
| `config/workiq.ts` *(new)* | `src/config.ts` | Copy `WORKIQ_APP_ID`, `WORKIQ_RESOURCE`, `WORKIQ_DEFAULT_MCP_ENDPOINT`, `WORKIQ_DELEGATED_SCOPES`, and `WORKIQ_SILENT_SCOPES` verbatim. Extend `config/secrets.ts` (`AppSecrets`) with Work IQ backend client credentials, Entra Agent User IDs/blueprint credentials, and federated connector allowed audiences from AWS Secrets Manager. |
| `server/auth/entra-jwt.ts` *(new)* | `src/federated-mcp-server.ts` (`verifyEntraBearerToken`, `JwksKeyCache`) + `src/auth.ts` (`redactSecrets`) | Copy the zero-dependency RS256 JWKS verifier (`verifyEntraBearerToken`, `JwksKeyCache`) directly against `https://login.microsoftonline.com/<tenantId>/discovery/v2.0/keys`, validating `tid`, `aud`, `exp`, `nbf`, `azp`, and `scp` for Direction B `/mcp` and `POST /api/auth/bot-sso-enroll`. Do not use `inspectTokenClaims` alone for inbound authentication because it decodes payloads without checking signatures. |
| `server/auth/workiq-auth.ts` *(new)* | `src/auth.ts` (`buildEnrollmentUrl`, `exchangeAuthorizationCode`, `acquireTokenSilent`, `exchangeTokenOnBehalfOf`, `acquireAgentUserToken`, `ReenrollmentRequiredError`, `inspectTokenClaims`, `redactSecrets`) | Copy OAuth, 3-hop `user_fic`, `inspectTokenClaims` (handles Entra v2 space-separated `xms_sub_fct` strings), and `redactSecrets` directly. Replace file-based `EncryptedTokenVault` with a Postgres + AWS KMS (`GenerateDataKey` / `Decrypt`) vault backed by `user_workiq_tokens`, rotating tokens on every silent refresh. |
| `server/workiq/client.ts` *(new)* | `src/workiq-client.ts` | Copy `WorkIqMcpClient` (`parseMcpHttpBody`, `extractErrorCode`, `retrieve`, `fetch`, `ask`, `searchPaths`, `getSchema`, `listAgents`, `fetchBlob`) and optional `GraphCopilotClient` verbatim. |
| `server/workiq/telemetry.ts` *(new)* | `src/telemetry.ts`, `src/report.ts` | Copy `estimateCopilotCredits` and `TelemetryEntry` schema (`userOid`, `mode`, `tool`, `latencyMs`, `httpStatus`, `isError`, `errorCode`, `estimatedCopilotCredits`, `estimatedUsd`), emitting structured JSON logs to Acme's existing metrics/log sink instead of a local JSONL file. |
| `server/workiq/enricher.ts` *(new)* | `src/memory-worker.ts` (`BackgroundEnricher`, `detectMissingM365Context`, `extractItemsFromWorkIqResult`) | Reuse `detectMissingM365Context` and `extractItemsFromWorkIqResult` (including the MIME-keyed `structuredContent["application/vnd.ms-workiq.retrieval"].results` parser). Replace `JsonFactStore` with parameterized `pool.query` inserts into `memories` carrying `{ owner_oid, partition, source_type, source_id, source_url, enriched_from, retrieved_at }`. Handle `ReenrollmentRequiredError` by flagging the user for one-click re-enrollment. |
| `server/routes/bot-sso-enroll.ts` *(new)* | `src/bot-sso-example.ts` (`handleBotSsoTokenExchange`, `createBotSsoEnrollHandler`) | Mount `POST /api/auth/bot-sso-enroll` on Express. Verify the inbound Teams SSO bearer token via `server/auth/entra-jwt.ts` before invoking `exchangeTokenOnBehalfOf` and persisting the encrypted refresh token in `user_workiq_tokens`. |
| `server/mcp.ts` *(edit)* | `docs/federated-connector/README.md`, `src/memory-worker.ts` | Replace `requireApiKey` on `POST /mcp` with Entra RS256 JWKS middleware; add `GET /mcp` -> `405` (`Allow: POST`), `notifications/initialized` -> `202`, and unknown methods (including `server/discover`) -> JSON-RPC `-32601`; add `annotations: { readOnlyHint: true }` to `recall`/`reflect` and `annotations: { readOnlyHint: false }` to `retain`; scope reads/writes strictly by verified JWT `oid` + `team_memberships` (private writes to `user:<oid>`, authorized shared writes to `team:<teamId>`); trigger `enricher.enrichForUser` asynchronously after `retain` when M365 context is referenced. |
| `bot/teams-bot.ts` *(edit)* | `src/bot-sso-example.ts` (`forwardTeamsSsoTokenToBackend`) | In `handleTeamsSigninTokenExchange`, forward `ssoToken` to `${ACME_BACKEND_URL}/api/auth/bot-sso-enroll`. Stop calling `/mcp` with `x-api-key`; pass user context via authenticated backend routes. Keep zero Work IQ client code or refresh tokens in the bot process. |
| `jobs/nightly-sync.ts` *(edit)* | `src/memory-worker.ts` (`ScheduledSweepRunner`), `src/auth.ts` (`acquireAgentUserToken`) | Remove `getAppOnlyGraphToken()` and raw Graph `/users/.../messages` + `/groups/.../drive` calls. Acquire an Entra Agent User token via `acquireAgentUserToken` (`scope: "api://workiq.svc.cloud.microsoft/.default"`), run `WorkIqMcpClient.retrieve` + `fetch`, parse hits with `extractItemsFromWorkIqResult`, and upsert into `memories` under `owner_oid = <agentUserOid>` and `partition = 'team:<agentUserOid>'`. |

---

## 4. Copy-pasteable IT & Microsoft Entra admin request packet

Forward the checklist below directly to your Microsoft Entra, Microsoft 365, and FinOps administrators.

### Subject: Access, App Registrations, and Pilot Billing Request — Acme Shared-Memory Work IQ & Copilot Integration

We are integrating Acme Shared-Memory Service with Microsoft 365 in two directions: (A) our backend pulls shared team and user-authorized Microsoft 365 context via Microsoft Work IQ, and (B) Microsoft 365 Copilot Chat queries our MCP server live via a Custom Federated Copilot Connector without indexing Acme data into Microsoft 365.

#### A. Required administrator actions and roles

| Action | Required role | Notes |
| --- | --- | --- |
| 1. Activate a Copilot Credits pay-as-you-go spending policy covering **Work IQ API for custom apps and agents** with a hard monthly pilot cap (recommended: **$25/month = 2,500 credits**) scoped to pilot users and the Entra Agent User | Global Administrator or Billing Administrator (plus Contributor on the linked Azure subscription) | Configure in **Microsoft 365 admin center > Copilot > Cost management**. Zero Microsoft 365 Copilot seats are required for Direction A PAYG (`$0.01`/credit). |
| 2. Create the Microsoft Work IQ enterprise service principal once in the tenant (`az ad sp create --id fdcc1f02-fc51-4226-8753-f668596af7f7`) | Global Administrator | Required before app registrations can request Work IQ delegated scopes. |
| 3. Register the **Direction A Confidential Backend App** (`Acme Shared-Memory WorkIQ Backend`) and grant tenant-wide admin consent for delegated Work IQ and Graph scopes | Application Administrator + Global / Privileged Role / Cloud Application Administrator for consent | Used for Teams Bot SSO -> OBO exchange and Auth Code + PKCE enrollment. |
| 4. Provision the **Entra Agent User chain** (`Blueprint -> Blueprint Principal -> Agent Identity -> Agent User`, e.g., `acme-memory-agent@<tenant-domain>`) and assign its `Principal`-scoped Work IQ delegated grant | Agent ID Administrator (and Privileged Role Administrator if running the temporary least-privilege Graph Provisioner app) | Add the Agent User only to the Teams chats, channels, and shared folders it is approved to read. Zero Copilot or Office 365 license is required for Work IQ MCP access (assign an Exchange license only if it also needs its own mailbox). |
| 5. Configure **Teams Bot SSO -> OBO** trust on Acme's existing Bot SSO Entra app (`AcmeTeamsSSO`) | Application Administrator | Expose `access_as_user` on the Bot SSO API URI and pre-authorize Microsoft Teams desktop/mobile (`1fec8e78-05dc-4c23-a9d9-37c5ff54bdac`) and Teams web (`5e3ce6c0-2b1f-4285-8d4b-75ee78787346`). |
| 6. Register the **Direction B Custom Federated Connector Entra App** (`Acme Shared-Memory Copilot Connector`), configure Entra SSO in Teams Developer Portal, and publish the MCP connector in M365 Admin Center | Application Administrator + Global or Copilot/AI Administrator with Teams Developer Portal access | Requires `requestedAccessTokenVersion: 2`, delegated scope `access_as_user`, redirect URI `https://teams.microsoft.com/api/platform/v1.0/oAuthConsentRedirect`, and pre-authorized client `ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b` (Microsoft Enterprise Token Store). |
| 7. Review Conditional Access sign-in frequency and refresh-token lifetime rules for `Acme Shared-Memory WorkIQ Backend` | Conditional Access / Security Administrator | Ensures delegated OBO/refresh flows align with corporate token policy without weakening MFA. |

#### B. Exact Microsoft IDs, endpoints, and scopes

- **Work IQ Enterprise Application ID:** `fdcc1f02-fc51-4226-8753-f668596af7f7`
- **Work IQ Resource URI:** `api://workiq.svc.cloud.microsoft`
- **Work IQ MCP Endpoint:** `https://workiq.svc.cloud.microsoft/mcp`
- **Direction A Delegated Scopes (human OBO / Auth Code + PKCE):** `api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask`, `offline_access`, `User.Read`, `openid`, `profile` (optional: `WorkIQ.Read`, `WorkIQ.Act`; add `Files.Read.All`, `Sites.Read.All`, `Mail.Read`, `People.Read.All`, `OnlineMeetingTranscript.Read.All`, `Chat.Read`, `ChannelMessage.Read.All`, `ExternalItem.Read.All` only if enabling optional zero-credit Graph Copilot APIs for Copilot-licensed users)
- **Direction A Entra Agent User Token Scope:** `api://workiq.svc.cloud.microsoft/.default` (3-hop `user_fic` backed by a `Principal`-scoped `oauth2PermissionGrant` on the Agent Identity service principal)
- **Direction B Federated Connector Pre-Authorized Client:** `ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b` (Microsoft Enterprise Token Store); **Redirect URI:** `https://teams.microsoft.com/api/platform/v1.0/oAuthConsentRedirect`; **Scope:** `access_as_user` (`requestedAccessTokenVersion: 2`)
- **Billing Policy & Pilot Cost Visibility:** Enable **Work IQ API for custom apps and agents** in **Microsoft 365 admin center > Copilot > Cost management** (walkthrough: [`docs/billing/README.md`](billing/README.md)). Without an active policy, `initialize` and `tools/list` return HTTP `200`, while `retrieve`, `fetch`, and `ask` return `NoPolicy`. Expect a **1–24 hour** reporting lag in Cost Management; Acme's backend emits immediate per-OID and per-Agent-User cost estimates for daily monitoring.
- **Test-Tenant Automation:** For isolated dev/test tenants, see [`docs/agent-admin-automation.md`](agent-admin-automation.md) for dedicated test-admin setup with RFC 6238 software TOTP, Azure Key Vault secret storage, `scripts/bootstrap-tenant.mjs`, and synthetic ACL seeding (`scripts/seed-content.mjs`) without disabling Security Defaults or Conditional Access.

#### C. Six live-verified rollout gotchas (do not skip)

1. **Entra Agent ID Graph endpoints reject Azure CLI delegated tokens:** Do not provision the Blueprint/Agent Identity chain with an `az login` delegated token (`Directory.AccessAsUser.All`). Use a dedicated, short-lived Provisioner app granted the exact Agent ID Graph application roles (as automated in `scripts/bootstrap-tenant.mjs` and documented in [`docs/agent-admin-automation.md`](agent-admin-automation.md)) and delete it with `--cleanup-provisioner` after setup.
2. **Entra v2 tokens serialize `xms_sub_fct` and `xms_act_fct` as space-separated strings:** Values arrive like `"3 13"` rather than JSON arrays. Parse both arrays and whitespace-delimited integer strings (`inspectTokenClaims()` in `src/auth.ts`).
3. **Teams Developer Portal Scope requires the full minted Application ID URI:** Entering bare `access_as_user` causes **Authorize** in M365 Admin Center to fail with `AADSTS650053` against Microsoft Graph (`00000003-0000-0000-c000-000000000000`). Save the Entra SSO registration first to generate `api://auth-<config-guid>/<connector-app-id>`, add that URI to Entra `identifierUris` and Acme's allowed `aud` list, then update the Portal **Scope** field to `api://auth-<config-guid>/<connector-app-id>/access_as_user` (the UI displays only `access_as_user` after reload even though the full URI is persisted).
4. **Custom Federated Connector onboarding requires a one-time 6-click Connect per user:** Even with Entra SSO and pre-authorization, Copilot sends zero MCP requests until each pilot user opens **Settings > Sources**, searches the connector name, and clicks **Connect** once. Send a short 1-minute onboarding note to pilot users.
5. **Enable `Always allow` for `retain` inside Settings > Sources, not on the inline chat card:** Clicking **Always allow** on Copilot web's inline confirmation card errors without persisting `NeverAsk`; switch `Retain` to **Always allow** under **Settings > Sources > [Connector] > Write/Delete tools**. During write testing, avoid prompts starting with `"Remember this..."`, which trigger Copilot's built-in Personalization Memory and can hide whether `retain` reached Acme's server.
6. **Work IQ `retrieve` nests hits inside a MIME-keyed envelope:** Live billed `retrieve` responses place hits under `structuredContent["application/vnd.ms-workiq.retrieval"].results` (`markdown`, `resourceId`, `webUrl`, `entityUrl`). Parse this envelope before falling back to generic array keys (`extractItemsFromWorkIqResult()` in `src/memory-worker.ts`).

---

## 5. Verification commands and pass criteria

Run the reference verification loop against your isolated dev/test tenant before migrating Acme production traffic, then repeat the Direction A worker and Direction B Copilot checks against Acme's staging environment.

```bash
# 1. Offline unit tests (reference repo and Acme repo)
npm test

# 2. Dev/test tenant bootstrap, synthetic ACL canary seeding, and one-time user enrollment
npm run bootstrap -- --domain <test-tenant>.onmicrosoft.com --device-code --out-env .env.test --write-secrets --cleanup-provisioner
# Activate Work IQ API spending policy ($25/mo cap) in M365 Admin Center > Copilot > Cost management, then:
npm run seed -- --env-file .env.test --device-code
npm run enroll -- --env-file .env.test

# 3. Direction A live identity & ACL isolation matrix
npm run verify -- --env-file .env.test --seed-manifest data/seed-manifest.json --out data/verify-results.json

# 4. Direction A worker smoke test and local telemetry reconciliation
npm run demo -- --env-file .env.test
npm run report -- --env-file .env.test
```

### Pass criteria

1. **Unit tests pass (`exit 0`):** Both the reference suite and Acme's new tests (JWKS validation, KMS token encryption/rotation, `memories` partition isolation, and MIME-keyed Work IQ parsing) pass with zero skipped assertions.
2. **Direction A live identity matrix passes (`exit 0` in `data/verify-results.json`):**
   - `T2` (app-only `client_credentials`) and `T8` (autonomous Entra Agent Identity) return HTTP `401` (`verified_rejected`), confirming legacy app-only crawlers cannot call Work IQ.
   - `T3` (confidential client + encrypted refresh token) completes 2 unattended refresh cycles and reports `"verified_billed"` across `retrieve`, `fetch`, and `ask` (or `"auth_verified_no_policy"` before the spending policy is activated).
   - `T7` (Entra Agent User 3-hop `user_fic`) produces `idtyp=user` with `xms_sub_fct` containing `13`, returns `"verified_billed"` on shared Project Kestrel content with zero Copilot seats or Office 365 licenses, and blocks the private OneDrive canary (`Alice-Private-Draft-Budget.md` / `KESTREL-ALICE-PRIVATE-ONLY-7419`) with `HTTP 404` and `aclIsolation.leaked: false`.
   - `T9` (optional Graph Copilot APIs) returns HTTP `200` on Copilot-licensed users and HTTP `403` on 0-seat tenants.
3. **Worker smoke test and billing audit pass:** `npm run demo` stores live Work IQ facts into `user:<oid>` and `team:<agentUserOid>` with `otherUserPrivateVisibleCount: 0`; `npm run report` prints per-OID and per-Agent-User credit estimates; and totals reconcile against **Microsoft 365 admin center > Copilot > Cost management > Consumption** after Microsoft's 1–24 hour meter aggregation window.
4. **Direction B two-user Copilot Chat proof passes:** Across two licensed test users (User A and User B) who completed one-time Connect in **Settings > Sources** and set `Retain` to **Always allow**:
   - Unprompted project queries in fresh chats invoke `recall` and cite Acme's connector.
   - User B writes a shared team fact via `retain` with zero confirmation clicks, and User A recalls it unprompted in a brand-new chat.
   - Private facts stored under `user:<oidA>` never appear in User B's `recall` or `reflect` responses, and vice versa, with every request verified via Entra RS256 JWKS.
