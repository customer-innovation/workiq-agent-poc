# Agent Adoption Playbook: Microsoft Work IQ + Shared-Memory MCP

Use this playbook when a human points you at this repository to integrate Microsoft Work IQ and a Custom Federated Copilot Connector into their own codebase. Follow Steps 0 through 4 in order, inspect the target repository before proposing code changes, and deliver both an exact implementation plan and an IT admin request packet.

## Step 0: Discover the host repository

Before writing code or recommending changes, inspect the customer's codebase and answer every question below from source files (ask the engineer only for facts absent from the repo):

1. **Existing MCP server:** Where does the MCP server live, what language/runtime does it use, and what transport does it expose (Streamable HTTP JSON-RPC 2.0, SSE, or stdio)? What tool names exist today (for example `recall`, `reflect`, `retain`), and do write tools declare MCP `annotations.readOnlyHint`?
2. **Caller authentication:** How does the MCP server authenticate inbound requests today (Entra JWT, API key, session cookie, or local-only)? Does it already verify RS256 signatures against Entra JWKS (`https://login.microsoftonline.com/<tenantId>/discovery/v2.0/keys`) and extract the caller's Entra object ID (`oid`)?
3. **Data model and access boundaries:** Where are memories or facts stored (Postgres, DynamoDB, vector DB, JSON), and how are private user records separated from team-shared records? Confirm whether every record can carry `{ ownerOid, partition, sourceId, retrievedAt }`.
4. **Teams bot or user-facing front end:** Does the system already include a Teams bot or web app that authenticates users with Microsoft Entra ID? If a Teams bot exists, does it operate in 1:1 chats, group chats, or Teams channels? (Teams Bot SSO works in 1:1 and group chats, not in channels.)
5. **Secret storage and background jobs:** Where do production secrets and encrypted tokens live (Azure Key Vault, AWS KMS/Secrets Manager, Postgres with KMS envelope encryption), and how are scheduled jobs triggered (cron, worker queue, serverless timer)?

## Step 1: Architecture decision tree

Choose the exact integration tracks that match the host system. Most teams adopt both Direction A and Direction B.

### Direction A: Your backend calling Microsoft Work IQ

Work IQ (`https://workiq.svc.cloud.microsoft/mcp`, protocol `2025-06-18`) trims every result to the caller's Microsoft 365 permissions and **rejects app-only tokens (`client_credentials`), including autonomous Entra Agent Identities (`T2`/`T8`), with HTTP `401`**. Both delegated human refresh tokens (`T3`) and unlicensed Entra Agent Users (`T7`) are live-verified on a billed commercial tenant with **zero Microsoft 365 Copilot seats assigned**, returning HTTP `200` on `retrieve`, `fetch`, and `ask` while isolating private files (`HTTP 404 itemNotFound` and zero leakage on private canary `KESTREL-ALICE-PRIVATE-ONLY-7419`). Microsoft Cost Management reconciled the live bill ~4.5 hours post-run at **`268` billed Copilot Credits (`$2.68`, `101` sessions)**: **`148` (`$1.48`)** attributed natively to `Shared Memory Agent User` (`Copilot License: No`) and **`120` (`$1.20`)** to the delegated human (`Copilot License: No`) (full proof in [`docs/billing/README.md`](docs/billing/README.md)). Pick the token flow by trigger type:

- **User-triggered / on-demand enrichment -> Delegated user token (`src/auth.ts` + `src/workiq-client.ts`):** When a specific person triggers a workflow and your backend detects missing Microsoft 365 context, acquire that person's delegated token for `api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask`. Enroll users once via Auth Code + PKCE (`buildEnrollmentUrl`) or via the Teams Bot SSO-to-OBO bridge (`src/bot-sso-example.ts`), keeping all Work IQ logic on your backend rather than inside the bot. Store enriched facts strictly in `user:<oid>`.
- **Scheduled proactive team sweeps -> Entra Agent User (recommended):** Use an **Entra Agent User** via the three-hop `user_fic` flow (`Blueprint -> Agent Identity -> Agent User`, producing `idtyp=user`, `oid=<agentUserOid>`, `xms_sub_fct=[3, 13]` in `acquireAgentUserToken`). Add the Agent User only to the Teams channels, group chats, mailboxes, and shared folders it should read, and write results into `team:<agentOid>`. Prefer this over looping over human refresh tokens, which expire after 90 days of inactivity, trip Conditional Access sign-in frequency prompts, and create unnecessary user-token custody. Live verification confirmed the Entra Agent User executes Work IQ `retrieve`, `fetch`, and `ask` with HTTP `200` even with zero Copilot seats and zero Office 365 licenses assigned.
- **Scheduled private personal sweeps -> Per-user refresh-token fan-out (only if required):** Use `EncryptedTokenVault` + `acquireTokenSilent` (`offline_access`) only when scheduled jobs must sweep private personal mail, 1:1 chats, or personal OneDrive. Handle `ReenrollmentRequiredError` (`interaction_required` / `invalid_grant`) gracefully by prompting the user to re-enroll.
- **Optional zero-credit baseline for M365 Copilot-licensed users -> Microsoft Graph Copilot APIs (`GraphCopilotClient`):** For users who already hold Microsoft 365 Copilot licenses, `POST /v1.0/copilot/retrieval` and `POST /beta/copilot/conversations` + `/chat` return HTTP `200` at zero extra Copilot Credit cost for SharePoint, OneDrive, and Copilot connectors (returning HTTP `403` when no Copilot seat is assigned, confirming Work IQ PAYG removes the per-user seat requirement).

### Direction B: Microsoft 365 Copilot and Work IQ calling your MCP server

To make your shared-memory MCP server available natively across Microsoft 365 Copilot Chat, Cowork, Office apps, and Work IQ without users switching to a custom agent, register it as a **Custom Federated Copilot Connector** deployed org-wide (full benchmark and screenshots in `docs/federated-connector/README.md`).

Live-verified baseline results:

- **5/5 (100%)** unprompted `recall` routing on fresh-chat project prompts (plus **1/1** unprompted `reflect` on a broad planning prompt and **0/1** on an unrelated mail/calendar control).
- **28-second** live cross-user write-to-read roundtrip (`retain` by User B with zero confirmation clicks -> unprompted `recall` by User A in a fresh chat with `[TM] Sources`).
- **100%** per-user permission isolation via RS256-verified Entra JWT `oid`, with zero data indexed into Microsoft 365.

Wire-level contract your MCP server must satisfy for Microsoft 365 Copilot:

- Expose a stateless Streamable HTTP MCP endpoint (`POST /mcp`, supporting `2025-03-26` or `2025-06-18`) so requests succeed across Microsoft egress workers without sticky sessions.
- Handle Copilot's per-turn handshake cleanly: return JSON-RPC `-32601` for `server/discover` (Copilot falls back to `initialize`), respond `202` to `notifications/initialized`, and return HTTP `405` to `GET /mcp` with `Accept: text/event-stream` if server-initiated SSE is not offered.
- Verify every `tools/call` bearer token against `https://login.microsoftonline.com/<tenantId>/discovery/v2.0/keys` (RS256): enforce `tid`, `aud` (include both the app ID and the Teams Developer Portal-generated `api://auth-<config-guid>/<app-id>` URI), `exp`, `azp=ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b` (Microsoft Enterprise Token Store), and `scp` containing `access_as_user`. Scope every read and write strictly by verified `oid` and team membership.
- Set `annotations.readOnlyHint: true` on read tools (`recall`, `reflect`) and `annotations.readOnlyHint: false` on write tools (`retain`), and write specific tool and connector descriptions without hardcoding test prompts.

## Step 2: Exact drop-in files and how to adapt each one

This repository uses TypeScript (Node 22+) with zero runtime dependencies. Map each reference file to the host codebase as follows:

| Reference file | What it provides | Copy/reuse vs. replace in host repo |
| --- | --- | --- |
| `src/config.ts` | Work IQ constants (`WORKIQ_APP_ID`, `WORKIQ_RESOURCE`, scopes), `--env-file` loader, typed config | Copy constants verbatim; map env loading to host config/secret loader |
| `src/auth.ts` | `buildEnrollmentUrl`, `exchangeAuthorizationCode`, `acquireTokenSilent`, `exchangeTokenOnBehalfOf`, `acquireAgentUserToken` (3-hop `user_fic`), `acquireAgentIdentityAppToken`, `inspectTokenClaims`, `redactSecrets`, `EncryptedTokenVault` | Reuse OAuth, 3-hop `user_fic`, `inspectTokenClaims`, and `redactSecrets` directly; replace file-based `EncryptedTokenVault` with KMS/Key Vault + database table keyed by `oid` |
| `src/workiq-client.ts` | `WorkIqMcpClient` (Streamable HTTP JSON + SSE parsing, `retrieve`, `fetch`, `ask`, `searchPaths`, `getSchema`, `listAgents`, `fetchBlob`) and `GraphCopilotClient` | Copy directly (or port the exact JSON-RPC + SSE framing and `extractErrorCode` rules to host language) |
| `src/memory-worker.ts` | `SharedMemoryMcpFrontDoor` (`retain`, `recall`), `BackgroundEnricher`, `ScheduledSweepRunner`, `detectMissingM365Context`, `JsonFactStore` | Reuse enrichment and sweep orchestration patterns plus `{ ownerOid, partition, sourceId, retrievedAt }` contract; replace `JsonFactStore` with host database and wire into existing MCP server |
| `src/federated-mcp-server.ts` | Stateless Direction B Streamable HTTP MCP server (`FederatedMcpServer`), fail-closed Entra v2 RS256 JWKS verifier (`verifyEntraBearerToken`, `JwksKeyCache`), RFC 9728 metadata, and `recall`/`reflect`/`retain` with `oid` + team isolation | Copy `verifyEntraBearerToken`, `JwksKeyCache`, and the Copilot Streamable HTTP wire contract directly; pass a host `FederatedMemoryStore` (or reuse `JsonFactStore`) and map `teamMembership` to Entra groups or host ACLs |
| `src/bot-sso-example.ts` | `handleBotSsoTokenExchange`, `createBotSsoEnrollHandler`, `forwardTeamsSsoTokenToBackend` | Adapt if the customer runs a Teams bot; add RS256 JWKS verification on the inbound assertion before calling OBO |
| `src/telemetry.ts` & `src/report.ts` | `TelemetryLedger`, `estimateCopilotCredits`, `summarizeTelemetry`, `formatTelemetryReport` | Reuse credit estimation and per-OID/mode/tool schema; emit to host metrics/logging sink instead of local JSONL |
| `Dockerfile` | Multi-stage `node:22-slim` container with zero runtime dependencies that launches either `federated-server` (Direction B) or `worker` (Direction A) | Adapt base image, port bindings, and secret injection to the host container platform (Azure Container Apps, AKS, ECS, or Cloud Run) |
| `scripts/bootstrap-tenant.mjs` | Idempotent tenant bootstrap: Work IQ SP, confidential app + consent, full Entra Agent User chain | Run as-is in a dev/test tenant, or extract the Graph calls into Terraform/Bicep/IT runbooks |
| `scripts/seed-content.mjs` | Synthetic OneDrive (shared + private ACL canary), Exchange, and Teams content seeder | Run on blank test tenants to prove shared vs. private ACL isolation end to end |
| `scripts/verify-identities.mjs` | Live identity test suite (`T1`, `T2`, `T3`, `T7`, `T8`, `T9`) | Run as-is against pilot/test tenants before rollout to prove auth, billing, and isolation behavior |
| `scripts/demo.mjs` | End-to-end `retain` -> background enrich -> scheduled sweep -> isolation `recall` -> telemetry report | Use as a smoke-test reference after wiring into the host backend |
| `docs/billing/README.md` | Work IQ PAYG setup ($25 monthly cap), live 0-seat `T3`/`T7` & ACL canary proof, telemetry vs. Cost Management reconciliation | Reference for IT/FinOps billing approval and expected meter lag |
| `docs/agent-admin-automation.md` | Dedicated test admin + software TOTP + Azure Key Vault + Graph Provisioner + synthetic ACL seeding | Use to automate test-tenant provisioning and headless CI/coding-agent verification loops without weakening MFA |

## Step 3: IT and admin request packet to generate

Always generate a ready-to-send IT request checklist tailored to the customer's tenant, covering roles, IDs, billing, test-tenant automation (`docs/agent-admin-automation.md`), and the six live-verified gotchas below.

### Required admin roles and approvals

| Action | Required role |
| --- | --- |
| Activate Copilot Credits spending policy covering **Work IQ API** with a monthly PoC cap, scoped to pilot users and the Entra Agent User | Global Administrator or Billing Administrator (plus Contributor on the Azure subscription) |
| Create the Microsoft Work IQ enterprise service principal once per tenant (`az ad sp create --id fdcc1f02-fc51-4226-8753-f668596af7f7`) | Global Administrator |
| Register the confidential backend app (and federated connector Entra app if separate) | Application Administrator (or Developer if permitted) |
| Grant tenant-wide admin consent for Work IQ and Graph delegated scopes | Global Administrator, Privileged Role Administrator, Cloud Application Administrator, or Application Administrator |
| Review Conditional Access sign-in frequency and token lifetime policies for the backend app | Conditional Access / Security Administrator |
| Provision Entra Agent User chain (Blueprint, Blueprint Principal, Agent Identity, Agent User) | Agent ID Administrator (and Privileged Role Administrator for Graph app roles on the Provisioner app) |
| Register Entra SSO in Teams Developer Portal and create the Custom Federated Copilot Connector in M365 Admin Center | Global Administrator or Copilot/AI Administrator with Teams Developer Portal access |

### Exact IDs, scopes, and prerequisites

- **Work IQ Enterprise App ID:** `fdcc1f02-fc51-4226-8753-f668596af7f7`
- **Work IQ Resource URI:** `api://workiq.svc.cloud.microsoft`
- **Work IQ MCP Endpoint:** `https://workiq.svc.cloud.microsoft/mcp`
- **Required Delegated Scopes (Direction A — Human User):** `api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask`, `offline_access`, `User.Read`, `openid`, `profile` (optional: `WorkIQ.Read`, `WorkIQ.Act`, plus Graph Copilot read scopes `Files.Read.All`, `Sites.Read.All`, `Mail.Read`, `People.Read.All`, `OnlineMeetingTranscript.Read.All`, `Chat.Read`, `ChannelMessage.Read.All`, `ExternalItem.Read.All` for `T9`).
- **Required Delegated Grant (Direction A — Entra Agent User `user_fic`):** `acquireAgentUserToken()` requests `api://workiq.svc.cloud.microsoft/.default` (and `https://graph.microsoft.com/.default`), backed by a `Principal`-scoped `oauth2PermissionGrant` on the Agent Identity service principal (distinct from tenant-wide consent on the human confidential app; automated by `scripts/bootstrap-tenant.mjs`).
- **Teams Bot SSO Pre-Authorization (if using `src/bot-sso-example.ts`):** Expose `access_as_user` on the Bot SSO Entra app and pre-authorize Microsoft Teams desktop/mobile (`1fec8e78-05dc-4c23-a9d9-37c5ff54bdac`) and web (`5e3ce6c0-2b1f-4285-8d4b-75ee78787346`). Always verify inbound Bot SSO JWTs with `verifyEntraBearerToken` (from `src/federated-mcp-server.ts`) before calling OBO; `inspectTokenClaims()` in `src/auth.ts` decodes metadata without checking signatures.
- **Custom Federated Connector Entra App (Direction B):** `requestedAccessTokenVersion: 2`, delegated scope `access_as_user`, redirect URI `https://teams.microsoft.com/api/platform/v1.0/oAuthConsentRedirect`, pre-authorized client `ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b` (Microsoft Enterprise Token Store). On the MCP server (`src/federated-mcp-server.ts`), `tools/call` always requires an RS256-verified bearer token (`oid` taken strictly from the JWT, never from tool args), while `initialize`/`tools/list` allow unauthenticated discovery by default (`requireAuthForDiscovery: false`) so admin connector validation succeeds cleanly and `GET /healthz` stays open.
- **Billing Policy Prerequisite:** Enable a Copilot Credits spending policy covering **Work IQ API** in **Microsoft 365 admin center > Copilot > Cost management** (walkthrough and screenshots in [`docs/billing/README.md`](docs/billing/README.md)) and assign both pilot users and the Entra Agent User. Without an active policy, `initialize` and `tools/list` return HTTP `200`, while `retrieve`, `fetch`, and `ask` fail with `NoPolicy`. Once enabled, both delegated human tokens and unlicensed Entra Agent Users return HTTP `200` with zero Microsoft 365 Copilot seats assigned (pay-as-you-go bills at $0.01/credit).

### Six live-verified gotchas (include all six in your plan)

1. **Entra Agent ID Graph endpoints reject Azure CLI delegated tokens:** Calling Agent ID Blueprint/Identity endpoints with an Azure CLI delegated token carrying `Directory.AccessAsUser.All` fails. Use a dedicated Provisioner app registration granted explicit Agent ID Graph application roles, as implemented in `scripts/bootstrap-tenant.mjs` and detailed in [`docs/agent-admin-automation.md`](docs/agent-admin-automation.md).
2. **Entra v2 tokens serialize `xms_sub_fct` and `xms_act_fct` as space-separated strings:** Do not assume JSON arrays; Entra v2 access tokens return values like `"3 13"`. Parse both arrays and space-separated integer strings (see `inspectTokenClaims()` in `src/auth.ts`).
3. **Teams Developer Portal Scope field requires the full Application ID URI:** Entering bare `access_as_user` causes **Authorize** in M365 Admin Center to fail with `AADSTS650053` against Microsoft Graph (`00000003-0000-0000-c000-000000000000`). First save the SSO registration to generate its Application ID URI (`api://auth-<config-guid>/<app-id>`), add that URI to the Entra app's `identifierUris` and your server's allowed `aud` list, then update the Teams Developer Portal **Scope** field to `api://auth-<config-guid>/<app-id>/access_as_user`. Note that after page reload, the Portal UI displays only `access_as_user` even though the backend stores the full URI.
4. **Custom federated connector onboarding requires a one-time Connect:** Even with Entra SSO and pre-authorization, Copilot sends zero calls until each user connects the connector once in **Settings > Sources** (6 clicks + searching the connector name). Include a short rollout note for pilot users.
5. **Configure write tools (`retain`) to `Always allow` inside Settings > Sources, and avoid `"Remember this..."` test phrasing:** Clicking **Always allow** directly on the inline web confirmation card errors out without persisting `NeverAsk`; switch `Retain` to **Always allow** under **Settings > Sources > [Connector] > Write/Delete tools** instead. During write testing, avoid prompts starting with `"Remember this..."`, which trigger Copilot's built-in Personalization Memory and can mask whether your MCP server actually received `retain`.
6. **Work IQ `retrieve` nests hits inside a MIME-keyed envelope:** Live billed Work IQ `retrieve` responses return results under `structuredContent["application/vnd.ms-workiq.retrieval"].results` with `markdown`, `resourceId`, `webUrl`, and `entityUrl` fields rather than top-level `results`/`snippet` properties. Parse this envelope first before falling back to generic array keys (already handled in `extractItemsFromWorkIqResult()` in `src/memory-worker.ts`).

## Step 4: Verification checklist

Run these checks before declaring integration complete (for unattended test-tenant setup and headless runs, follow [`docs/agent-admin-automation.md`](docs/agent-admin-automation.md)):

1. **Offline unit tests:** Run `npm test` in this repo (or the equivalent unit tests in the host repo) and confirm all tests pass.
2. **Direction A live identity matrix:** First run `npm run seed -- --env-file <path> --device-code` (creates `data/seed-manifest.json` with shared + private canary items) and `npm run enroll -- --env-file <path>` (enrolls the test human in the encrypted vault). Then run `npm run verify -- --env-file <path> --out data/verify-results.json` (automatically loads `data/seed-manifest.json` when present, or pass `--seed-manifest <path>`; without a manifest, `ask` probes still run and `aclCanaryFetch` reports `"skipped_no_manifest"`) and confirm exit code `0`:
   - `T2` (app-only) and `T8` (autonomous Agent Identity) return HTTP `401` from Work IQ (`verified_rejected`).
   - `T3` (confidential client + stored refresh token) completes 2 unattended refresh cycles, probes `retrieve`, `fetch`, `ask`, and private-canary checks, and reports `"verified_billed"` once the PAYG spending policy is active (`"auth_verified_no_policy"` when `initialize` succeeds HTTP `200` but data tools hit `NoPolicy`).
   - `T7` (Entra Agent User 3-hop `user_fic`) produces `idtyp=user` with `xms_sub_fct` containing `13`, probes `retrieve`, `fetch`, `ask`, and private-canary ACL isolation on `Alice-Private-Draft-Budget.md` / `KESTREL-ALICE-PRIVATE-ONLY-7419` with zero leakage (`aclIsolation.leaked: false`), and reports `"verified_billed"` with zero Copilot seats or Office 365 licenses (`"failed"` and exit code `1` on unexpected errors or any private-canary leak).
   - `T9` (optional Graph Copilot APIs) returns HTTP `200` on Copilot-licensed tenants (and HTTP `403` when no Copilot seat is assigned).
3. **Direction A worker smoke test and cost report:** Run `npm run demo -- --env-file <path>` followed by `npm run report -- --env-file <path>`, verifying stored Work IQ facts in `user:<oid>`, `otherUserPrivateVisibleCount: 0` on `recall`, and reconciling local JSONL telemetry against **Microsoft 365 admin center > Copilot > Cost management** (observed ~4.5 hours post-run inside Microsoft's 1–24 hour meter aggregation window).
4. **Direction B live Copilot Chat proof (if implementing the Custom Federated Connector):** Confirm with two licensed users that (a) unprompted project prompts invoke `recall` in fresh chats and cite your connector, (b) `retain` writes cleanly with `Always allow` set in **Settings > Sources**, (c) User A recalls User B's shared write in a fresh chat, and (d) private memories stay symmetrically isolated across distinct RS256-verified Entra `oid` values.

## Expected output when asked to propose an adoption plan

When a user prompts you with this repo, respond with:

1. A concise summary of what you found in their repository (Step 0).
2. The exact Direction A and/or Direction B architecture recommended for their setup (Step 1).
3. A concrete file-by-file change list mapping reference code into their repo (Step 2).
4. A copy-pasteable IT/Admin permission and billing checklist including all applicable gotchas (Step 3).
5. The exact verification commands and pass criteria they will run after setup (Step 4).
