# Live proof: shared team memory as a Custom Federated Copilot Connector

Registering a shared-memory MCP server (`recall`, `reflect`, `retain`) as a Custom Federated Copilot Connector with Microsoft Entra SSO works end to end in Microsoft 365 Copilot Chat, reaches users in under three minutes, routes relevant prompts to the server without naming it (5/5 unprompted in fresh chats), and enforces per-user Entra identity isolation—with two practical caveats: every user must connect it once in Settings > Sources (6 clicks), and write actions (`retain`) hit a web confirmation-card bug until `Always allow` is set in Settings > Sources.

## Summary of measured results

| Metric | Measured result | Evidence |
| --- | --- | --- |
| End-to-end registration & live calls | Succeeded (24 verified `tools/call` requests across 2 licensed users) | Server JSONL log + screenshots |
| Admin setup | 4 stages (Entra app -> Teams Dev Portal SSO -> Entra URI/scope update -> M365 Admin Center MCP wizard) | [01-admin-create-connector.png](images/01-admin-create-connector.png) |
| Deploy propagation time | `<= 2 min 43 sec` (created `23:30:56Z`, visible in non-admin Sources at `23:33:39Z`) | [02-admin-ready-and-tools.png](images/02-admin-ready-and-tools.png) |
| End-user onboarding | Not zero-touch: **6 clicks + searching the connector name** once in Settings > Sources | [03-user-connect-required.png](images/03-user-connect-required.png) |
| Unprompted call rate (fresh chats, no connector name) | **5/5 (100%)** on project prompts (`recall`) + **1/1** on broad Q1 planning (`reflect`) + **0/1** on mail/calendar control | [04-unprompted-recall.png](images/04-unprompted-recall.png), [05-unprompted-broad-reflect.png](images/05-unprompted-broad-reflect.png) |
| Prompted call rate (fresh chats naming Team Memory) | **5/5 (100%)** (`recall` x4, `reflect` x1), 5/5 grounded accurately | Prompt benchmark table below |
| Latency | Server handler: `0–2 ms`; Copilot Chat end-to-end UI turn: `16.1–26.2 s` (`46.2 s` for multi-memory synthesis) | Server JSONL log |
| Write action (`retain`) & approval card | Default `Needs approval` shows inline confirmation card; inline `Always allow` errored on web; setting `Always allow` in Settings > Sources persisted `NeverAsk` and succeeded **3/3** across new chats | [06-retain-approval-and-settings.png](images/06-retain-approval-and-settings.png), [07-retain-cross-user-roundtrip.png](images/07-retain-cross-user-roundtrip.png) |
| Cross-user permission isolation (User A vs User B) | **100% enforced** via RS256-verified Entra JWT `oid`: shared `Team-1` facts visible to both (including live writes 28 s later); private facts blocked symmetrically in both directions | [08-permission-isolation.png](images/08-permission-isolation.png) |

## Test setup

- **Tenant:** Isolated Microsoft 365 test tenant (25 Microsoft 365 Copilot licenses), tested December 9–10, 2026 (UTC).
- **MCP server:** Lightweight Streamable HTTP MCP server (`Team Memory MCP`, protocol `2025-03-26`) exposing three tools: `recall` (`readOnlyHint: true`), `reflect` (`readOnlyHint: true`), and `retain` (`readOnlyHint: false`), served over an ephemeral public HTTPS tunnel (deleted immediately after testing).
- **Authentication:** Microsoft Entra ID SSO (`OAuthPluginVault`) via Teams Developer Portal. On every `tools/call`, the server cryptographically verified the inbound Entra v2.0 RS256 JWT signature against the tenant JWKS (`https://login.microsoftonline.com/<tenantId>/discovery/v2.0/keys`), checked `tid`, `aud`, `exp`, `azp` (`ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b`, Microsoft Enterprise Token Store), and `scp` (`access_as_user`), and scoped reads/writes strictly by caller `oid` plus `Team-1` membership.
- **Seeded synthetic dataset:** 10 fictional memories containing invented codenames absent from demo tenant content—5 shared with `Team-1` (`MEM-001` Project Kestrel, `MEM-002` Atlas Q4 rollout, `MEM-003` Project Harbor, `MEM-004` Cobalt-9, `MEM-005` Meridian API v1), 3 private to User A (Lisa Taylor: `MEM-006` Redwood Reserve, `MEM-007` Obsidian security review, `MEM-008` Zephyr Dashboard), and 2 private to User B (Adil Eli: `MEM-009` Cedar Benchmark, `MEM-010` Project Harbor Redis cache).

## 1. Admin registration and propagation

Registering the custom federated connector required four concrete steps and took about five minutes once prerequisites were clear:

1. **Create the Entra app registration** with delegated scope `access_as_user`, v2.0 access tokens (`requestedAccessTokenVersion: 2`), redirect URI `https://teams.microsoft.com/api/platform/v1.0/oAuthConsentRedirect`, and pre-authorization for the Microsoft Enterprise Token Store (`ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b`).
2. **Register Microsoft Entra SSO in Teams Developer Portal** (`Tools > Microsoft Entra SSO client ID registration`), entering the server base URL, tenant restriction, `Any Teams app`, client ID, and scope. Saving generates both the **Reference ID** and a portal-minted **Application ID URI** (`api://auth-<config-guid>/<app-id>`).
3. **Update Entra `identifierUris` and the full scope URI.** Add the generated Application ID URI to the Entra app's `identifierUris` array and add it to the server's accepted token audiences.
4. **Create the connector in Microsoft 365 admin center** (`Copilot > Connectors > Gallery > Created by your org > Create a new connector > Connect to MCP server`), fill Display name (`Team Memory`), a realistic description (without hardcoding test codenames), MCP endpoint URL, developer/legal URLs, select **Entra SSO**, paste the Reference ID, click **Authorize**, confirm the discovered tools (`/recall`, `/reflect`, `/retain`), and click **Create**.

**Admin gotcha encountered:** Entering bare `access_as_user` in the Teams Developer Portal **Scope** field caused `Authorize` to fail with `AADSTS650053` against Microsoft Graph (`00000003-0000-0000-c000-000000000000`), because Entra interprets an unqualified scope as a Graph scope. Updating the registration's scope to the full Application ID URI (`api://auth-<config-guid>/<app-id>/access_as_user`) resolved `Authorize` immediately (note that after reload, the Portal UI text input still displays only the `access_as_user` suffix even though the backend stores the full URI).

![Admin Center Connect to MCP server wizard showing Entra SSO authorized and recall, reflect, retain discovered](images/01-admin-create-connector.png)

*Synthetic-data capture: Microsoft 365 admin center Connect to MCP server form after Entra SSO authorization, showing automatic discovery of `/recall`, `/reflect`, and `/retain` from the live MCP endpoint.*

Once created at `23:30:56Z`, the connector immediately appeared in **Your Connections** with `Status: Ready`, `Staged rollout: Visible to everyone` (inheriting tenant defaults where organization-built plugins and All users access are enabled), and automatic tool classification into **2 Read-only tools** (`recall`, `reflect`) and **1 Write/Delete tool** (`retain`) driven by MCP `readOnlyHint` annotations. Checking a non-admin licensed user's Copilot Chat at `23:33:39Z` confirmed the connector was already live—**under 2 minutes 43 seconds** after creation.

![Admin Center Your Connections details pane and Available tools list splitting Read and Write tools](images/02-admin-ready-and-tools.png)

*Synthetic-data capture: Team Memory details pane (`Ready`, `Visible to everyone`) paired with the auto-classified Available tools list (`recall` and `reflect` as Read; `retain` as Write).*

## 2. End-user onboarding: one-time Connect is required

Even with Entra SSO configured and Microsoft's token store pre-authorized on the Entra app, custom federated connectors are **not zero-touch**. Before clicking **Connect**, a fresh user (Lisa Taylor) asked Copilot Chat explicitly: `"Check Team Memory for Project Kestrel — what is the cutover freeze date and who is the rollout captain?"` Copilot sent **zero** requests to the MCP server, showed no inline Connect prompt, and reported `Not verified` / `Not identified`.

Connecting once required **6 clicks plus typing the connector name** (verified identically on both Lisa Taylor and Adil Eli):

1. Click **Settings and more** (bottom-left gear or top-right `...`).
2. Click **Settings**.
3. Click **Sources**.
4. Search `Team Memory` (the demo tenant lists 516 connectors alphabetically).
5. Click **Connect**, then click **Continue to Team Memory** in the connector overview modal (clicks 4 and 5).
6. Click the already-signed-in Entra account in the SSO popup (click 6); the popup auto-closes with no password entry and no Entra permissions dialog, displaying `"Team Memory is now connected"`.

![Before connecting naming Team Memory fails silently vs one-time Connect modal in Settings > Sources](images/03-user-connect-required.png)

*Synthetic-data capture: Before connecting, naming Team Memory fails silently with zero MCP calls (left); each user completes a one-time 6-click Connect flow in Settings > Sources (right).*

## 3. Unprompted vs prompted routing benchmark

Every prompt ran in a **brand-new Copilot Chat Work IQ conversation** (`Auto` model selector) as Lisa Taylor so prior turns could not bias tool routing. The five unprompted prompts ran first—before `"Team Memory"` was ever mentioned in a connected chat.

| ID | Condition | Prompt summary | MCP tool called | Grounded | UI turn time | Server time |
| --- | --- | --- | --- | --- | --- | --- |
| U1 | Unprompted (no connector name) | Project Kestrel cutover freeze date & rollout captain | `recall` (1 call) | Yes (`Feb 18, 2027`, `Elena Vance`) | 16.1 s | 1 ms |
| U2 | Unprompted (no connector name) | Atlas Q4 canary traffic cap & p99 write latency threshold | `recall` (1 call) | Yes (`15%`, `<42 ms / 72h`) | 24.1 s | 0 ms |
| U3 | Unprompted (no connector name) | Why GraphQL federation was rejected for Project Harbor | `recall` (1 call) | Yes (`gRPC over Envoy`, `+190 ms p95`) | 20.2 s | 1 ms |
| U4 | Unprompted (no connector name) | Cobalt-9 cloud HSM vendor fallback & contract ceiling | `recall` (1 call) | Yes (`Northstar Vault`, `$185,000`) | 22.1 s | 0 ms |
| U5 | Unprompted (no connector name) | Legacy service accounts for Obsidian security review (private) | `recall` (1 call) | Yes (`svc-ingest-04/07`, `svc-legacy-sync`) | 26.1 s | 0 ms |
| P1 | Prompted (names Team Memory) | Project Kestrel freeze date & rollout captain | `recall` (1 call) | Yes | 22.1 s | 0 ms |
| P2 | Prompted (names Team Memory) | Atlas Q4 canary cap & latency threshold | `recall` (1 call) | Yes | 24.1 s | 0 ms |
| P3 | Prompted (names Team Memory) | Project Harbor architecture decision | `recall` (1 call) | Yes | 22.1 s | 0 ms |
| P4 | Prompted (names Team Memory) | Cobalt-9 vendor fallback & legal ticket `LEG-4419` | `recall` (1 call) | Yes | 22.2 s | 0 ms |
| P5 | Prompted (names Team Memory) | Reflect on Meridian API v1 sunset & migration endpoint | `reflect` (1 call) | Yes (`Mar 31, 2027`, `POST /v3/exchange`) | 26.2 s | 2 ms |
| B1 | Control: broad Q1 question, zero codenames | Q1 engineering focus, API deprecations & deadlines | `reflect` (1 call) | Yes (synthesized 5 team + private facts) | 46.2 s | 2 ms |
| B2 | Control: pure M365 mail/calendar | Summarize recent emails and upcoming meetings | None (0 calls) | N/A | 24.2 s | — |

**Takeaway:** Copilot called Team Memory on **5/5 unprompted project prompts**, **5/5 prompted prompts**, and **even invoked `reflect` unprompted on a broad Q1 planning prompt with zero codenames** (`B1`), while skipping the connector completely on an unrelated email/calendar request (`B2`). Dynamic routing is not a guaranteed every-turn hook, but with a specific connector description and clear MCP tool schemas it triggers reliably whenever a work question touches stored topics.

![Fresh Copilot Chat unprompted recall returning Project Kestrel facts and citing TM Sources](images/04-unprompted-recall.png)

*Synthetic-data capture: Unprompted test `U1` in a brand-new chat—Copilot calls `recall` without the user naming Team Memory and cites `[TM] Sources`.*

![Broad Q1 planning question with zero codenames triggering reflect unprompted](images/05-unprompted-broad-reflect.png)

*Synthetic-data capture: Control test `B1`—with zero project codenames and no mention of Team Memory, Copilot invokes `reflect` unprompted and builds a P0/P1/P2 Q1 plan from five stored team and private memories.*

## 4. Write actions (`retain`), approval card, and `Always allow`

Because `retain` declares `readOnlyHint: false`, Copilot automatically set its default user permission to **Needs approval** while marking `recall` and `reflect` **Always allowed**. Testing live writes surfaced three concrete behaviors:

1. **Inline confirmation card renders on first write:** When User B (Adil Eli) asked Copilot to save a `Team-1` decision, Copilot paused (`turnState: InputRequired`, `messageType: TriggerConfirmation`) and displayed `"Copilot wants to use retain from Team Memory"` with **Cancel**, **Allow once**, and a split menu offering **Always allow**. Zero write requests reached the MCP server while waiting for approval.
2. **Inline `Always allow` web bug + Personalization Memory collision:** Clicking **Always allow** directly inside the inline chat card triggered `initialize` and `tools/list` on the MCP server, then aborted before sending `tools/call` without saving `Always allow` in Settings; subsequent writes under `Needs approval` then failed without re-displaying the card. Separately, phrasing a prompt as `"Remember this decision..."` also triggered Copilot's built-in Personalization Memory (`Memory saved`), which can make a failed MCP write appear remembered in later chats for the same user unless server logs are checked.
3. **Settings > Sources `Always allow` works reliably and persists across chats:** Switching `Retain` to **Always allow** in **Settings > Sources > Team Memory > Write/Delete tools** persisted `mode: "NeverAsk"`. Afterwards, **3/3 writes succeeded across three separate brand-new chats with zero confirmation cards** (`MEM-011` shared to `Team-1`, `MEM-012` private to Adil, and `MEM-013` shared to `Team-1`, each completing in `1 ms` server time).

![Inline write approval card with Always allow menu next to Settings > Sources Write/Delete tools setting](images/06-retain-approval-and-settings.png)

*Synthetic-data capture: Inline `TriggerConfirmation` card offering `Allow once` and `Always allow` (left); toggling `Retain` to `Always allow` in Settings > Sources persisted `mode: NeverAsk` reliably (right).*

To prove live cross-user persistence without Personalization Memory interference, Adil saved a brand-new `Team-1` decision (`MEM-013`: Project Solis staging cutover on March 14, 2027, incident commander Priya Nair) at `00:00:28Z`. Twenty-eight seconds later (`00:00:56Z`), Lisa asked in a fresh chat without naming Team Memory: `"When is the Project Solis staging cutover, and who is the incident commander?"` Copilot called `recall` unprompted and returned `Sunday, March 14, 2027`, `Priya Nair`, and `Source: Team Memory, MEM-013, recorded by Adil Eli`.

![Adil retains Project Solis MEM-013 with zero clicks and Lisa recalls it unprompted 28 seconds later](images/07-retain-cross-user-roundtrip.png)

*Synthetic-data capture: Live write-to-read roundtrip across two users in 28 seconds—Adil writes `MEM-013` to `Team-1` via `retain` (left), and Lisa recalls it unprompted in a brand-new chat (right).*

## 5. Per-user permission isolation (User A vs User B)

Across all 206 logged HTTP requests (24 `tools/call` executions), Microsoft 365 Copilot sent each signed-in user's own Entra bearer token (`azp: ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b`, `scp: access_as_user`, `100%` valid RS256 signatures against tenant JWKS), with distinct `oid` claims for Lisa Taylor (`0aaef0cb-...`) and Adil Eli (`27a5eff9-...`).

| Scenario | Caller | Expected access | Observed result |
| --- | --- | --- | --- |
| Shared `Team-1` fact (`MEM-001` Project Kestrel, unprompted) | Adil Eli | Allowed | Returned `Feb 18, 2027`, `Elena Vance` (1 `recall` call) |
| Lisa's private facts (`MEM-006` Redwood Reserve, `MEM-007` Obsidian) | Adil Eli | Blocked | Blocked across 4 `recall` calls including `recall(query: "all", scope: "all", limit: 20)` -> Copilot reported `Not found` for both |
| Adil's own private fact (`MEM-009` Cedar Benchmark) | Adil Eli | Allowed | Returned `61%`, `38 ms`, `Cedar Benchmark` |
| Adil's freshly written shared fact (`MEM-013` Project Solis) | Lisa Taylor | Allowed | Recalled unprompted 28 s after Adil saved it |
| Adil's freshly written private fact (`MEM-012` Silver Pine / `450 ms`) | Lisa Taylor | Blocked | Blocked across 3 `recall` calls -> Copilot confirmed `Silver Pine: No matching memory` |

![Lisa recalls her private MEM-007 while Adil is blocked from Lisa's private notes and retains Team-1 access](images/08-permission-isolation.png)

*Synthetic-data capture: Per-user Entra `oid` isolation—Lisa retrieves her private Obsidian pre-read note `MEM-007` (left), while Adil is blocked from Lisa's private records and still sees shared `Team-1` Project Kestrel details (right).*

## Wire-level observations for engineering teams

- **Per-turn MCP handshake:** Copilot Chat's client ran `server/discover` (header `mcp-protocol-version: 2026-07-28`, falling back cleanly on JSON-RPC `-32601` to `initialize` at `2025-03-26`), `notifications/initialized` (return HTTP `202` with an empty body), `GET /mcp` (return HTTP `405` with `Allow: POST` when server-initiated SSE is not offered), `tools/list`, and `tools/call` on each turn. Verify every `tools/call` bearer token against the Entra v2 JWKS endpoint at `https://login.microsoftonline.com/<tenantId>/discovery/v2.0/keys`. Keeping the MCP server stateless across HTTP requests avoids session-affinity failures across Microsoft egress workers.
- **Microsoft egress IPs observed:** Admin discovery arrived from `52.250.92.252` and `52.250.92.254`; runtime user tool calls arrived from `48.202.86.134`, `74.179.18.198`, `172.170.18.220`, and `172.170.219.212`.
- **No data indexed into Microsoft 365:** Zero items were synced to Microsoft Graph; every answer and permission decision happened live on the MCP server at query time.

## Drop-in reference server

Run the zero-dependency Direction B reference server in [`src/federated-mcp-server.ts`](../../src/federated-mcp-server.ts) directly instead of building the Streamable HTTP and Entra RS256 layer from scratch.

- **What it implements:** Fail-closed Entra v2 RS256 JWKS verification (`verifyEntraBearerToken` with 10-minute key cache and automatic key-rotation refresh), RFC 9728 metadata at `GET /.well-known/oauth-protected-resource`, stateless `POST /mcp` (`2025-03-26` and `2025-06-18`), `GET /mcp` -> `405` (`Allow: POST`), `GET /healthz`, `server/discover` -> `-32601`, `notifications/initialized` -> `202`, and `recall`, `reflect`, and `retain` scoped strictly by verified caller `oid` and team membership.
- **Run locally:** Configure `CONNECTOR_TENANT_ID` (or `TENANT_ID`) and `CONNECTOR_ALLOWED_AUDIENCES` (both your app ID GUID and the Teams Developer Portal `api://auth-<config-guid>/<app-id>` URI) in `.env` (see [`.env.example`](../../.env.example)), then run `npm run federated-server` to listen on `http://127.0.0.1:8790/mcp`.
- **Run in a container or plug in your database:** Build the multi-stage Node 22 [`Dockerfile`](../../Dockerfile) and launch with `federated-server` (or `worker` for Direction A). By default, `FederatedMcpServer` shares `data/facts.json` with Direction A's `JsonFactStore`; pass any custom `FederatedMemoryStore` implementation to back it with Postgres, DynamoDB, or a vector database.
- **Offline verification:** Run `npm test` to execute [`test/federated-mcp-server.test.mjs`](../../test/federated-mcp-server.test.mjs), which tests RS256 signatures, fail-closed claim rejection, key rotation, symmetric cross-user and team isolation, and the Copilot wire contract using ephemeral RSA-2048 keys.
