# Onboarding Guide: Connecting a Shared-Memory Backend to Microsoft Work IQ

Follow these steps in order to set up Microsoft Work IQ in a Microsoft Entra tenant. Work IQ blocks data calls until step 1 (billing) and step 2 (tenant enablement) are complete.

For a fresh test tenant, automate steps 2 through 4 and step 7 in one command with `scripts/bootstrap-tenant.mjs`, then seed synthetic Microsoft 365 files, emails, and Teams messages with `scripts/seed-content.mjs`. For fully headless coding-agent runs (dedicated cloud-only test admin, software TOTP, Azure Key Vault, and Provisioner cleanup), follow [`docs/agent-admin-automation.md`](docs/agent-admin-automation.md).

## Who approves what

| Step | What is requested | Required role |
| --- | --- | --- |
| 1. Enable usage-based billing | Activate a Copilot Credits spending policy covering Work IQ API with a PoC monthly cap and assign PoC users (and the Entra Agent User) | Global Administrator or Billing Administrator (plus Contributor on the Azure subscription) |
| 2. Enable Work IQ in the tenant | Create the Work IQ enterprise service principal once per tenant | Global Administrator |
| 3. Register your backend app | Single-tenant confidential Web app registration (`CLIENT_ID` + secret or federated credential) | Developer (if permitted) or Application Administrator |
| 4. Grant admin consent | Tenant-wide consent for `WorkIQAgent.Ask` (and optional comparison scopes) | Global Administrator, Privileged Role Administrator, Cloud Application Administrator, or Application Administrator |
| 6. Review Conditional Access | Confirm sign-in frequency and token policies for your backend app | Security / Conditional Access Administrator |
| 7. Recommended for scheduled jobs: Entra Agent User | Create Blueprint, Agent Identity, and Agent User for team-shared proactive sweeps | Agent ID Administrator (or Privileged Role Administrator for Graph app roles) |

## Fast path: automated tenant bootstrap & content seeder

On a new test tenant where you have Global Administrator access, run the bootstrap script to automate Steps 2, 3, 4, and 7:

```bash
npm run bootstrap -- --domain <your-tenant>.onmicrosoft.com --device-code --out-env .env.billed --write-secrets
```

Secret storage options:

- `--write-secrets`: writes secrets into the mode-`0600`, gitignored `--out-env` file for quick local testing.
- `--keychain-service workiq-agent-poc/<tenant>`: stores secrets in macOS Keychain and keeps `--out-env` strictly non-secret (default on macOS when `--write-secrets` is omitted).
- `--secrets-out ~/.config/workiq-agent-poc/secrets.env`: writes secrets to a separate mode-`0600` file outside the repository.
- `--admin-token-stdin`: pipes an existing admin Graph access token instead of `--device-code` or Azure CLI.

On a blank tenant with no existing mail, files, or chats, run the synthetic content seeder ("Contoso Applied Systems" / "Project Kestrel") after Microsoft 365 licenses finish provisioning:

```bash
npm run seed -- --env-file .env.billed --device-code
```

The seeder uploads 4 OneDrive files (2 shared explicitly with the Entra Agent User, 1 shared with a second user only, and 1 kept strictly private to the primary user with canary marker `KESTREL-ALICE-PRIVATE-ONLY-7419`), sends 3-4 synthetic emails, and creates a Teams group chat. If Exchange, OneDrive, or Teams are still warming up on a new tenant, the script logs `warming_up` and can be re-run safely in 5-10 minutes.

## Step 1: Turn on Copilot Credits billing

1. Open **Microsoft 365 admin center > Copilot > Cost management > Get started** ([Enable Work IQ](https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/enable-work-iq)).
2. Select an Azure pay-as-you-go subscription (or prepaid capacity pack) and activate a spending policy that includes **Work IQ API**.
3. Scope the policy to your PoC users (or a PoC security group) and include the **Entra Agent User** if you plan to run scheduled team sweeps (`T7`). Set a monthly credit limit. Any user outside the spending policy receives an access error even when app permissions are valid.
4. No per-user Microsoft 365 Copilot seat is required for Work IQ; usage bills per call in Copilot Credits ($0.01/credit pay-as-you-go). Live verification on a billed commercial tenant with zero Microsoft 365 Copilot seats assigned confirmed HTTP `200` across `retrieve`, `fetch`, and `ask` for both delegated human tokens (`T3`) and an unlicensed Entra Agent User (`T7`), while Microsoft Graph Copilot APIs (`T9`) returned HTTP `403` without a paid Copilot seat. Microsoft Cost Management reconciled the live bill ~4.5 hours post-run at `268` credits (`$2.68`, `101` sessions): `148` (`$1.48`) on `Shared Memory Agent User` and `120` (`$1.20`) on the delegated human, both with `Microsoft Copilot License: No`. See [`docs/billing/README.md`](docs/billing/README.md) for the seven real Admin Center screenshots, $25 monthly cap walkthrough, and bill reconciliation.

## Step 2: Turn Work IQ on once per tenant

Have a Global Administrator create the Work IQ service principal (`fdcc1f02-fc51-4226-8753-f668596af7f7`) once:

```bash
az ad sp create --id fdcc1f02-fc51-4226-8753-f668596af7f7
```

Or via Microsoft Graph: `POST https://graph.microsoft.com/v1.0/servicePrincipals` with body `{"appId": "fdcc1f02-fc51-4226-8753-f668596af7f7"}`.

## Step 3: Register your confidential client app

1. In **Microsoft Entra admin center > App registrations > New registration**, create a single-tenant app (for example, `WorkIQ Shared Memory Backend`).
2. Under **Authentication > Add a platform > Web**, add your callback redirect URI (`http://localhost:8788/auth/callback` for local testing, or your backend's HTTPS callback URL in production).
3. Under **Certificates & secrets**, create a client secret for local testing (or configure a certificate or workload identity federation for production). Never commit secrets to Git; load them from your secret manager, macOS Keychain, or a gitignored `.env` file.

## Step 4: Add permissions and grant admin consent

Under **API permissions > Add a permission**:

1. **APIs my organization uses > Work IQ > Delegated permissions** (appears only after Step 2):
   - Required: `WorkIQAgent.Ask` ([Work IQ permissions reference](https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/permissions)).
   - Optional: `WorkIQ.Read` or `WorkIQ.Act` if you plan to enable SharePoint or Viva Engage tool suites.
2. **Microsoft Graph > Delegated permissions**:
   - Required: `offline_access`, `User.Read`, `openid`, `profile`.
   - Optional (only if you also run the side-by-side free Graph Copilot API comparison in `T9` for Copilot-licensed users): `Files.Read.All`, `Sites.Read.All`, `Mail.Read`, `People.Read.All`, `OnlineMeetingTranscript.Read.All`, `Chat.Read`, `ChannelMessage.Read.All`, `ExternalItem.Read.All`.
3. Select **Grant admin consent** for the organization. All Work IQ scopes require admin consent.

## Step 5: Choose how users enroll for on-demand enrichment

The backend supports two ways to capture a user's initial delegated refresh token without putting Work IQ logic into a Teams bot:

- **Option A — Auth Code + PKCE enrollment link (works everywhere, including Teams channels):** Build an enrollment URL with `buildEnrollmentUrl()` in `src/auth.ts` (or run `npm run enroll` locally). A bot can send this link in a 1:1 DM. Once the user signs in, the backend exchanges the code as a confidential client and encrypts the refresh token into its vault keyed by the user's Entra OID.
- **Option B — Teams Bot SSO + OBO bridge (`src/bot-sso-example.ts`):** When a user interacts with your Teams bot in a 1:1 or group chat, the bot obtains a Teams SSO user token audienced to your backend API and forwards it to `POST /api/auth/bot-sso-enroll`. The backend performs the OAuth 2.0 On-Behalf-Of exchange for `WorkIQAgent.Ask` + `offline_access` and stores the refresh token. Teams Bot SSO works in 1:1 and group chats, not in Teams channels ([Bot SSO overview](https://learn.microsoft.com/en-us/microsoftteams/platform/bots/how-to/authentication/bot-sso-overview)); fall back to Option A for channel-only users.

## Step 6: Check Conditional Access sign-in frequency

Review Conditional Access policies targeting your backend app registration with your security team:

- Entra refresh tokens default to a 90-day sliding window and renew on each use ([Microsoft Entra refresh tokens](https://learn.microsoft.com/en-us/entra/identity-platform/refresh-tokens)).
- A short sign-in frequency policy causes background refresh calls to fail with `interaction_required` (or downstream `insufficient_claims`), which `acquireTokenSilent()` surfaces as `ReenrollmentRequiredError` so the backend can prompt the user to re-enroll without crashing background jobs.

## Step 7 (Recommended for scheduled jobs): Provision an Entra Agent User

For scheduled proactive jobs that are not triggered by a specific person's action, give your backend an **Entra Agent User** rather than looping over stored human refresh tokens. An Agent User is not a tenant-wide crawler: like a new team member, it sees only its own mailbox, the chats and teams it is added to, and files shared with it ([Entra Agent Users](https://learn.microsoft.com/en-us/entra/agent-id/agent-users)), keeping audit logs and cost attribution clean under one dedicated identity.

Provisioning creates four Entra resources in order (automated by `scripts/bootstrap-tenant.mjs`; note that Entra Agent ID Graph endpoints reject Azure CLI delegated tokens carrying `Directory.AccessAsUser.All`, so manual provisioning requires a dedicated provisioner app with Graph application permissions or the Entra admin center wizard):

1. **Agent Identity Blueprint:** `POST /v1.0/applications/microsoft.graph.agentIdentityBlueprint` (`OData-Version: 4.0`, with a human sponsor in `sponsors@odata.bind`).
2. **Blueprint Principal:** `POST /v1.0/servicePrincipals/microsoft.graph.agentIdentityBlueprintPrincipal` (`{"appId": "<blueprintAppId>"}`). Grant it `AgentIdUser.ReadWrite.IdentityParentedBy` and add a credential (certificate or managed identity FIC for production; secret for local testing).
3. **Agent Identity:** `POST /v1.0/servicePrincipals/microsoft.graph.agentIdentity` (`displayName`, `agentIdentityBlueprintId`, `sponsors@odata.bind`).
4. **Agent User:** `POST /v1.0/users/microsoft.graph.agentUser` using the Blueprint's Graph token (`accountEnabled: true`, `displayName`, `mailNickname`, `userPrincipalName`, `identityParentId: "<agentIdentityObjectId>"`).
5. **Delegated consent grant for Work IQ:** `POST /v1.0/oauth2PermissionGrants` with `clientId: "<agentIdentityObjectId>"`, `consentType: "Principal"`, `principalId: "<agentUserObjectId>"`, `resourceId: "<workiqServicePrincipalObjectId>"`, and `scope: "WorkIQAgent.Ask"`.
6. **Assign the Agent User to the Copilot Credits spending policy** and add it to the target Teams chats or shared folders.

Configure `AGENT_BLUEPRINT_APP_ID`, `AGENT_BLUEPRINT_SECRET`, `AGENT_IDENTITY_APP_ID`, and `AGENT_USER_OBJECT_ID` in `.env`. `acquireAgentUserToken()` in `src/auth.ts` runs the three-hop `user_fic` flow automatically and produces an `idtyp=user` token carrying `xms_sub_fct=[3, 13]`.

## Step 8: Run verification and demo

```bash
npm install
npm test
npm run enroll -- --env-file .env.billed
npm run verify -- --env-file .env.billed --out data/verify-results.json
npm run demo -- --env-file .env.billed
npm run report -- --env-file .env.billed
```

### Manual `.env` setup & local MCP front door

If you configure `.env` manually instead of using `npm run bootstrap`:

```bash
cp .env.example .env
node -e "console.log(require('crypto').randomBytes(32).toString('hex'))"
# Fill TENANT_ID, CLIENT_ID, CLIENT_SECRET, and VAULT_ENCRYPTION_KEY in .env
```

Start the minimal shared-memory MCP front door (`retain` and `recall`) locally on `http://127.0.0.1:8787/mcp`:

```bash
npm run worker
```

## Architecture and identity reference

```mermaid
flowchart LR
    U["User"] -->|"signs in once (Auth Code + PKCE or Teams Bot SSO)"| E["Microsoft Entra ID"]
    E -->|"delegated token + refresh token (offline_access)"| S["Shared-memory backend (src/auth.ts + src/memory-worker.ts)"]
    S -->|"AES-256-GCM encrypted refresh token keyed by OID"| V[("Encrypted token vault")]
    A["Scheduled job"] -->|"3-hop user_fic (Blueprint -> Agent Identity -> Agent User)"| E
    M["MCP front door: retain / recall"] -->|"missing M365 context or scheduled sweep"| S
    S -->|"delegated token (on-demand) or Agent User token (scheduled)"| E
    S -->|"Streamable HTTP MCP: retrieve + fetch"| W["Work IQ (workiq.svc.cloud.microsoft/mcp)"]
    W -->|"trimmed to the caller's M365 permissions"| G["Mail, chats, meetings, files, people"]
    S -->|"facts tagged { ownerOid, partition, sourceId, retrievedAt }"| D[("Fact store (JSON stub / Postgres)")]
    S -->|"per-call latency & estimated credits"| L[("JSONL telemetry ledger")]
```

### Choosing an identity model

Work IQ rejects app-only tokens (`client_credentials`), including autonomous Entra Agent Identity tokens, with HTTP `401`. Choose the identity flow by trigger type:

| Pattern | What it reaches | Identity & token flow | Best fit |
| --- | --- | --- | --- |
| **Delegated user token (on-demand)** | Everything the asking person can see across mail, Teams chats, meetings, OneDrive, SharePoint, and people via Work IQ `retrieve` and `fetch`. | Confidential client + Teams Bot SSO / Auth Code PKCE (`src/auth.ts`). | On-demand enrichment triggered by a specific person's session, writing into `user:<oid>`. |
| **Entra Agent User (recommended for scheduled jobs)** | Only the agent user's own mailbox, Teams chats/teams it is added to, and files shared with it ([Entra Agent User guide](https://learn.microsoft.com/en-us/entra/agent-id/agent-user-oauth-flow)). | Three-hop `user_fic` impersonation (`Blueprint -> Agent Identity -> Agent User`, `idtyp=user`, `xms_sub_fct` containing `13`). | Scheduled proactive sweeps of shared team channels, group chats, mailboxes, or shared folders into `team:<agentOid>` without storing human refresh tokens. |
| **Per-user refresh-token fan-out (optional for personal scheduled sweeps)** | Each enrolled person's private Microsoft 365 context (1:1 chats, private mail, personal OneDrive) on a schedule. | Confidential client + stored `offline_access` refresh token per user (`src/auth.ts`). | Use only when scheduled jobs must sweep private personal context; heavier token custody and sensitive to Conditional Access sign-in frequency. |
| **Microsoft Graph app-only (avoid unless required)** | Tenant-wide, workload-by-workload reads with no unified semantic search across mail, chats, and meetings. | Standard `client_credentials` with broad Graph application permissions and workload access policies. | Last resort when tenant-wide unattended export is required outside Work IQ. |
| **Microsoft Graph Copilot APIs (optional comparison)** | SharePoint, OneDrive, and Copilot connectors for Retrieval; grounded Q&A for Chat. Zero extra Copilot Credit cost for Microsoft 365 Copilot-licensed users ([Retrieval API](https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/api/ai-services/retrieval/copilotroot-retrieval)). | Delegated user token with Graph read scopes (`src/workiq-client.ts`). | Low-cost file and chat baseline for Copilot-licensed users. |

**Access-boundary contract:** Work IQ trims results to the caller whose token the backend used, not to the audience of a group chat or shared store. Every enriched fact in `src/memory-worker.ts` stores `{ ownerOid, partition, sourceId, retrievedAt }`, and `recall` restricts reads to `requesterOid` (plus opt-in `team:*` partitions) so widening visibility is always explicit and reversible.

### Cost and audit model

Work IQ bills in Copilot Credits at $0.01 per credit on pay-as-you-go ([Work IQ general availability licensing](https://www.microsoft.com/en-us/licensing/news/work-iq-general-availability)). Published baseline rates are 0.1 credits per Tool API call (`fetch`, `fetch_blob`), variable credits for reasoning and search calls (`retrieve`, `ask`), and 0 credits for metadata calls (`initialize`, `tools/list`, `search_paths`, `get_schema`, `list_agents`) or Microsoft Graph Copilot APIs for Copilot-licensed users.

Every call made through `WorkIqMcpClient` or `GraphCopilotClient` appends a non-secret record `{ timestamp, userOid, mode, tool, latencyMs, httpStatus, isError, estimatedCopilotCredits, estimatedUsd }` to `data/telemetry.jsonl`. Run `npm run report` to aggregate calls, latency, and estimated spend per user OID, auth mode, and tool, and reconcile actual billed spend in **Microsoft 365 admin center > Copilot > Cost management**.

### Repository layout

| Path | Responsibility |
| --- | --- |
| `src/config.ts` | Zero-dependency `.env` loader, `--env-file` resolver, Work IQ constants (`fdcc1f02-fc51-4226-8753-f668596af7f7`), and typed runtime config. |
| `src/auth.ts` | Auth code + PKCE enrollment, AES-256-GCM on-disk `EncryptedTokenVault`, unattended `acquireTokenSilent`, non-secret `inspectTokenClaims`, app-only helper, OBO helper, and three-hop Entra Agent User (`user_fic`) helper. |
| `src/workiq-client.ts` | Streamable HTTP MCP client (`2025-06-18`) for `https://workiq.svc.cloud.microsoft/mcp` plus `GraphCopilotClient` for side-by-side comparison. |
| `src/memory-worker.ts` | Minimal shared-memory MCP front-door stub (`retain`, `recall`), `BackgroundEnricher`, `JsonFactStore` with strict owner partitioning, and `ScheduledSweepRunner`. |
| `src/bot-sso-example.ts` | Minimal Teams Bot Framework SSO-to-OBO bridge forwarding an inbound SSO assertion to the backend so no Work IQ logic lives in the bot. |
| `src/telemetry.ts` & `src/report.ts` | Per-call JSONL telemetry ledger, Copilot Credits estimator, and `npm run report` CLI summary. |
| `scripts/bootstrap-tenant.mjs` | Automated idempotent tenant bootstrap: Work IQ SP, confidential app registration + consent, and full Entra Agent User chain. |
| `scripts/seed-content.mjs` | Synthetic Microsoft 365 content seeder ("Contoso Applied Systems" / "Project Kestrel") across OneDrive (shared + private ACL canary), Exchange, and Teams. |
| `scripts/verify-identities.mjs` | Live identity test suite (`T1`, `T2`, `T3`, `T7`, `T8`, `T9`), parameterized via `.env` or `--env-file <path>`. |
| `scripts/demo.mjs` | End-to-end `retain` -> unattended enrich -> scheduled sweep -> isolation `recall` -> telemetry report demo. |
| `test/*.test.mjs` | Offline unit test suite (`node:test`) covering the vault, redaction, MCP framing, telemetry, enricher partitioning, Bot SSO OBO bridge, bootstrap, and seeder. |

## Visual guides and live verification proofs

- **[Work IQ PAYG Billing & Entra Agent User Proof](docs/billing/README.md):** Step-by-step Cost Management setup with a $25 monthly cap, live billed `T3`/`T7` HTTP `200` verification on a commercial tenant with zero Microsoft 365 Copilot seats assigned, private-canary ACL isolation proof, live Microsoft Cost Management bill reconciliation (`268` credits / `$2.68`), and 7 real Admin Center screenshots.
- **[Custom Federated Copilot Connector Proof](docs/federated-connector/README.md):** Direction B live benchmark across two licensed Copilot users, wire-level MCP contract, setup caveats, and 8 live screenshots.
- **[Automating Test-Tenant Admin Work](docs/agent-admin-automation.md):** Software TOTP, Azure Key Vault, Graph Provisioner, and synthetic ACL seeding patterns for repeatable headless agent runs.
- **Live video walkthroughs:** Watch inline at [customer-innovation.github.io/workiq-agent-poc/#demos](https://customer-innovation.github.io/workiq-agent-poc/#demos), or download [`docs/videos/01-copilot-federated-connector.mp4`](docs/videos/01-copilot-federated-connector.mp4) (Direction B) and [`docs/videos/02-workiq-billed-and-agent-user.mp4`](docs/videos/02-workiq-billed-and-agent-user.mp4) (Direction A).
