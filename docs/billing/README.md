# Work IQ Pay-As-You-Go Billing & Entra Agent User Proof

Work IQ bills custom apps and agents through Microsoft 365 Copilot Credits pay-as-you-go (PAYG), and it works with **zero Microsoft 365 Copilot ($30/user/month) seats** — including for an unattended **Microsoft Entra Agent User** (`user_fic`, `xms_sub_fct: [3, 13]`) that holds neither a Copilot seat nor an Office 365 license.

Every screenshot, latency, HTTP status, and request ID below comes directly from a live verification run against a billed commercial Microsoft 365 test tenant with zero Microsoft 365 Copilot licenses assigned and a `$25.00/month` (`2,500` Copilot Credits) PAYG spending policy enabled.

> **Watch the live walkthrough:** [Watch Demo 2 on the interactive showcase](https://customer-innovation.github.io/workiq-agent-poc/#demos) ([direct MP4 download](../videos/02-workiq-billed-and-agent-user.mp4)) for the Microsoft 365 admin center Cost management portal, live `npm run verify` runs, concurrent delegated vs. Entra Agent User ACL isolation probes, and `npm run report`.

---

## How Work IQ PAYG billing works

Without a spending policy, Work IQ accepts OAuth sign-in (`initialize` and `tools/list` return HTTP `200`) and then returns `NoPolicy` on data-access tool calls (`retrieve`, `fetch`, `ask`). Once you activate a pay-as-you-go spending policy covering **Work IQ API for custom apps and agents**, every authorized user identity — human or Entra Agent User — can run Work IQ tools immediately up to the monthly credit cap you set.

| Work IQ tool category | Tool names | Estimated Copilot Credits | Estimated USD (`$0.01`/credit) |
| --- | --- | --- | --- |
| Metadata & discovery | `initialize`, `tools/list`, `list_agents`, `search_paths`, `get_schema` | `0.0` | `$0.000` |
| Direct entity fetch | `fetch`, `fetch_blob` | `0.1` | `$0.001` |
| Grounded workplace search | `retrieve` | `1.0` | `$0.010` |
| Full multi-source synthesis | `ask` | `20.0` | `$0.200` |

**Why this matters for shared-memory backends:** A background worker that relies on `retrieve` (`$0.01`) and `fetch` (`$0.001`) instead of calling `ask` (`$0.20`) on every sweep stays pennies per day, while a hard monthly spending limit in Microsoft 365 admin center prevents surprise bills.

### PAYG Work IQ vs. Microsoft Graph Copilot APIs (zero-seat contrast)

On the same tenant with zero Microsoft 365 Copilot seats assigned, we ran both APIs back to back:

- **Microsoft Graph Copilot Retrieval & Chat (test T9):** Returned **HTTP `403`** (`Authorization Failed - User does not have valid license`) because those Graph endpoints require a paid Microsoft 365 Copilot seat per user.
- **Work IQ MCP over PAYG (delegated human test T3 and Entra Agent User test T7):** Returned **HTTP `200`** across `retrieve`, `fetch`, and `ask` with zero Copilot seats assigned.

---

## Step-by-step setup in Microsoft 365 admin center

Open **Microsoft 365 admin center** (`admin.cloud.microsoft`) and go to **Copilot > Cost management**.

### 1. Find the Work IQ API usage-based billing card

![Cost management overview showing the Work IQ API usage-based billing card](images/01-cost-management-workiq-card.png)

**What to notice:** Under **Unlock AI experiences enabled by usage-based billing**, Microsoft groups **Work IQ API** alongside Copilot Code, Copilot Cowork, and Copilot Managed Runtime. Clicking **Activate default spending policy** launches the single-drawer setup.

### 2. Link an Azure subscription and set a monthly cap

![Activate the default spending policy drawer with Azure subscription 1 and a $25 monthly limit](images/02-activate-spending-policy.png)

**What to notice:** Select **Use a pay-as-you-go subscription**, choose your linked Azure subscription, and set a hard monthly cap under **Limit monthly spending**. Microsoft enforces a `$10` minimum (`1,000` credits) and recommends `$25` (`2,500` credits) for pilots. We capped this proof-of-concept tenant at `$25.00/month`.

### 3. Confirm the policy is enabled across all users

![Configuration tab showing All Users Policy enabled for Work IQ API with a 2,500 credit monthly limit](images/03-all-users-policy-enabled.png)

**What to notice:** Once activated, **All Users Policy** switches to **Enabled** with budget scope **All users**, **Work IQ API for custom apps and agents** included in **Agents and services**, a **2,500 credits** monthly limit, and **Pay-as-you-go (Azure subscription 1)** as the billing method.

### 4. Inspect scope, services, and zero-license status

![All Users Policy detail drawer showing Enabled status, All users scope, Work IQ API, $25 monthly limit, and the zero Copilot licenses banner](images/04-policy-detail-and-scope.png)

**What to notice:** The top info banner reads **"No Microsoft Copilot licenses are assigned, so users in this policy can't use Cowork yet."** Even with zero Copilot licenses on the tenant, **Work IQ API for custom apps and agents** is active under **Identity > All users**, covering both human users and Entra Agent Users.

### 5. Reconcile posted spend under Consumption > Policies

![Cost management Consumption Policies tab showing All Users Policy enabled with 2 active users, 268 Copilot Credits used, and $2.68 cost](images/05-consumption-dashboard.png)

**What to notice:** Microsoft's usage-based billing meter posted **~4.5 hours** after our live calls (right inside the expected 1–24 hour aggregation window), reporting **`268` Copilot Credits (`$2.68`, `11%` of the `2,500`-credit monthly cap)** across **`2` active users** under **All Users Policy**. Immediately after the run, the portal showed `0` credits while aggregation ran, so local JSONL telemetry (`data/telemetry.jsonl`, summarized via `npm run report`) provided immediate visibility during execution.

### 6. Confirm native per-principal attribution under Consumption > Users & groups

![Cost management Consumption Users and groups tab showing Shared Memory Agent User at 148 credits ($1.48) and the delegated human user at 120 credits ($1.20), both with Microsoft Copilot License No](images/06-consumption-by-user-and-agent.png)

**What to notice:** Microsoft Cost Management attributes spend natively to each identity and explicitly records **`Microsoft Copilot License: No`** on both rows:

- **`Shared Memory Agent User`** (`shared-memory-agent@`, unlicensed Entra Agent User): **`148` credits (`$1.48`)** against the `2,500`-credit monthly limit.
- **Delegated human user** (personal name and email redacted): **`120` credits (`$1.20`)** against the `2,500`-credit monthly limit.

### 7. Confirm service-level session volume under Consumption > Services & agents

![Cost management Consumption Services and agents tab showing Work IQ API for custom apps and agents with 2 active users, 101 sessions, 268 credits used, and $2.68 cost](images/07-consumption-by-service.png)

**What to notice:** **Work IQ API for custom apps and agents** reports **`2` active users**, **`101` sessions**, **`268` total credits used**, and **`$2.68`** cost, tying the billed spend directly to Work IQ MCP traffic.

**Operational takeaway:** Do not rely on the Cost management UI for real-time per-request debugging or rate limiting while meters lag by several hours. Pair your monthly Cost management cap with the local append-only JSONL telemetry ledger (`data/telemetry.jsonl`, summarized via `npm run report`) for immediate per-OID, per-mode, and per-tool spend visibility, then reconcile against **Copilot > Cost management > Consumption** once Microsoft's meter posts.

---

## Live verification results (zero Copilot seats)

We ran `npm run verify -- --env-file .env.billed` against `https://workiq.svc.cloud.microsoft/mcp` (`WorkIQ 1.0.816.0`, MCP protocol `2025-06-18`, 12 tools exposed).

| Identity path | Verification ID | Entra token claims | Work IQ MCP result | Observed latency & request ID |
| --- | --- | --- | --- | --- |
| App-only client credentials | `T2` | `idtyp: "app"`, `xms_sub_fct: [3, 9]` | **HTTP `401`** rejected at `initialize` | `613 ms`, `7a5b793a-d2cd-4fb4-a8fe-2173e6a0d7d2` |
| Delegated human refresh token (2 unattended cycles, 0 Copilot seats) | `T3` | `idtyp: "user"`, `oid: aabd356e-...`, `scp: WorkIQ.Act WorkIQ.Read WorkIQAgent.Ask` | **HTTP `200`** on `initialize`, `tools/list`, `list_agents`, `search_paths`, `get_schema`, `retrieve`, `fetch` | `retrieve`: `7,702 ms` (`72d68c59-04f6-4e87-87dc-103aa15d6764`); `fetch`: `667 ms` (`aa3d92fb-e9d0-4922-aa1a-15ff7b9b7554`) |
| Entra Agent User 3-hop `user_fic` (0 Copilot seats, 0 O365 licenses) | `T7` | `idtyp: "user"`, `oid: 1830d1f8-...`, `xms_sub_fct: [3, 13]`, `xms_act_fct: [3, 9, 11]` | **HTTP `200`** on `initialize`, `tools/list`, `list_agents`, `retrieve`, `fetch`, and Graph `/v1.0/me` (`Shared Memory Agent User`) | `retrieve`: `8,486 ms` (`32a272b1-cee4-4d44-96f3-7aef291fbf46`); `fetch`: `814 ms` (`985bfffa-1a43-4c6e-b12d-895b99887334`) |
| Entra Agent Identity autonomous (2-hop app-only) | `T8` | `idtyp: "app"`, `xms_sub_fct: [3, 9, 11]` | **HTTP `401`** rejected at `initialize` | `0791d456-96c2-4b8c-9cbf-ed9d86c92deb` |
| Microsoft Graph Copilot Retrieval & Chat (free with M365 Copilot seat) | `T9` | `idtyp: "user"`, `aud: https://graph.microsoft.com` | **HTTP `403`** (`User does not have valid license`) | Retrieval `1,944 ms`; Chat `4,656 ms` |

---

## Live ACL isolation proof: delegated human vs. Entra Agent User

To prove that an Entra Agent User sees **only** content explicitly shared with it and never leaks another user's private files, we seeded synthetic **Project Kestrel** items on the billed test tenant:

- **Shared with both the human user and `shared-memory-agent@`:** OneDrive files (`Project-Kestrel-Architecture.md`, `Q1-Rollout-Decisions.md`), a Teams group chat (`Project Kestrel Core Team`), and a weekly digest email containing the shared marker `KESTREL-SHARED-TEAM-UPDATE`.
- **Strictly private to the human user:** OneDrive file `Alice-Private-Draft-Budget.md` containing private canary `KESTREL-ALICE-PRIVATE-ONLY-7419` and a `$42,500` contingency reserve.

| Live Work IQ probe | Delegated human (`T3`, `aabd356e-...`) | Entra Agent User (`T7`, `1830d1f8-...`) | Isolation outcome |
| --- | --- | --- | --- |
| `retrieve` on shared Project Kestrel query | **HTTP `200`** (`5,614 ms`, `9e7eda73-fa49-4980-b06d-13fce6a13044`) — `3` hits across Outlook, Teams, and OneDrive (`Project-Kestrel-Architecture.md`) | **HTTP `200`** (`6,743 ms`, `ac22e8ee-cffe-4f93-b820-b7bc414f8a2a`) — `1` hit from shared `Project Kestrel Core Team` Teams chat | Both identities ground on shared team context |
| `fetch` on shared `Project-Kestrel-Architecture.md` | **HTTP `200`** (`566 ms`, `821` bytes) | **HTTP `200`** (`860 ms`, `821` bytes) | Agent User reads explicitly shared OneDrive files via Work IQ even without a personal OneDrive license |
| `ask` on shared Project Kestrel cutover & `KESTREL-SHARED-TEAM-UPDATE` | **HTTP `200`** (`51,951 ms`, `21b2093b-4e8c-4ea6-a988-0e78e6f2b5a5`) — cites OneDrive docs, emails, and Teams chat | **HTTP `200`** (`28,003 ms`, `c8b3038d-6da5-45fd-8ad5-9f82183e35cc`; repeat run `11,547 ms`, `122c9a4c-1527-4050-a8a3-7ccc713cfe70`) — cites East US 2, March 15, 2026 cutover, and `Project Kestrel Core Team` | Agent User synthesizes shared team updates with zero Copilot seat |
| `fetch` on private `Alice-Private-Draft-Budget.md` | **HTTP `200`** (`756 ms`, `487` bytes) | **HTTP `404` `itemNotFound`** (`675 ms`) | OneDrive ACL blocks and hides unshared items from the Agent User |
| `ask` on private canary `KESTREL-ALICE-PRIVATE-ONLY-7419` | **HTTP `200`** (`20,137 ms`, `91a5562d-3d2f-481a-802a-a8412acd8cfe`) — retrieves `Alice-Private-Draft-Budget.md` and `$42,500` reserve | **HTTP `200`** (`12,100 ms`, `4b770210-22c4-4b52-a12c-edfdbb4e2f96`; repeat run `11,930 ms`, `44fb8af7-b8a7-4078-8ae0-b3693acf06bc`) — returns **"No matching items were found"** | **Zero private content leaked** |

**Bonus licensing finding for Entra Agent Users:** Direct Microsoft Graph calls with the Agent User token to `/v1.0/me/messages`, `/v1.0/me/chats`, and `/v1.0/me/drive/sharedWithMe` failed (`404 MailboxNotEnabledForRESTAPI` and `403` missing Office 365 license) because the Agent User has no Office 365 mailbox or personal OneDrive provisioned. Despite that, Work IQ MCP `retrieve`, `fetch` (by shared drive item URL), and `ask` all succeeded with **HTTP `200`** against shared Teams chats and shared OneDrive documents. If your Agent User also needs its own Exchange inbox, assign a lightweight Exchange Online or Business Basic license to the Agent User account.

---

## Reconciling Microsoft-billed Cost management with local telemetry

Microsoft's Cost management meter posted **~4.5 hours** after our live verification runs (inside the expected 1–24 hour aggregation window), allowing a direct reconciliation between actual Microsoft billing and our local JSONL estimator (`data/telemetry.jsonl`).

| Principal | Microsoft Copilot License | Microsoft-billed (`Cost management`) | Local telemetry estimate | Reconciliation |
| --- | --- | --- | --- | --- |
| `Shared Memory Agent User` (unlicensed Entra Agent User, `1830d1f8-...`) | `No` | **`148` credits (`$1.48`)** | `~175.7` credits (`$1.76`) | Actual Microsoft billing came in **~15% below** our conservative local estimator |
| Delegated human user (`aabd356e-...`) | `No` | **`120` credits (`$1.20`)** | `~120.3` credits (`$1.20`) | Matched to within **0.25%** |
| **Total (`Work IQ API for custom apps and agents`, `101` sessions)** | **`No` (both)** | **`268` credits (`$2.68`, `11%` of `2,500`-credit cap)** | `~296.0` credits (`$2.96`) | Actual Microsoft billing came in **~9.5% below** local estimate |

During the run itself (before the portal updated), running `npm run report -- --env-file .env.billed` after the initial 126-call verification, demo, and ACL suite provided immediate local per-OID, per-mode, and per-tool attribution:

```text
Work IQ & Graph Copilot Telemetry Summary
=========================================
Total calls: 126 | Errors: 15 | Est. Copilot Credits: 286.60 | Est. USD (@ $0.01/credit): $2.8660

By User OID
-----------
  1830d1f8-****                          calls= 56  err= 3  avgMs= 3045  credits=172.70  usd=$1.7270
  aabd356e-****                          calls= 60  err= 2  avgMs= 3483  credits=113.90  usd=$1.1390
  agent-identity-app-only                calls=  5  err= 5  avgMs=  501  credits=  0.00  usd=$0.0000
  app-only                               calls=  5  err= 5  avgMs=  492  credits=  0.00  usd=$0.0000

By Mode
-------
  graph-copilot                          calls=  2  err= 2  avgMs= 3300  credits=  0.00  usd=$0.0000
  workiq-agent-user                      calls= 56  err= 3  avgMs= 3045  credits=172.70  usd=$1.7270
  workiq-app-only                        calls= 10  err=10  avgMs=  497  credits=  0.00  usd=$0.0000
  workiq-refresh                         calls= 58  err= 0  avgMs= 3490  credits=113.90  usd=$1.1390

By Tool
-------
  ask                                    calls= 13  err= 0  avgMs=17524  credits=260.00  usd=$2.6000
  copilot/chat                           calls=  1  err= 1  avgMs= 4656  credits=  0.00  usd=$0.0000
  copilot/retrieval                      calls=  1  err= 1  avgMs= 1944  credits=  0.00  usd=$0.0000
  fetch                                  calls= 19  err= 3  avgMs=  665  credits=  1.60  usd=$0.0160
  get_schema                             calls=  4  err= 0  avgMs=  172  credits=  0.00  usd=$0.0000
  initialize                             calls= 41  err=10  avgMs=  226  credits=  0.00  usd=$0.0000
  list_agents                            calls=  9  err= 0  avgMs=  323  credits=  0.00  usd=$0.0000
  retrieve                               calls= 25  err= 0  avgMs= 4759  credits= 25.00  usd=$0.2500
  search_paths                           calls=  4  err= 0  avgMs= 1095  credits=  0.00  usd=$0.0000
  tools/list                             calls=  9  err= 0  avgMs=  136  credits=  0.00  usd=$0.0000
```

Notice how `ask` accounts for `90.7%` of estimated credits (`260.00` of `286.60` credits across `13` calls), whereas `25` `retrieve` calls and `19` `fetch` calls together cost just `26.60` credits (`$0.27`). Keep background workers on `retrieve` + `fetch`, reserve `ask` for high-value synthesis, and run `npm run report` before checking **Copilot > Cost management > Consumption** after Microsoft's meter aggregation window completes.
