<p align="center">
  <img src="docs/assets/workiq-poc-hero.webp" alt="Captain and Stoker at a luminous glass workshop table bridging warm amber shared-memory crystals and bright teal workplace messages and files" width="100%">
</p>

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/cit-logo-light.png">
    <source media="(prefers-color-scheme: light)" srcset="docs/assets/cit-logo-dark.png">
    <img alt="Customer Innovation Team: Built with customers, for what's next" src="docs/assets/cit-logo-dark.png" width="200">
  </picture>
</p>

# Work IQ + Shared-Memory MCP

Your team has an internal memory system that holds institutional knowledge. Your people also work all day in Microsoft 365 — Outlook, Teams, OneDrive, and Copilot. This repository proves how to connect the two in **both directions**, with working TypeScript code (zero runtime dependencies), narrated live demos, and a playbook your coding agent can read to wire this into your own codebase.

> **Start here:** Prefer a guided visual walkthrough with inline narrated videos and an interactive architecture explorer? **Open the interactive showcase → [customer-innovation.github.io/workiq-agent-poc](https://customer-innovation.github.io/workiq-agent-poc/)**. Otherwise, follow **Steps 1 through 5** below in order (~5 minutes).

## Step 1 · Understand the two directions (30 seconds)

| Direction | What happens | Sign-in & permissions |
| --- | --- | --- |
| **Outbound: Your backend pulls from Microsoft 365 via Work IQ** | Your backend pulls emails, Teams chats, meetings, and OneDrive files through Work IQ (`retrieve`, `fetch`, `ask`) into separated personal and team memory partitions. | **Signed-in user token** (`WorkIQAgent.Ask`) when a person asks (`user:<oid>`); dedicated **Entra Agent User** added only to shared spaces for scheduled team jobs (`team:<agentOid>`). |
| **Inbound: Microsoft 365 Copilot calls your MCP server** | People ask normal questions in Microsoft 365 Copilot Chat, Cowork, Office apps, and Work IQ, and Copilot calls your stateless MCP tools (`recall`, `reflect`, `retain`) with nothing copied into Microsoft 365. | **Custom Federated Copilot Connector** with Microsoft Entra SSO; your server verifies each caller's Entra token live so private notes and team memories stay strictly scoped. |

**One identity rule to know up front:** Work IQ rejects generic app-only credentials because no user is signed in, keeping every lookup tied to real Microsoft 365 permissions — use a **signed-in user token** when a person asks and an **Entra Agent User** for scheduled team jobs.

**If plain Microsoft Graph APIs are free, why use Work IQ?**
- **One smart search across all of M365:** Raw Graph forces you to build your own search, chunking, ranking, and joins across mail, Teams, meeting transcripts, and files. Work IQ queries Microsoft's Copilot semantic index in one `retrieve` call.
- **One permission instead of an infosec gauntlet:** Ask IT for one delegated scope (`WorkIQAgent.Ask`) instead of half a dozen Graph permissions plus Exchange and transcript policies.
- **Works with zero Copilot seats:** Free Graph Copilot Retrieval only covers SharePoint/OneDrive files and refuses unlicensed accounts; Work IQ pay-as-you-go works for unlicensed people and Entra Agent Users.
- **Hosted MCP & governance built in:** One Microsoft-hosted MCP server with Purview enforcement and per-person / per-agent reporting in Microsoft 365 Admin Center.

## Step 2 · Watch both narrated demos — and jump straight into the code (2 minutes)

### Demo 1 — Microsoft 365 Copilot calling your shared-memory MCP server (`1m 45s`, narrated + captions)

**[▶ Watch narrated demo inline](https://customer-innovation.github.io/workiq-agent-poc/#demo-1)** · [Download MP4](docs/videos/01-copilot-federated-connector.mp4) · [Captions (.vtt)](docs/videos/01-copilot-federated-connector.vtt)

Watch Copilot invoke `recall` automatically in a fresh chat, save a shared team decision via zero-click `retain`, return that decision to a teammate in a brand-new chat 28 seconds later, and keep private facts separated per person via Entra token verification.

**Read the exact code behind Demo 1:**

- **Entra token verifier:** [`JwksKeyCache`](src/federated-mcp-server.ts#L118-L247) and [`verifyEntraBearerToken`](src/federated-mcp-server.ts#L287-L457) fetch tenant signing keys and verify every caller's identity before any tool runs.
- **Per-user `recall`, `reflect`, and `retain` tools:** [`executeToolCall`](src/federated-mcp-server.ts#L1004-L1264) restricts every read and write to the verified caller's private space (`user:<oid>`) and authorized team spaces.
- **Stateless Copilot HTTP MCP contract:** [`createHttpServer`](src/federated-mcp-server.ts#L1305-L1429) handles Copilot's per-turn MCP handshake (`GET /mcp` → `405`, `notifications/initialized` → `202`, `server/discover` → JSON-RPC `-32601`).
- **Zero-dependency container:** [`Dockerfile`](Dockerfile#L1-L35) packages a multi-stage Node 22 image that runs either `federated-server` (inbound from Copilot) or `worker` (outbound to Work IQ).

### Demo 2 — Your backend & Entra Agent User calling Work IQ (`1m 39s`, narrated + captions)

**[▶ Watch narrated demo inline](https://customer-innovation.github.io/workiq-agent-poc/#demo-2)** · [Download MP4](docs/videos/02-workiq-billed-and-agent-user.mp4) · [Captions (.vtt)](docs/videos/02-workiq-billed-and-agent-user.vtt)

Watch live pay-as-you-go setup in Microsoft 365 Admin Center (zero Copilot seats), Work IQ rejecting plain app-only credentials because no user is signed in, live lookups getting through for both a signed-in person and an unlicensed Entra Agent User, and private OneDrive drafts staying blocked because the file isn't shared.

**Read the exact code behind Demo 2:**

- **Entra Agent User sign-in & encrypted refresh-token vault:** [`acquireAgentUserToken`](src/auth.ts#L728-L795) acquires a user-typed token for the scheduled Agent User, and [`EncryptedTokenVault`](src/auth.ts#L303-L423) encrypts delegated refresh tokens on disk with AES-256-GCM keyed by user ID.
- **Work IQ MCP client:** [`WorkIqMcpClient`](src/workiq-client.ts#L124-L332) handles MCP session headers, JSON/SSE responses, and typed [`retrieve`, `fetch`, and `ask`](src/workiq-client.ts#L288-L309) calls.
- **Result parser & personal vs. team isolation:** [`extractItemsFromWorkIqResult`](src/memory-worker.ts#L150-L212) unpacks Work IQ retrieval results, while [`ScheduledSweepRunner`](src/memory-worker.ts#L449-L584) and [`SharedMemoryMcpFrontDoor`](src/memory-worker.ts#L590-L875) separate records into `user:<oid>` and `team:<agentOid>`.
- **Live identity & permission isolation checks:** [`scripts/verify-identities.mjs`](scripts/verify-identities.mjs#L41-L191) verifies app-only rejections, live lookups, and zero private file leakage end to end.
- **Local audit log:** [`estimateCopilotCredits` and `TelemetryLedger`](src/telemetry.ts#L56-L119) log each call's caller ID, latency, and HTTP status to local JSONL.

## Step 3 · What works out of the box (30 seconds)

- **Works with zero Copilot seats:** Both signed-in people and scheduled Entra Agent Users pull mail, Teams chats, meetings, and OneDrive files through Work IQ pay-as-you-go — no Copilot licenses needed.
- **Private files stay locked out:** Add your scheduled Agent User only to shared team spaces; it reads shared docs and Teams chats while private OneDrive drafts stay blocked because they aren't shared.
- **Copilot calls your memory server on its own:** People ask normal questions in Copilot Chat and get cited answers automatically (5/5 in fresh chats), with teammates' updates syncing in 28 seconds and private notes kept strictly separated.

**Licensing & budget caps:** Outbound calls to Work IQ run pay-as-you-go with whatever monthly budget cap your IT team sets (we used $25 in our test tenant) and show per-person and per-agent usage in Microsoft 365 Admin Center — see the [outbound setup & raw billing proof](docs/billing/README.md). Inbound calls from Copilot use each person's existing Microsoft 365 Copilot seat at `$0` extra, with zero data copied into Microsoft 365 — see the [Federated Connector setup & raw proof](docs/federated-connector/README.md).

## Step 4 · Hand this repo to your coding agent (60 seconds)

Paste this prompt into Claude Code, GitHub Copilot, or Codex to map the reference code into your own repository and generate an IT admin request checklist from [`AGENTS.md`](AGENTS.md) *(also mirrored at [`CLAUDE.md`](CLAUDE.md))*:

```text
Read AGENTS.md in this repo, inspect my codebase, and give me an adoption plan + IT admin checklist for integrating Work IQ and a Custom Federated Copilot Connector
```

Want to see what your agent outputs before running it? Read a complete sample in **[`docs/example-agent-adoption-plan.md`](docs/example-agent-adoption-plan.md)**.

## Step 5 · Run it in your own test tenant (15 minutes)

Prerequisites: Node.js 22+ and a Microsoft Entra test tenant (see [`ONBOARDING.md`](ONBOARDING.md) for manual tenant setup and Cost Management activation).

```bash
# 1. Install and run the unit test suite (zero runtime dependencies)
npm install && npm test

# 2. Bootstrap the Work IQ service principal, confidential app, and Entra Agent User chain
npm run bootstrap -- --domain <your-tenant>.onmicrosoft.com --device-code --out-env .env.billed --write-secrets

# 3. Activate Work IQ API pay-as-you-go in M365 Admin Center > Copilot > Cost management, then seed & verify
npm run seed -- --env-file .env.billed --device-code
npm run enroll -- --env-file .env.billed
npm run verify -- --env-file .env.billed --out data/verify-results.json
npm run demo -- --env-file .env.billed && npm run report -- --env-file .env.billed

# 4. Run the inbound federated MCP server (http://127.0.0.1:8790/mcp) or outbound worker (http://127.0.0.1:8787/mcp)
npm run federated-server
# or: npm run worker  (both targets are also packaged in ./Dockerfile)
```

## Go deeper

- **[Work IQ Pay-As-You-Go & 0-Seat Entra Agent User Proof](docs/billing/README.md)** — Monthly spending cap setup, permission isolation test results, raw Admin Center billing screenshots, and credit math.
- **[Custom Federated Copilot Connector Proof](docs/federated-connector/README.md)** — Automatic routing benchmark, wire-level MCP contract, setup gotchas, and 8 live screenshots.
- **[Automated Test-Tenant Admin Runs](docs/agent-admin-automation.md)** — Dedicated test admin, software TOTP, Azure Key Vault, Graph Provisioner, and synthetic permission seeding for unattended test loops.
- **[Onboarding & Architecture Guide](ONBOARDING.md)** — Manual tenant setup, identity choices, repository layout, and cost/audit model.
- **[Coding-Agent Adoption Playbook](AGENTS.md)** *(mirror: [`CLAUDE.md`](CLAUDE.md))* — File-by-file codebase mapping, IT admin request packet, and the 6 live-verified gotchas.
- Licensed under [MIT](LICENSE).
- *Independent, unofficial open-source reference built against publicly documented Microsoft 365, Entra, and Work IQ APIs using synthetic data. Provided as-is under the MIT License, with no official Microsoft endorsement, support, or SLA.*

