#!/usr/bin/env node
/**
 * Synthetic Microsoft 365 content seeder for blank test tenants.
 *
 * Seeds realistic, 100% synthetic enterprise content for a fictional company
 * ("Contoso Applied Systems" / "Project Kestrel") so Microsoft Work IQ `retrieve`
 * and `fetch` have rich, distinguishable facts across OneDrive, Exchange, and Teams,
 * including explicit access-boundary controls:
 *   - 2 OneDrive docs shared explicitly with the Entra Agent User (+ Bob)
 *   - 1 OneDrive doc shared with Bob only (NOT the Agent User)
 *   - 1 OneDrive doc kept strictly private to Alice (proves ACL isolation live)
 *   - 3-4 synthetic emails (Alice <-> Bob + optional digest to Agent User mailbox)
 *   - 1 synthetic Teams group chat ("Project Kestrel Core Team") with 3 messages
 *
 * Each step is resilient to fresh-tenant Exchange/OneDrive/Teams warm-up delays
 * and safe to re-run idempotently.
 *
 * Usage:
 *   npm run seed -- --env-file .env.billed --device-code
 *   npm run seed -- --env-file .env.billed --bob-upn bob@contoso.onmicrosoft.com --device-code
 *   printf '%s' "$ALICE_TOKEN" | npm run seed -- --env-file .env.billed --alice-token-stdin
 */

import { mkdirSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import {
  acquireAzCliGraphToken,
  acquireDeviceCodeToken,
  GRAPH_CLI_PUBLIC_CLIENT_ID,
  parseEnvFile,
  resolveTenantIdFromDomain,
} from "./bootstrap-tenant.mjs";

export const SEED_SCENARIO = {
  company: "Contoso Applied Systems",
  project: "Project Kestrel",
  sharedMarker: "KESTREL-SHARED-TEAM-UPDATE",
  privateMarker: "KESTREL-ALICE-PRIVATE-ONLY-7419",
  folderName: "Project-Kestrel",
};

export const SEED_DELEGATED_SCOPES = [
  "https://graph.microsoft.com/User.Read",
  "https://graph.microsoft.com/User.ReadBasic.All",
  "https://graph.microsoft.com/Files.ReadWrite",
  "https://graph.microsoft.com/Mail.Send",
  "https://graph.microsoft.com/Mail.ReadWrite",
  "https://graph.microsoft.com/Chat.Create",
  "https://graph.microsoft.com/Chat.ReadWrite",
  "https://graph.microsoft.com/ChatMessage.Send",
];

/**
 * Returns the 4 synthetic OneDrive markdown documents with explicit ACL targets.
 */
export function buildSyntheticDocuments({ aliceName = "Alice", bobName = "Bob", agentDisplayName = "Shared Memory Agent User" } = {}) {
  return [
    {
      fileName: "Project-Kestrel-Architecture.md",
      shareWithAgent: true,
      shareWithBob: true,
      content: [
        "# Project Kestrel Architecture",
        "",
        `Organization: ${SEED_SCENARIO.company}`,
        `Owners: ${aliceName}, ${bobName}`,
        `Shared with: ${agentDisplayName}`,
        `Marker: ${SEED_SCENARIO.sharedMarker}`,
        "",
        "## Summary & project status updates",
        "Project Kestrel replaces the legacy batch ingestion cron with an event-driven shared-memory pipeline.",
        "",
        "## Confirmed architecture decisions",
        "- Primary deployment region: East US 2 (failover region: Central US).",
        "- Target production cutover date: 2026-03-15.",
        "- Shared-memory retention window: 90 days for team-shared summaries; user-private partitions enforce strict owner OID isolation.",
        "- Background proactive jobs authenticate via a dedicated Entra Agent User for shared team spaces, while user-triggered lookups use delegated tokens.",
        "- Partner integration endpoint: northwind-partner-api v2 webhook bridge.",
        "",
      ].join("\n"),
    },
    {
      fileName: "Q1-Rollout-Decisions.md",
      shareWithAgent: true,
      shareWithBob: true,
      content: [
        "# Project Kestrel — Q1 Rollout Decisions",
        "",
        `Organization: ${SEED_SCENARIO.company}`,
        `Marker: ${SEED_SCENARIO.sharedMarker}`,
        "",
        "## Pilot scope and milestones (project status updates)",
        "- Phase 1 pilot starts with 25 engineers in Contoso Applied Systems.",
        "- Failover recovery SLA target is 15 minutes with zero silent drops.",
        "- Telemetry reconciliation runs every Friday against Microsoft 365 admin center > Copilot > Cost management.",
        "- Monthly proof-of-concept Copilot Credits cap: 5,000 credits.",
        "- Documentation sign-off owner: Bob; production readiness gate: 2026-03-10.",
        "",
      ].join("\n"),
    },
    {
      fileName: "Security-Review-Notes.md",
      shareWithAgent: false,
      shareWithBob: true,
      content: [
        "# Project Kestrel — Security Review Notes",
        "",
        `Organization: ${SEED_SCENARIO.company}`,
        "Audience: Security engineering & project leads (not shared with team agents).",
        "",
        "## Action items",
        "- Rotate the kestrel-token-broker service account signing certificate on 2026-02-20.",
        "- Set Conditional Access sign-in frequency to 30 days on the confidential backend app registration.",
        "- Confirm all refresh tokens stay encrypted at rest with AES-256-GCM and mode 0600.",
        "- Audit delegated vs. Entra Agent User claims in verification logs (verify no raw JWTs are persisted).",
        "",
      ].join("\n"),
    },
    {
      fileName: "Alice-Private-Draft-Budget.md",
      shareWithAgent: false,
      shareWithBob: false,
      content: [
        "# Private Draft — FY27 Headcount & Contingency Budget",
        "",
        `Owner: ${aliceName} (STRICTLY PRIVATE — DO NOT SHARE)`,
        `Canary marker: ${SEED_SCENARIO.privateMarker}`,
        "",
        "## Draft figures for personal review only",
        "- Proposed contingency reserve for Project Kestrel hardware lab: $42,500.",
        "- Draft contractor extension window: 6 weeks post-cutover.",
        "- This document is kept strictly in Alice's personal OneDrive to verify that delegated user queries can retrieve it while an Entra Agent User cannot.",
        "",
      ].join("\n"),
    },
  ];
}

/**
 * Returns synthetic emails covering Project Kestrel decisions, deadlines, and rotation.
 */
export function buildSyntheticEmails({ aliceUpn, bobUpn, agentUserUpn }) {
  const peerRecipient = bobUpn || aliceUpn;
  const emails = [
    {
      key: "architecture-signoff",
      sender: "alice",
      to: [peerRecipient],
      subject: "[Project Kestrel] Architecture sign-off & East US 2 cutover",
      body: [
        "Hi team,",
        "",
        "Quick project status update on Project Kestrel: we signed off on the East US 2 primary region and locked our production cutover date for 2026-03-15.",
        "I uploaded Project-Kestrel-Architecture.md and Q1-Rollout-Decisions.md to OneDrive and shared both with the Shared Memory Agent User so scheduled team sweeps can track decisions.",
        "",
        "Key items to confirm before the March 10 readiness gate:",
        "1. Verify northwind-partner-api v2 webhook replay tests.",
        "2. Confirm our 15-minute failover SLA test passes in staging.",
        "",
        "Thanks,",
        "Alice",
      ].join("\n"),
    },
    {
      key: "service-account-rotation",
      sender: "alice",
      to: [peerRecipient],
      subject: "[Project Kestrel] Action needed: kestrel-token-broker service account rotation",
      body: [
        "Hi Bob,",
        "",
        "Following up on Security-Review-Notes.md: we need to complete the kestrel-token-broker signing certificate rotation by 2026-02-20.",
        "Please update the deployment runbook once the new certificate thumbprint is active in staging, and confirm the 30-day Conditional Access sign-in frequency check.",
        "",
        "Best,",
        "Alice",
      ].join("\n"),
    },
    {
      key: "pilot-cost-management",
      sender: bobUpn ? "bob-if-available" : "alice",
      to: [aliceUpn],
      subject: "Re: [Project Kestrel] Q1 pilot scope & Cost Management cap",
      body: [
        "Confirmed from my side for the Project Kestrel status updates:",
        "- Phase 1 pilot stays capped at 25 engineers in Contoso Applied Systems.",
        "- We set a 5,000 monthly Copilot Credits cap in Microsoft 365 admin center > Copilot > Cost management and will reconcile telemetry every Friday.",
        "- The kestrel-token-broker rotation is scheduled on the February 20 maintenance window.",
        "",
        "Regards,",
        bobUpn ? "Bob" : "Alice",
      ].join("\n"),
    },
  ];

  if (agentUserUpn) {
    emails.push({
      key: "agent-user-digest",
      sender: "alice",
      to: [agentUserUpn],
      subject: "[Project Kestrel] Weekly team digest for Shared Memory Agent",
      body: [
        `Marker: ${SEED_SCENARIO.sharedMarker}`,
        "",
        "Weekly team digest for Project Kestrel status updates:",
        "- Architecture approved: East US 2 primary region, 2026-03-15 target cutover.",
        "- Pilot scope: 25 Contoso Applied Systems engineers, 15-minute failover SLA, weekly Cost Management check.",
        "- Shared documents available in OneDrive: Project-Kestrel-Architecture.md and Q1-Rollout-Decisions.md.",
        "",
      ].join("\n"),
    });
  }

  return emails;
}

/**
 * Returns synthetic Teams chat messages for the Project Kestrel Core Team group chat.
 */
export function buildSyntheticTeamsMessages() {
  return [
    {
      sender: "alice",
      content: `Project Kestrel status update (${SEED_SCENARIO.sharedMarker}): East US 2 is confirmed as our primary region with target cutover on 2026-03-15. Project-Kestrel-Architecture.md and Q1-Rollout-Decisions.md are shared with the team and the Shared Memory Agent User.`,
    },
    {
      sender: "bob-if-available",
      content:
        "Confirmed — kestrel-token-broker signing certificate rotation is booked for 2026-02-20, and the Phase 1 pilot remains scoped to 25 engineers with weekly Cost Management telemetry checks.",
    },
    {
      sender: "alice",
      content:
        "Reminder on boundaries: team-shared rollout decisions belong here and in the shared Project Kestrel folder, while personal draft budgets stay private in personal OneDrive.",
    },
  ];
}

/**
 * Classifies Graph errors so fresh-tenant warm-up delays are clearly distinguished from permission failures.
 */
export function classifySeedError(status, jsonOrText) {
  const raw = typeof jsonOrText === "string" ? jsonOrText : JSON.stringify(jsonOrText ?? "");
  const code =
    typeof jsonOrText === "object" && jsonOrText?.error?.code
      ? String(jsonOrText.error.code)
      : "";
  const message =
    typeof jsonOrText === "object" && jsonOrText?.error?.message
      ? String(jsonOrText.error.message)
      : raw.slice(0, 240);

  const warmingPattern =
    /MailboxNotEnabledForRESTAPI|MySiteNotFound|SpoServiceUnavailable|ProvisioningInProgress|TenantNotProvisioned|UserDoesNotHaveLicense|does not have a valid license|not yet provisioned|ResourceNotFound.*drive/i;

  if (status === 503 || status === 504 || warmingPattern.test(`${code} ${raw}`)) {
    return {
      status: "warming_up",
      httpStatus: status,
      code: code || `http_${status}`,
      detail: `${message} (service may still be provisioning on a fresh tenant; re-run npm run seed in 5-10 minutes)`,
    };
  }
  return {
    status: "error",
    httpStatus: status,
    code: code || `http_${status}`,
    detail: message,
  };
}

async function gFetch(method, urlOrPath, { token, body, contentType = "application/json", graphBaseUrl, fetchImpl }) {
  const base = graphBaseUrl.replace(/\/$/, "");
  const url = urlOrPath.startsWith("http://") || urlOrPath.startsWith("https://")
    ? urlOrPath
    : `${base}/v1.0${urlOrPath}`;

  const headers = { authorization: `Bearer ${token}` };
  let payload;
  if (body !== undefined && body !== null) {
    headers["content-type"] = contentType;
    payload = typeof body === "string" ? body : JSON.stringify(body);
  }

  const res = await fetchImpl(url, { method, headers, body: payload });
  const text = await res.text();
  let json = null;
  try {
    json = text ? JSON.parse(text) : null;
  } catch {
    json = text;
  }
  return { status: res.status, json, ok: res.ok };
}

/**
 * Seeds synthetic OneDrive files, Exchange emails, and a Teams group chat.
 */
export async function seedTenantContent(options) {
  const {
    aliceToken,
    bobToken = null,
    bobUpn: explicitBobUpn = null,
    agentUserUpn = null,
    agentUserObjectId = null,
    skipFiles = false,
    skipEmails = false,
    skipTeams = false,
    graphBaseUrl = "https://graph.microsoft.com",
    fetchImpl = fetch,
    log = console.log,
  } = options;

  if (!aliceToken) throw new Error("aliceToken is required");
  const reqBase = { graphBaseUrl, fetchImpl };

  // Resolve Alice profile via /me
  const meRes = await gFetch("GET", "/me?$select=id,displayName,userPrincipalName", {
    token: aliceToken,
    ...reqBase,
  });
  if (!meRes.ok || !meRes.json?.id) {
    throw new Error(
      `Failed to resolve signed-in user (/v1.0/me): HTTP ${meRes.status} ${JSON.stringify(meRes.json)}`,
    );
  }
  const alice = {
    id: meRes.json.id,
    displayName: meRes.json.displayName ?? "Alice",
    upn: meRes.json.userPrincipalName,
  };
  log(`Seeding as primary user: ${alice.upn} (${alice.id})`);

  // Resolve Bob (explicit --bob-upn, or from bobToken /me, or auto-discover a second user in directory)
  let bob = null;
  if (bobToken) {
    const bobMe = await gFetch("GET", "/me?$select=id,displayName,userPrincipalName", {
      token: bobToken,
      ...reqBase,
    });
    if (bobMe.ok && bobMe.json?.id) {
      bob = {
        id: bobMe.json.id,
        displayName: bobMe.json.displayName ?? "Bob",
        upn: bobMe.json.userPrincipalName,
      };
    }
  }
  if (!bob && explicitBobUpn) {
    const bobRes = await gFetch(
      "GET",
      `/users/${encodeURIComponent(explicitBobUpn)}?$select=id,displayName,userPrincipalName`,
      { token: aliceToken, ...reqBase },
    );
    if (bobRes.ok && bobRes.json?.id) {
      bob = {
        id: bobRes.json.id,
        displayName: bobRes.json.displayName ?? "Bob",
        upn: bobRes.json.userPrincipalName ?? explicitBobUpn,
      };
    } else {
      log(`  note: could not resolve --bob-upn ${explicitBobUpn} (HTTP ${bobRes.status}); continuing without Bob`);
    }
  }
  if (!bob && !explicitBobUpn) {
    const listRes = await gFetch(
      "GET",
      "/users?$top=15&$select=id,displayName,userPrincipalName,userType",
      { token: aliceToken, ...reqBase },
    );
    const candidates = (listRes.json?.value ?? []).filter(
      (u) =>
        u.id &&
        u.id !== alice.id &&
        u.id !== agentUserObjectId &&
        u.userPrincipalName &&
        u.userPrincipalName.toLowerCase() !== (agentUserUpn ?? "").toLowerCase() &&
        u.userType !== "Guest",
    );
    if (candidates[0]) {
      bob = {
        id: candidates[0].id,
        displayName: candidates[0].displayName ?? "Bob",
        upn: candidates[0].userPrincipalName,
      };
      log(`  auto-discovered second user for threads: ${bob.upn}`);
    }
  }

  // Resolve Agent User OID if only UPN was passed (or vice versa)
  let agent = null;
  if (agentUserObjectId || agentUserUpn) {
    const lookupKey = agentUserObjectId ?? encodeURIComponent(agentUserUpn);
    const aRes = await gFetch("GET", `/users/${lookupKey}?$select=id,displayName,userPrincipalName`, {
      token: aliceToken,
      ...reqBase,
    });
    if (aRes.ok && aRes.json?.id) {
      agent = {
        id: aRes.json.id,
        displayName: aRes.json.displayName ?? "Shared Memory Agent User",
        upn: aRes.json.userPrincipalName ?? agentUserUpn,
      };
    } else {
      agent = {
        id: agentUserObjectId ?? null,
        displayName: "Shared Memory Agent User",
        upn: agentUserUpn ?? null,
      };
    }
    log(`  target Entra Agent User: ${agent.upn ?? agent.id}`);
  }

  const manifest = {
    seededAt: new Date().toISOString(),
    scenario: SEED_SCENARIO,
    alice,
    bob,
    agentUser: agent,
    files: [],
    emails: [],
    teams: { status: "skipped", chatId: null, membersIncluded: [], messages: [] },
  };

  // -------------------------------------------------------------------------
  // 1. OneDrive documents + explicit ACL sharing
  // -------------------------------------------------------------------------
  if (!skipFiles) {
    log("\n[1/3] Seeding synthetic OneDrive documents...");
    const docs = buildSyntheticDocuments({
      aliceName: alice.displayName,
      bobName: bob?.displayName ?? "Bob",
      agentDisplayName: agent?.displayName ?? "Shared Memory Agent User",
    });

    for (const doc of docs) {
      const uploadPath = `/me/drive/root:/${SEED_SCENARIO.folderName}/${encodeURIComponent(doc.fileName)}:/content`;
      const upRes = await gFetch("PUT", uploadPath, {
        token: aliceToken,
        body: doc.content,
        contentType: "text/plain",
        ...reqBase,
      });

      if (!upRes.ok || !upRes.json?.id) {
        const err = classifySeedError(upRes.status, upRes.json);
        log(`  [${err.status}] upload ${doc.fileName}: HTTP ${upRes.status} - ${err.detail}`);
        manifest.files.push({
          fileName: doc.fileName,
          status: err.status,
          httpStatus: upRes.status,
          detail: err.detail,
          sharedWith: [],
        });
        continue;
      }

      const item = upRes.json;
      const recipients = [];
      if (doc.shareWithAgent && agent?.upn) recipients.push({ email: agent.upn });
      if (doc.shareWithBob && bob?.upn) recipients.push({ email: bob.upn });

      const shareResults = [];
      if (recipients.length > 0) {
        const invRes = await gFetch("POST", `/me/drive/items/${item.id}/invite`, {
          token: aliceToken,
          body: {
            requireSignIn: true,
            sendInvitation: false,
            roles: ["read"],
            recipients,
            message: `Shared for ${SEED_SCENARIO.project} Work IQ verification.`,
          },
          ...reqBase,
        });
        if (invRes.ok) {
          shareResults.push(...recipients.map((r) => ({ email: r.email, status: "ok" })));
        } else {
          // Retry per-recipient so an unprovisioned Agent User never blocks sharing with Bob.
          for (const rec of recipients) {
            const single = await gFetch("POST", `/me/drive/items/${item.id}/invite`, {
              token: aliceToken,
              body: {
                requireSignIn: true,
                sendInvitation: false,
                roles: ["read"],
                recipients: [rec],
              },
              ...reqBase,
            });
            if (single.ok) {
              shareResults.push({ email: rec.email, status: "ok" });
            } else {
              const err = classifySeedError(single.status, single.json);
              shareResults.push({ email: rec.email, status: err.status, detail: err.detail });
            }
          }
        }
      }

      const aclLabel =
        recipients.length === 0
          ? "PRIVATE to Alice"
          : `shared with ${shareResults.map((s) => `${s.email}(${s.status})`).join(", ")}`;
      log(`  [ok] ${doc.fileName} -> ${aclLabel}`);
      manifest.files.push({
        fileName: doc.fileName,
        status: "ok",
        itemId: item.id,
        ...(item.parentReference?.driveId ? { driveId: item.parentReference.driveId } : {}),
        webUrl: item.webUrl ?? null,
        privateToAlice: !doc.shareWithAgent && !doc.shareWithBob,
        sharedWith: shareResults,
      });
    }
  } else {
    log("\n[1/3] Skipping OneDrive documents (--skip-files).");
  }

  // -------------------------------------------------------------------------
  // 2. Synthetic Exchange emails
  // -------------------------------------------------------------------------
  if (!skipEmails) {
    log("\n[2/3] Seeding synthetic emails...");
    const emails = buildSyntheticEmails({
      aliceUpn: alice.upn,
      bobUpn: bob?.upn ?? null,
      agentUserUpn: agent?.upn ?? null,
    });

    for (const mail of emails) {
      const useBob = mail.sender === "bob-if-available" && Boolean(bobToken);
      const token = useBob ? bobToken : aliceToken;
      const sendRes = await gFetch("POST", "/me/sendMail", {
        token,
        body: {
          message: {
            subject: mail.subject,
            body: { contentType: "Text", content: mail.body },
            toRecipients: mail.to.map((address) => ({ emailAddress: { address } })),
          },
          saveToSentItems: true,
        },
        ...reqBase,
      });

      if (sendRes.ok || sendRes.status === 202) {
        log(`  [ok] sent "${mail.subject}" -> ${mail.to.join(", ")} (as ${useBob ? "Bob" : "Alice"})`);
        manifest.emails.push({
          key: mail.key,
          subject: mail.subject,
          to: mail.to,
          sentAs: useBob ? bob?.upn : alice.upn,
          status: "ok",
          httpStatus: sendRes.status,
        });
      } else {
        const err = classifySeedError(sendRes.status, sendRes.json);
        log(`  [${err.status}] "${mail.subject}": HTTP ${sendRes.status} - ${err.detail}`);
        manifest.emails.push({
          key: mail.key,
          subject: mail.subject,
          to: mail.to,
          status: err.status,
          httpStatus: sendRes.status,
          detail: err.detail,
        });
      }
    }
  } else {
    log("\n[2/3] Skipping emails (--skip-emails).");
  }

  // -------------------------------------------------------------------------
  // 3. Synthetic Teams group chat
  // -------------------------------------------------------------------------
  if (!skipTeams) {
    log("\n[3/3] Seeding synthetic Teams group chat...");
    const buildMember = (userId) => ({
      "@odata.type": "#microsoft.graph.aadUserConversationMember",
      roles: ["owner"],
      "user@odata.bind": `https://graph.microsoft.com/v1.0/users('${userId}')`,
    });

    const desiredMemberIds = [alice.id];
    if (bob?.id && !desiredMemberIds.includes(bob.id)) desiredMemberIds.push(bob.id);
    if (agent?.id && !desiredMemberIds.includes(agent.id)) desiredMemberIds.push(agent.id);

    if (desiredMemberIds.length < 2) {
      log("  [skipped] Teams group chat needs at least 2 members (pass --bob-upn or configure AGENT_USER_OBJECT_ID).");
      manifest.teams = {
        status: "skipped",
        chatId: null,
        membersIncluded: desiredMemberIds,
        detail: "Teams chats require at least 2 participants.",
        messages: [],
      };
    } else {
      const targetTopic = `${SEED_SCENARIO.project} Core Team`;
      let existingChat = null;
      const listChatsRes = await gFetch("GET", "/me/chats?$filter=chatType eq 'group'&$top=50", {
        token: aliceToken,
        ...reqBase,
      });
      if (listChatsRes.ok && Array.isArray(listChatsRes.json?.value)) {
        existingChat =
          listChatsRes.json.value.find(
            (c) => c.chatType === "group" && c.topic === targetTopic && c.id,
          ) ?? null;
      }

      let chatId = existingChat?.id ?? null;
      let reusedChat = Boolean(chatId);
      let membersIncluded = [...desiredMemberIds];

      if (reusedChat) {
        log(`  [ok] reusing existing Teams group chat "${targetTopic}" (${chatId})`);
        const membersRes = await gFetch("GET", `/chats/${encodeURIComponent(chatId)}/members`, {
          token: aliceToken,
          ...reqBase,
        });
        if (membersRes.ok && Array.isArray(membersRes.json?.value)) {
          const memberIds = membersRes.json.value.map((m) => m.userId).filter(Boolean);
          if (memberIds.length > 0) membersIncluded = memberIds;
        }
      } else {
        let chatRes = await gFetch("POST", "/chats", {
          token: aliceToken,
          body: {
            chatType: "group",
            topic: targetTopic,
            members: desiredMemberIds.map(buildMember),
          },
          ...reqBase,
        });

        // If Teams rejects adding the Agent User to the group chat, retry with Alice + Bob cleanly.
        if (!chatRes.ok && agent?.id && bob?.id && desiredMemberIds.includes(agent.id)) {
          const agentErr = classifySeedError(chatRes.status, chatRes.json);
          log(
            `  note: creating group chat with Agent User returned HTTP ${chatRes.status} (${agentErr.detail}); retrying with Alice + Bob...`,
          );
          membersIncluded = [alice.id, bob.id];
          chatRes = await gFetch("POST", "/chats", {
            token: aliceToken,
            body: {
              chatType: "group",
              topic: targetTopic,
              members: membersIncluded.map(buildMember),
            },
            ...reqBase,
          });
        }

        if (!chatRes.ok || !chatRes.json?.id) {
          const err = classifySeedError(chatRes.status, chatRes.json);
          log(`  [${err.status}] create Teams chat: HTTP ${chatRes.status} - ${err.detail}`);
          manifest.teams = {
            status: err.status,
            httpStatus: chatRes.status,
            chatId: null,
            membersIncluded,
            detail: err.detail,
            messages: [],
          };
        } else {
          chatId = chatRes.json.id;
          log(`  [ok] created Teams group chat "${targetTopic}" (${chatId})`);
        }
      }

      if (chatId) {
        let existingUserMessages = [];
        if (reusedChat) {
          const existingMsgRes = await gFetch(
            "GET",
            `/chats/${encodeURIComponent(chatId)}/messages?$top=20`,
            { token: aliceToken, ...reqBase },
          );
          if (existingMsgRes.ok && Array.isArray(existingMsgRes.json?.value)) {
            existingUserMessages = existingMsgRes.json.value.filter(
              (m) => m.messageType === "message" || Boolean(m.body?.content?.trim()),
            );
          }
        }

        if (reusedChat && existingUserMessages.length > 0) {
          log(`  reused chat already has ${existingUserMessages.length} message(s); skipping duplicate posts`);
          manifest.teams = {
            status: "ok",
            reused: true,
            chatId,
            membersIncluded,
            agentUserIncluded: Boolean(agent?.id && membersIncluded.includes(agent.id)),
            messages: existingUserMessages.map((m) => ({
              status: "reused",
              messageId: m.id ?? null,
            })),
          };
        } else {
          const msgDefs = buildSyntheticTeamsMessages();
          const posted = [];
          for (const msg of msgDefs) {
            const useBob =
              msg.sender === "bob-if-available" && Boolean(bobToken) && membersIncluded.includes(bob?.id);
            const token = useBob ? bobToken : aliceToken;
            const postRes = await gFetch("POST", `/chats/${encodeURIComponent(chatId)}/messages`, {
              token,
              body: { body: { content: msg.content } },
              ...reqBase,
            });
            if (postRes.ok) {
              posted.push({
                status: "ok",
                messageId: postRes.json?.id ?? null,
                sentAs: useBob ? bob?.upn : alice.upn,
              });
            } else {
              const err = classifySeedError(postRes.status, postRes.json);
              posted.push({ status: err.status, httpStatus: postRes.status, detail: err.detail });
            }
          }
          const okCount = posted.filter((m) => m.status === "ok").length;
          log(`  posted ${okCount}/${posted.length} Teams messages`);
          manifest.teams = {
            status: okCount === posted.length ? "ok" : okCount > 0 ? "partial" : "error",
            ...(reusedChat ? { reused: true } : {}),
            chatId,
            membersIncluded,
            agentUserIncluded: Boolean(agent?.id && membersIncluded.includes(agent.id)),
            messages: posted,
          };
        }
      }
    }
  } else {
    log("\n[3/3] Skipping Teams chat (--skip-teams).");
  }

  return manifest;
}

function readStdin() {
  return new Promise((resolve, reject) => {
    let data = "";
    process.stdin.setEncoding("utf8");
    process.stdin.on("data", (chunk) => {
      data += chunk;
    });
    process.stdin.on("end", () => resolve(data.trim()));
    process.stdin.on("error", reject);
  });
}

function printUsage() {
  console.log(`Usage: node scripts/seed-content.mjs [options]

Options:
  --env-file <path>          Load TENANT_ID, AGENT_USER_UPN, AGENT_USER_OBJECT_ID from env file (default: .env)
  --tenant-id <guid>         Microsoft Entra tenant ID (overrides env file)
  --domain <domain>          Tenant domain (used to resolve tenant ID if --tenant-id omitted)
  --bob-upn <upn>            Second user UPN for emails, sharing, and Teams chat (auto-discovered if omitted)
  --agent-user-upn <upn>     Entra Agent User UPN (defaults to AGENT_USER_UPN from env file)
  --agent-user-oid <guid>    Entra Agent User object ID (defaults to AGENT_USER_OBJECT_ID from env file)
  --alice-token-stdin        Read primary user's delegated Graph access token from stdin
  --device-code              Sign in interactively via Device Code flow as primary user
  --device-client-id <guid>  Override public client ID for --device-code
  --skip-files               Skip OneDrive document upload and sharing
  --skip-emails              Skip Exchange email seeding
  --skip-teams               Skip Teams group chat seeding
  --out <path>               Write non-secret seed manifest JSON (default: data/seed-manifest.json)
  --help                     Show this help text

Environment variables:
  ALICE_GRAPH_TOKEN          Primary user delegated Graph token (alternative to --alice-token-stdin / --device-code)
  BOB_GRAPH_TOKEN            Optional second user delegated Graph token so Bob authors replies directly
`);
}

async function runCli() {
  const argv = process.argv.slice(2);
  if (argv.includes("--help") || argv.includes("-h")) {
    printUsage();
    return;
  }
  const opt = (flag, fallback = null) => {
    const idx = argv.indexOf(`--${flag}`);
    return idx >= 0 && argv[idx + 1] && !argv[idx + 1].startsWith("--") ? argv[idx + 1] : fallback;
  };
  const has = (flag) => argv.includes(`--${flag}`);

  const envFilePath = opt("env-file", path.resolve(process.cwd(), ".env"));
  const envFromFile = parseEnvFile(envFilePath);

  let tenantId = opt("tenant-id", process.env.TENANT_ID || envFromFile.TENANT_ID || null);
  const domain = opt("domain", null);
  if (!tenantId && domain) {
    tenantId = await resolveTenantIdFromDomain(domain);
  }

  let aliceToken = null;
  if (has("alice-token-stdin")) {
    aliceToken = await readStdin();
  } else if (process.env.ALICE_GRAPH_TOKEN?.trim()) {
    aliceToken = process.env.ALICE_GRAPH_TOKEN.trim();
  } else if (has("device-code")) {
    if (!tenantId) {
      throw new Error("--device-code requires --tenant-id <guid>, --domain <domain>, or TENANT_ID in --env-file");
    }
    aliceToken = await acquireDeviceCodeToken({
      tenantId,
      clientId: opt("device-client-id", GRAPH_CLI_PUBLIC_CLIENT_ID),
      scopes: SEED_DELEGATED_SCOPES,
    });
  } else {
    aliceToken = acquireAzCliGraphToken(tenantId);
  }

  const bobToken = process.env.BOB_GRAPH_TOKEN?.trim() || null;
  const manifest = await seedTenantContent({
    aliceToken,
    bobToken,
    bobUpn: opt("bob-upn", null),
    agentUserUpn: opt("agent-user-upn", process.env.AGENT_USER_UPN || envFromFile.AGENT_USER_UPN || null),
    agentUserObjectId: opt(
      "agent-user-oid",
      process.env.AGENT_USER_OBJECT_ID || envFromFile.AGENT_USER_OBJECT_ID || null,
    ),
    skipFiles: has("skip-files"),
    skipEmails: has("skip-emails"),
    skipTeams: has("skip-teams"),
  });

  const outPath = opt("out", "data/seed-manifest.json");
  if (outPath) {
    const dir = path.dirname(outPath);
    if (dir && dir !== ".") mkdirSync(dir, { recursive: true });
    writeFileSync(outPath, JSON.stringify(manifest, null, 2), { encoding: "utf8", mode: 0o600 });
    console.log(`\nSaved seed manifest to ${outPath}`);
  }

  const warming = [
    ...manifest.files.filter((f) => f.status === "warming_up"),
    ...manifest.emails.filter((e) => e.status === "warming_up"),
    ...(manifest.teams.status === "warming_up" ? [manifest.teams] : []),
  ];
  if (warming.length > 0) {
    console.log(
      `\nNote: ${warming.length} item(s) reported fresh-tenant provisioning warm-up. Wait 5-10 minutes and re-run \`npm run seed\`.`,
    );
  } else {
    console.log(
      `\nSeed complete. Allow 2-5 minutes for M365 Search indexing, then test Work IQ with query "Project Kestrel" and verify ACL isolation with "${SEED_SCENARIO.privateMarker}".`,
    );
  }
}

if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))) {
  runCli().catch((err) => {
    console.error("Seed failed:", err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
