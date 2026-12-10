#!/usr/bin/env node
/**
 * End-to-end live demo of the shared-memory background worker:
 *   1. Retain a note mentioning missing Microsoft 365 context
 *   2. Unattended BackgroundEnricher redeems stored refresh token -> calls Work IQ retrieve/fetch
 *      (optionally falling back to Graph Copilot Retrieval with --allow-graph-fallback)
 *   3. Runs ScheduledSweepRunner (Entra Agent User team-shared slot + per-user fan-out)
 *   4. Verifies strict ownerOid partition isolation on recall
 *   5. Prints telemetry & estimated Copilot Credits report
 *
 * Usage:
 *   npm run demo
 *   npm run demo -- --env-file .env.billed
 *   npm run demo -- --allow-graph-fallback
 */

import path from "node:path";
import { EncryptedTokenVault } from "../dist/src/auth.js";
import { loadConfig, loadDotEnv } from "../dist/src/config.js";
import {
  BackgroundEnricher,
  JsonFactStore,
  ScheduledSweepRunner,
  SharedMemoryMcpFrontDoor,
} from "../dist/src/memory-worker.js";
import { formatTelemetryReport, summarizeTelemetry, TelemetryLedger } from "../dist/src/telemetry.js";

const argv = process.argv.slice(2);
const opt = (flag, fallback) => {
  const idx = argv.indexOf(`--${flag}`);
  return idx >= 0 && argv[idx + 1] ? argv[idx + 1] : fallback;
};
const envFile = opt("env-file", path.resolve(process.cwd(), ".env"));
const query = opt("query", "Project Kestrel status updates");
const allowGraphFallback = argv.includes("--allow-graph-fallback");

loadDotEnv(envFile);
const cfg = loadConfig(process.env);
if (!cfg.tenantId || !cfg.clientId || !cfg.vaultEncryptionKey) {
  console.error("Missing TENANT_ID, CLIENT_ID, or VAULT_ENCRYPTION_KEY.");
  process.exit(1);
}

const vault = new EncryptedTokenVault(cfg.vaultPath, cfg.vaultEncryptionKey);
const ownerOid = (process.env.TEST_USER_OID ?? "").trim() || vault.listOids()[0];
if (!ownerOid) {
  console.error("No enrolled user in vault. Run `npm run enroll` first.");
  process.exit(1);
}

const factStore = new JsonFactStore(cfg.factStorePath);
const telemetry = new TelemetryLedger(cfg.telemetryPath);
const enricher = new BackgroundEnricher({
  tenantId: cfg.tenantId,
  clientId: cfg.clientId,
  clientSecret: cfg.clientSecret,
  workiqEndpoint: cfg.workiqMcpEndpoint,
  vault,
  factStore,
  telemetry,
  fallbackToGraphCopilot: allowGraphFallback,
});
const frontDoor = new SharedMemoryMcpFrontDoor({ factStore, enricher });
const sweeper = new ScheduledSweepRunner({
  vault,
  enricher,
  factStore,
  telemetry,
  workiqEndpoint: cfg.workiqMcpEndpoint,
});

console.log("=== Step 1: Retain note with missing M365 context (unattended background enrich) ===");
const retainResult = await frontDoor.retain({
  ownerOid,
  text: `Need to check email and recent project files for ${query} before tomorrow's review.`,
  awaitEnrichment: true,
});
console.log(
  JSON.stringify(
    {
      noteId: retainResult.note.id,
      enrichmentTriggered: retainResult.enrichmentTriggered,
      mode: retainResult.enrichment?.mode,
      storedFactCount: retainResult.enrichment?.storedFacts.length ?? 0,
      workiqError: retainResult.enrichment?.workiqError ?? null,
    },
    null,
    2,
  ),
);

console.log("\n=== Step 2: Scheduled sweep (Agent User team-shared slot + per-user fan-out) ===");
const sweep = await sweeper.runFullSweep({
  userQuery: query,
  teamQuery: query,
  agentUser: cfg.agentUser,
});
console.log(
  JSON.stringify(
    {
      perUser: sweep.perUser.map((u) => ({
        ownerOid: u.ownerOid,
        partition: u.partition,
        mode: u.mode,
        storedFactCount: u.storedFacts.length,
        workiqError: u.workiqError ?? null,
      })),
      teamShared: sweep.teamShared,
    },
    null,
    2,
  ),
);

console.log("\n=== Step 3: Recall isolation check ===");
const ownerFacts = frontDoor.recall({ requesterOid: ownerOid, includeTeamPartitions: true, limit: 10 });
const otherUserFacts = frontDoor.recall({
  requesterOid: "00000000-0000-0000-0000-000000000000",
  includeTeamPartitions: false,
  limit: 10,
});
console.log(
  JSON.stringify(
    {
      ownerOid,
      ownerVisibleCount: ownerFacts.length,
      otherUserPrivateVisibleCount: otherUserFacts.length,
      sampleTaggedFact: ownerFacts[0]
        ? {
            id: ownerFacts[0].id,
            ownerOid: ownerFacts[0].ownerOid,
            partition: ownerFacts[0].partition,
            sourceType: ownerFacts[0].sourceType,
            sourceId: ownerFacts[0].sourceId,
            retrievedAt: ownerFacts[0].retrievedAt,
          }
        : null,
    },
    null,
    2,
  ),
);

console.log("\n=== Step 4: Telemetry & estimated spend report ===");
console.log(formatTelemetryReport(summarizeTelemetry(telemetry.readAll())));
