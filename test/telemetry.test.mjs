import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import { appendFileSync, mkdirSync, rmSync } from "node:fs";
import path from "node:path";
import {
  estimateCopilotCredits,
  formatTelemetryReport,
  summarizeTelemetry,
  TelemetryLedger,
} from "../dist/src/telemetry.js";

const BASE_DIR = path.resolve(process.cwd(), "data", `.test-telemetry-${process.pid}`);

test.after(() => {
  rmSync(BASE_DIR, { recursive: true, force: true });
});

test("GivenToolModesAndStatuses_WhenEstimated_estimateCopilotCredits_AppliesPublishedRatesAndZeroesErrors", () => {
  assert.equal(estimateCopilotCredits("workiq-refresh", "initialize", 200, false), 0);
  assert.equal(estimateCopilotCredits("workiq-refresh", "tools/list", 200, false), 0);
  assert.equal(estimateCopilotCredits("workiq-refresh", "fetch", 200, false), 0.1);
  assert.equal(estimateCopilotCredits("workiq-refresh", "retrieve", 200, false), 1.0);
  assert.equal(estimateCopilotCredits("workiq-refresh", "ask", 200, false), 20.0);
  assert.equal(estimateCopilotCredits("workiq-refresh", "retrieve", 200, true), 0);
  assert.equal(estimateCopilotCredits("workiq-refresh", "ask", 403, true), 0);
  assert.equal(estimateCopilotCredits("graph-copilot", "copilot/chat", 200, false), 0);
});

test("GivenMultiUserLedger_WhenSummarized_summarizeTelemetry_AggregatesByUserModeAndTool", () => {
  mkdirSync(BASE_DIR, { recursive: true });
  const filePath = path.join(BASE_DIR, `ledger-${crypto.randomBytes(4).toString("hex")}.jsonl`);
  const ledger = new TelemetryLedger(filePath);

  ledger.record({ userOid: "oid-a", mode: "workiq-refresh", tool: "retrieve", latencyMs: 400, httpStatus: 200, isError: false });
  ledger.record({ userOid: "oid-a", mode: "workiq-refresh", tool: "fetch", latencyMs: 200, httpStatus: 200, isError: false });
  ledger.record({ userOid: "oid-b", mode: "workiq-refresh", tool: "retrieve", latencyMs: 500, httpStatus: 200, isError: true, errorCode: "NoPolicy" });
  ledger.record({ userOid: "oid-b", mode: "graph-copilot", tool: "copilot/retrieval", latencyMs: 300, httpStatus: 200, isError: false });

  // Append a corrupted trailing line to verify reader resilience.
  appendFileSync(filePath, "{partial json\n", "utf8");

  const entries = ledger.readAll();
  assert.equal(entries.length, 4);

  const summary = summarizeTelemetry(entries);
  assert.equal(summary.totalCalls, 4);
  assert.equal(summary.totalErrors, 1);
  assert.equal(summary.totalEstimatedCopilotCredits, 1.1);
  assert.equal(summary.totalEstimatedUsd, 0.011);
  assert.equal(summary.byUserOid["oid-a"].avgLatencyMs, 300);
  assert.equal(summary.byUserOid["oid-b"].errors, 1);

  const text = formatTelemetryReport(summary);
  assert.ok(text.includes("oid-a"));
  assert.ok(text.includes("oid-b"));
  assert.ok(text.includes("1.10"));
});
