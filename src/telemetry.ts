import { appendFileSync, existsSync, mkdirSync, readFileSync } from "node:fs";
import path from "node:path";

export type TelemetryMode =
  | "workiq-delegated"
  | "workiq-refresh"
  | "workiq-agent-user"
  | "workiq-app-only"
  | "graph-copilot";

export interface TelemetryEntry {
  timestamp: string;
  userOid: string;
  mode: TelemetryMode;
  tool: string;
  latencyMs: number;
  httpStatus: number;
  isError: boolean;
  errorCode?: string;
  estimatedCopilotCredits: number;
  estimatedUsd: number;
}

/**
 * Pay-as-you-go rate published in Microsoft's Copilot Credits guide (December 2026):
 * $0.01 per Copilot Credit.
 */
export const USD_PER_COPILOT_CREDIT = 0.01;

/**
 * Estimated Copilot Credits per call when a billable call succeeds.
 * - Free metadata/protocol calls and Microsoft Graph Copilot APIs (for Copilot-licensed users): 0.
 * - Tool API entity calls (fetch, fetch_blob, writes): 0.1 credits (published rate).
 * - Variable reasoning/search tools (retrieve, ask): conservative midpoint estimate
 *   for planning only; reconcile actual spend against Microsoft 365 admin center > Copilot > Cost management.
 */
const FREE_TOOLS = new Set([
  "initialize",
  "notifications/initialized",
  "tools/list",
  "list_agents",
  "search_paths",
  "get_schema",
]);

const ENTITY_TOOLS = new Set([
  "fetch",
  "fetch_blob",
  "create_entity",
  "update_entity",
  "delete_entity",
  "do_action",
  "call_function",
]);

export function estimateCopilotCredits(
  mode: TelemetryMode,
  tool: string,
  httpStatus: number,
  isError: boolean,
): number {
  if (mode === "graph-copilot") return 0;
  if (isError || httpStatus < 200 || httpStatus >= 300) return 0;
  if (FREE_TOOLS.has(tool)) return 0;
  if (ENTITY_TOOLS.has(tool)) return 0.1;
  if (tool === "retrieve") return 1.0;
  if (tool === "ask") return 20.0;
  return 0.1;
}

export class TelemetryLedger {
  readonly filePath: string;

  constructor(filePath = "data/telemetry.jsonl") {
    this.filePath = filePath;
  }

  record(input: Omit<TelemetryEntry, "timestamp" | "estimatedCopilotCredits" | "estimatedUsd"> & {
    timestamp?: string;
    estimatedCopilotCredits?: number;
  }): TelemetryEntry {
    const credits =
      input.estimatedCopilotCredits ??
      estimateCopilotCredits(input.mode, input.tool, input.httpStatus, input.isError);
    const entry: TelemetryEntry = {
      timestamp: input.timestamp ?? new Date().toISOString(),
      userOid: input.userOid,
      mode: input.mode,
      tool: input.tool,
      latencyMs: Math.max(0, Math.round(input.latencyMs)),
      httpStatus: input.httpStatus,
      isError: input.isError,
      ...(input.errorCode ? { errorCode: input.errorCode } : {}),
      estimatedCopilotCredits: round4(credits),
      estimatedUsd: round4(credits * USD_PER_COPILOT_CREDIT),
    };

    const dir = path.dirname(this.filePath);
    if (dir && dir !== ".") mkdirSync(dir, { recursive: true });
    appendFileSync(this.filePath, `${JSON.stringify(entry)}\n`, { encoding: "utf8", mode: 0o600 });
    return entry;
  }

  readAll(): TelemetryEntry[] {
    if (!existsSync(this.filePath)) return [];
    const content = readFileSync(this.filePath, "utf8");
    const entries: TelemetryEntry[] = [];
    for (const line of content.split(/\r?\n/)) {
      const trimmed = line.trim();
      if (!trimmed) continue;
      try {
        entries.push(JSON.parse(trimmed) as TelemetryEntry);
      } catch {
        // Skip partial trailing lines if a previous run exited mid-write.
      }
    }
    return entries;
  }
}

export interface BucketSummary {
  calls: number;
  errors: number;
  avgLatencyMs: number;
  estimatedCopilotCredits: number;
  estimatedUsd: number;
}

export interface TelemetrySummary {
  totalCalls: number;
  totalErrors: number;
  totalEstimatedCopilotCredits: number;
  totalEstimatedUsd: number;
  byUserOid: Record<string, BucketSummary>;
  byMode: Record<string, BucketSummary>;
  byTool: Record<string, BucketSummary>;
}

interface MutableBucket {
  calls: number;
  errors: number;
  latencySum: number;
  credits: number;
}

function addToBucket(map: Map<string, MutableBucket>, key: string, e: TelemetryEntry): void {
  const b = map.get(key) ?? { calls: 0, errors: 0, latencySum: 0, credits: 0 };
  b.calls += 1;
  if (e.isError) b.errors += 1;
  b.latencySum += e.latencyMs;
  b.credits += e.estimatedCopilotCredits;
  map.set(key, b);
}

function finalizeBuckets(map: Map<string, MutableBucket>): Record<string, BucketSummary> {
  const out: Record<string, BucketSummary> = {};
  for (const [k, v] of [...map.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    out[k] = {
      calls: v.calls,
      errors: v.errors,
      avgLatencyMs: v.calls > 0 ? Math.round(v.latencySum / v.calls) : 0,
      estimatedCopilotCredits: round4(v.credits),
      estimatedUsd: round4(v.credits * USD_PER_COPILOT_CREDIT),
    };
  }
  return out;
}

export function summarizeTelemetry(entries: TelemetryEntry[]): TelemetrySummary {
  const byUser = new Map<string, MutableBucket>();
  const byMode = new Map<string, MutableBucket>();
  const byTool = new Map<string, MutableBucket>();
  let totalErrors = 0;
  let totalCredits = 0;

  for (const e of entries) {
    if (e.isError) totalErrors += 1;
    totalCredits += e.estimatedCopilotCredits;
    addToBucket(byUser, e.userOid || "unknown", e);
    addToBucket(byMode, e.mode, e);
    addToBucket(byTool, e.tool, e);
  }

  return {
    totalCalls: entries.length,
    totalErrors,
    totalEstimatedCopilotCredits: round4(totalCredits),
    totalEstimatedUsd: round4(totalCredits * USD_PER_COPILOT_CREDIT),
    byUserOid: finalizeBuckets(byUser),
    byMode: finalizeBuckets(byMode),
    byTool: finalizeBuckets(byTool),
  };
}

export function formatTelemetryReport(summary: TelemetrySummary): string {
  const lines: string[] = [];
  lines.push("Work IQ & Graph Copilot Telemetry Summary");
  lines.push("=========================================");
  lines.push(
    `Total calls: ${summary.totalCalls} | Errors: ${summary.totalErrors} | Est. Copilot Credits: ${summary.totalEstimatedCopilotCredits.toFixed(2)} | Est. USD (@ $0.01/credit): $${summary.totalEstimatedUsd.toFixed(4)}`,
  );
  lines.push("");

  const renderSection = (title: string, buckets: Record<string, BucketSummary>) => {
    lines.push(title);
    lines.push("-".repeat(title.length));
    const keys = Object.keys(buckets);
    if (keys.length === 0) {
      lines.push("  (no entries)");
      lines.push("");
      return;
    }
    for (const k of keys) {
      const b = buckets[k];
      lines.push(
        `  ${k.padEnd(38)} calls=${String(b.calls).padStart(3)}  err=${String(b.errors).padStart(2)}  avgMs=${String(b.avgLatencyMs).padStart(5)}  credits=${b.estimatedCopilotCredits.toFixed(2).padStart(6)}  usd=$${b.estimatedUsd.toFixed(4)}`,
      );
    }
    lines.push("");
  };

  renderSection("By User OID", summary.byUserOid);
  renderSection("By Mode", summary.byMode);
  renderSection("By Tool", summary.byTool);
  lines.push(
    "Note: Credit figures are estimates (0.1/tool call; 1.0/retrieve; 20.0/ask; 0 for metadata & Graph Copilot). Reconcile actual spend in Microsoft 365 admin center > Copilot > Cost management.",
  );
  return lines.join("\n");
}

function round4(n: number): number {
  return Math.round(n * 10_000) / 10_000;
}
