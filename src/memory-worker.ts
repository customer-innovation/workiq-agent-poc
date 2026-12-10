import crypto from "node:crypto";
import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";
import {
  acquireAgentUserToken,
  acquireTokenSilent,
  EncryptedTokenVault,
  ReenrollmentRequiredError,
} from "./auth.js";
import {
  AgentUserConfig,
  GRAPH_COPILOT_SILENT_SCOPES,
  loadConfig,
  loadDotEnv,
  resolveEnvFileArg,
  WORKIQ_SILENT_SCOPES,
} from "./config.js";
import { TelemetryLedger } from "./telemetry.js";
import { GraphCopilotClient, MCP_PROTOCOL_VERSION, McpToolCallResult, WorkIqMcpClient } from "./workiq-client.js";

export interface StoredFact {
  id: string;
  ownerOid: string;
  partition: string;
  sourceType: "note" | "workiq-retrieve" | "workiq-fetch" | "graph-copilot";
  sourceId: string;
  sourceUrl?: string;
  content: string;
  enrichedFrom?: string;
  retrievedAt: string;
  createdAt: string;
}

/**
 * Atomic JSON-backed fact store modeling a shared-memory backend's facts table.
 * Every fact carries { ownerOid, sourceId, retrievedAt } plus a partition key
 * ("user:<oid>" or "team:<agentUserOid>") so access boundaries stay explicit.
 */
export class JsonFactStore {
  readonly filePath: string;

  constructor(filePath = "data/facts.json") {
    this.filePath = filePath;
  }

  private readAll(): StoredFact[] {
    if (!existsSync(this.filePath)) return [];
    const raw = readFileSync(this.filePath, "utf8");
    const parsed = JSON.parse(raw) as unknown;
    return Array.isArray(parsed) ? (parsed as StoredFact[]) : [];
  }

  private writeAll(facts: StoredFact[]): void {
    const dir = path.dirname(this.filePath);
    if (dir && dir !== ".") mkdirSync(dir, { recursive: true });
    const tmp = `${this.filePath}.tmp.${process.pid}.${crypto.randomBytes(4).toString("hex")}`;
    writeFileSync(tmp, JSON.stringify(facts, null, 2), { encoding: "utf8", mode: 0o600 });
    renameSync(tmp, this.filePath);
  }

  add(input: Omit<StoredFact, "id" | "createdAt"> & { id?: string; createdAt?: string }): StoredFact {
    const facts = this.readAll();
    const fact: StoredFact = {
      ...input,
      id: input.id ?? `fact_${crypto.randomUUID()}`,
      createdAt: input.createdAt ?? new Date().toISOString(),
    };
    facts.push(fact);
    this.writeAll(facts);
    return fact;
  }

  /**
   * Returns only facts belonging to requesterOid, plus optional team-shared partitions.
   * Never leaks another user's private partition.
   */
  recall(params: {
    requesterOid: string;
    query?: string;
    includeTeamPartitions?: boolean;
    limit?: number;
  }): StoredFact[] {
    const tokens = (params.query ?? "")
      .toLowerCase()
      .split(/\s+/)
      .filter((t) => t.length >= 2);
    const visible = this.readAll().filter((f) => {
      if (f.ownerOid === params.requesterOid) return true;
      if (params.includeTeamPartitions && f.partition.startsWith("team:")) return true;
      return false;
    });
    const matched =
      tokens.length === 0
        ? visible
        : visible.filter((f) => {
            const hay = `${f.content} ${f.sourceId} ${f.sourceUrl ?? ""}`.toLowerCase();
            return tokens.some((t) => hay.includes(t));
          });
    return matched.slice(-(params.limit ?? 20)).reverse();
  }

  listByOwner(ownerOid: string): StoredFact[] {
    return this.readAll().filter((f) => f.ownerOid === ownerOid);
  }

  deleteByOwner(ownerOid: string): number {
    const facts = this.readAll();
    const kept = facts.filter((f) => f.ownerOid !== ownerOid);
    const removed = facts.length - kept.length;
    if (removed > 0) this.writeAll(kept);
    return removed;
  }
}

const CONTEXT_GAP_PATTERNS: RegExp[] = [
  /\b(email|mail|inbox|thread|outlook)\b/i,
  /\b(meeting|call|transcript|recap|calendar|invite)\b/i,
  /\b(teams|chat|channel|message)\b/i,
  /\b(sharepoint|onedrive|deck|slides|document|doc|spreadsheet|file)\b/i,
  /\b(check|find|look up|missing context|follow[- ]?up|what did .* say)\b/i,
];

/**
 * Heuristic check for whether a retained note references external Microsoft 365
 * context that the background enricher should gather via Work IQ.
 */
export function detectMissingM365Context(noteText: string): { needsEnrichment: boolean; query: string } {
  const trimmed = noteText.trim();
  if (!trimmed) return { needsEnrichment: false, query: "" };
  const needsEnrichment = CONTEXT_GAP_PATTERNS.some((re) => re.test(trimmed));
  return {
    needsEnrichment,
    query: trimmed.slice(0, 240),
  };
}

export interface EnrichedItem {
  sourceType: "workiq-retrieve" | "workiq-fetch" | "graph-copilot";
  sourceId: string;
  sourceUrl?: string;
  content: string;
  entityUrl?: string;
}

/**
 * Extracts normalized items from a Work IQ MCP retrieve/fetch tool result.
 */
export function extractItemsFromWorkIqResult(
  tool: "workiq-retrieve" | "workiq-fetch",
  result: McpToolCallResult | undefined,
): EnrichedItem[] {
  if (!result || result.isError) return [];
  const items: EnrichedItem[] = [];
  const sc = result.structuredContent as Record<string, unknown> | undefined;
  const retrievalEnvelope = sc?.["application/vnd.ms-workiq.retrieval"] as
    | Record<string, unknown>
    | undefined;
  const candidateArrays = [
    retrievalEnvelope?.results,
    sc?.results,
    sc?.items,
    sc?.hits,
    sc?.entities,
    sc?.value,
  ];
  for (const arr of candidateArrays) {
    if (!Array.isArray(arr) || arr.length === 0) continue;
    for (let i = 0; i < arr.length; i++) {
      const rawRec = arr[i];
      if (!rawRec || typeof rawRec !== "object" || Array.isArray(rawRec)) continue;
      const rec = rawRec as Record<string, unknown>;
      const sourceId = String(
        rec.resourceId ?? rec.id ?? rec.entityId ?? rec.url ?? rec.webUrl ?? rec.entityUrl ?? `${tool}-${i}`,
      );
      const sourceUrl =
        typeof rec.webUrl === "string"
          ? rec.webUrl
          : typeof rec.url === "string"
            ? rec.url
            : undefined;
      const entityUrl = typeof rec.entityUrl === "string" ? rec.entityUrl : undefined;
      const content = String(
        rec.markdown ??
          rec.snippet ??
          rec.summary ??
          rec.bodyPreview ??
          rec.text ??
          rec.title ??
          rec.subject ??
          JSON.stringify(rec),
      );
      items.push({ sourceType: tool, sourceId, sourceUrl, entityUrl, content });
    }
    if (items.length > 0) break;
  }

  if (items.length === 0) {
    for (let i = 0; i < result.content.length; i++) {
      const c = result.content[i];
      if (c.type === "text" && c.text?.trim()) {
        items.push({
          sourceType: tool,
          sourceId: String(result._meta?.requestId ?? `${tool}-text-${i}`),
          content: c.text.trim(),
        });
      }
    }
  }
  return items;
}

export interface EnricherOptions {
  tenantId: string;
  clientId: string;
  clientSecret?: string;
  workiqEndpoint?: string;
  vault: EncryptedTokenVault;
  factStore: JsonFactStore;
  telemetry: TelemetryLedger;
  /**
   * Optional fallback to Microsoft Graph Copilot Retrieval API when Work IQ returns
   * a billing/policy refusal (useful while testing in a non-billed tenant).
   */
  fallbackToGraphCopilot?: boolean;
  loginBaseUrl?: string;
  graphBaseUrl?: string;
  fetchImpl?: typeof fetch;
}

export interface EnrichmentOutcome {
  ownerOid: string;
  partition: string;
  mode: "workiq-refresh" | "workiq-agent-user" | "graph-copilot";
  query: string;
  storedFacts: StoredFact[];
  workiqError?: string;
  reenrollmentRequired?: boolean;
}

/**
 * Background enricher that runs with no human user present.
 */
export class BackgroundEnricher {
  private readonly opts: EnricherOptions;

  constructor(options: EnricherOptions) {
    this.opts = options;
  }

  async enrichForUser(params: {
    ownerOid: string;
    query: string;
    enrichedFromFactId?: string;
    fetchEntityDetails?: boolean;
    maxResults?: number;
  }): Promise<EnrichmentOutcome> {
    const partition = `user:${params.ownerOid}`;
    let token;
    try {
      token = await acquireTokenSilent({
        tenantId: this.opts.tenantId,
        clientId: this.opts.clientId,
        clientSecret: this.opts.clientSecret,
        vault: this.opts.vault,
        oid: params.ownerOid,
        scopes: WORKIQ_SILENT_SCOPES,
        loginBaseUrl: this.opts.loginBaseUrl,
        fetchImpl: this.opts.fetchImpl,
      });
    } catch (err) {
      if (err instanceof ReenrollmentRequiredError) {
        return {
          ownerOid: params.ownerOid,
          partition,
          mode: "workiq-refresh",
          query: params.query,
          storedFacts: [],
          workiqError: err.message,
          reenrollmentRequired: true,
        };
      }
      throw err;
    }

    const client = new WorkIqMcpClient({
      accessToken: token.accessToken,
      endpoint: this.opts.workiqEndpoint,
      userOid: params.ownerOid,
      telemetryMode: "workiq-refresh",
      telemetry: this.opts.telemetry,
      fetchImpl: this.opts.fetchImpl,
    });

    const retrievedAt = new Date().toISOString();
    const retrieveRes = await client.retrieve({
      query: params.query,
      maxResults: params.maxResults ?? 5,
    });
    const retrieveResult = retrieveRes.jsonrpc?.result;
    const retrieveItems = extractItemsFromWorkIqResult("workiq-retrieve", retrieveResult);

    // Optional second step: fetch full entity records when retrieve returned Graph entity URLs.
    const entityUrls =
      params.fetchEntityDetails !== false
        ? retrieveItems
            .map((i) => i.entityUrl)
            .filter((u): u is string => Boolean(u))
            .slice(0, 3)
        : [];
    let fetchItems: EnrichedItem[] = [];
    if (entityUrls.length > 0) {
      const fetchRes = await client.fetch({ entityUrls });
      fetchItems = extractItemsFromWorkIqResult("workiq-fetch", fetchRes.jsonrpc?.result);
    }

    const workiqFailed =
      retrieveRes.diag.status !== 200 ||
      Boolean(retrieveRes.jsonrpc?.error) ||
      !retrieveResult ||
      Boolean(retrieveResult.isError);
    const workiqErrorText = workiqFailed
      ? retrieveResult?.content?.find((c) => c.type === "text")?.text ??
        retrieveRes.jsonrpc?.error?.message ??
        (!retrieveResult && retrieveRes.diag.status === 200
          ? "Empty or unparseable MCP response"
          : `HTTP ${retrieveRes.diag.status}`)
      : undefined;

    if (!workiqFailed) {
      const storedFacts = [...retrieveItems, ...fetchItems].map((item) =>
        this.opts.factStore.add({
          ownerOid: params.ownerOid,
          partition,
          sourceType: item.sourceType,
          sourceId: item.sourceId,
          sourceUrl: item.sourceUrl,
          content: item.content,
          enrichedFrom: params.enrichedFromFactId,
          retrievedAt,
        }),
      );
      return {
        ownerOid: params.ownerOid,
        partition,
        mode: "workiq-refresh",
        query: params.query,
        storedFacts,
      };
    }

    if (this.opts.fallbackToGraphCopilot) {
      let graphToken;
      try {
        graphToken = await acquireTokenSilent({
          tenantId: this.opts.tenantId,
          clientId: this.opts.clientId,
          clientSecret: this.opts.clientSecret,
          vault: this.opts.vault,
          oid: params.ownerOid,
          scopes: GRAPH_COPILOT_SILENT_SCOPES,
          loginBaseUrl: this.opts.loginBaseUrl,
          fetchImpl: this.opts.fetchImpl,
        });
      } catch (err) {
        if (err instanceof ReenrollmentRequiredError) {
          return {
            ownerOid: params.ownerOid,
            partition,
            mode: "graph-copilot",
            query: params.query,
            storedFacts: [],
            workiqError: workiqErrorText ?? err.message,
            reenrollmentRequired: true,
          };
        }
        throw err;
      }
      const graphClient = new GraphCopilotClient({
        accessToken: graphToken.accessToken,
        userOid: params.ownerOid,
        telemetry: this.opts.telemetry,
        graphBaseUrl: this.opts.graphBaseUrl,
        fetchImpl: this.opts.fetchImpl,
      });
      const gRes = await graphClient.retrieve({
        queryString: params.query,
        dataSource: "oneDriveBusiness",
        maximumNumberOfResults: params.maxResults ?? 5,
      });
      const storedFacts = gRes.hits.map((hit, i) =>
        this.opts.factStore.add({
          ownerOid: params.ownerOid,
          partition,
          sourceType: "graph-copilot",
          sourceId: hit.webUrl ?? `graph-hit-${i}`,
          sourceUrl: hit.webUrl,
          content:
            hit.extracts
              ?.map((e) => e.text)
              .filter(Boolean)
              .join("\n") ||
            String(hit.resourceMetadata?.title ?? hit.webUrl ?? "Graph Copilot hit"),
          enrichedFrom: params.enrichedFromFactId,
          retrievedAt,
        }),
      );
      return {
        ownerOid: params.ownerOid,
        partition,
        mode: "graph-copilot",
        query: params.query,
        storedFacts,
        workiqError: workiqErrorText,
      };
    }

    return {
      ownerOid: params.ownerOid,
      partition,
      mode: "workiq-refresh",
      query: params.query,
      storedFacts: [],
      workiqError: workiqErrorText,
    };
  }
}

export interface SweepReport {
  startedAt: string;
  finishedAt: string;
  perUser: EnrichmentOutcome[];
  teamShared?: {
    configured: boolean;
    agentUserOid?: string;
    partition?: string;
    storedFactCount: number;
    status: "ok" | "skipped" | "error";
    detail?: string;
  };
}

/**
 * Scheduled-sweep runner demonstrating both proactive background patterns:
 * 1. Team-shared slot (recommended): sweeps team-shared content via an Entra Agent User (3-hop user_fic).
 * 2. Per-user fan-out (optional): sweeps each enrolled user's private partition via refresh token.
 */
export class ScheduledSweepRunner {
  private readonly vault: EncryptedTokenVault;
  private readonly enricher: BackgroundEnricher;
  private readonly factStore: JsonFactStore;
  private readonly telemetry: TelemetryLedger;
  private readonly workiqEndpoint?: string;
  private readonly loginBaseUrl?: string;
  private readonly fetchImpl?: typeof fetch;

  constructor(params: {
    vault: EncryptedTokenVault;
    enricher: BackgroundEnricher;
    factStore: JsonFactStore;
    telemetry: TelemetryLedger;
    workiqEndpoint?: string;
    loginBaseUrl?: string;
    fetchImpl?: typeof fetch;
  }) {
    this.vault = params.vault;
    this.enricher = params.enricher;
    this.factStore = params.factStore;
    this.telemetry = params.telemetry;
    this.workiqEndpoint = params.workiqEndpoint;
    this.loginBaseUrl = params.loginBaseUrl;
    this.fetchImpl = params.fetchImpl;
  }

  async runPerUserSweep(query: string): Promise<EnrichmentOutcome[]> {
    const oids = this.vault.listOids();
    const results: EnrichmentOutcome[] = [];
    for (const oid of oids) {
      const outcome = await this.enricher.enrichForUser({
        ownerOid: oid,
        query,
        fetchEntityDetails: true,
      });
      results.push(outcome);
    }
    return results;
  }

  async runTeamSharedSweep(
    agentUser: AgentUserConfig | undefined,
    query: string,
  ): Promise<NonNullable<SweepReport["teamShared"]>> {
    if (!agentUser) {
      return {
        configured: false,
        storedFactCount: 0,
        status: "skipped",
        detail: "No Entra Agent User configured; set AGENT_BLUEPRINT_APP_ID, AGENT_IDENTITY_APP_ID, and AGENT_USER_OBJECT_ID to enable team-shared sweeps.",
      };
    }
    try {
      const token = await acquireAgentUserToken(agentUser, {
        loginBaseUrl: this.loginBaseUrl,
        fetchImpl: this.fetchImpl,
      });
      const agentOid = token.claims.oid ?? agentUser.agentUserObjectId ?? "agent-user";
      const partition = `team:${agentOid}`;
      const client = new WorkIqMcpClient({
        accessToken: token.accessToken,
        endpoint: this.workiqEndpoint,
        userOid: agentOid,
        telemetryMode: "workiq-agent-user",
        telemetry: this.telemetry,
        fetchImpl: this.fetchImpl,
      });
      const retrievedAt = new Date().toISOString();
      const res = await client.retrieve({ query, maxResults: 5 });
      const toolResult = res.jsonrpc?.result;
      if (res.diag.status !== 200 || !toolResult || toolResult.isError || res.jsonrpc?.error) {
        const msg =
          toolResult?.content?.find((c) => c.type === "text")?.text ??
          res.jsonrpc?.error?.message ??
          (!toolResult && res.diag.status === 200
            ? "Empty or unparseable MCP response"
            : `HTTP ${res.diag.status}`);
        return {
          configured: true,
          agentUserOid: agentOid,
          partition,
          storedFactCount: 0,
          status: "error",
          detail: msg,
        };
      }
      const items = extractItemsFromWorkIqResult("workiq-retrieve", toolResult);
      for (const item of items) {
        this.factStore.add({
          ownerOid: agentOid,
          partition,
          sourceType: item.sourceType,
          sourceId: item.sourceId,
          sourceUrl: item.sourceUrl,
          content: item.content,
          retrievedAt,
        });
      }
      return {
        configured: true,
        agentUserOid: agentOid,
        partition,
        storedFactCount: items.length,
        status: "ok",
      };
    } catch (err) {
      return {
        configured: true,
        agentUserOid: agentUser.agentUserObjectId,
        storedFactCount: 0,
        status: "error",
        detail: err instanceof Error ? err.message : String(err),
      };
    }
  }

  async runFullSweep(params: {
    userQuery: string;
    teamQuery?: string;
    agentUser?: AgentUserConfig;
  }): Promise<SweepReport> {
    const startedAt = new Date().toISOString();
    const perUser = await this.runPerUserSweep(params.userQuery);
    const teamShared = await this.runTeamSharedSweep(
      params.agentUser,
      params.teamQuery ?? params.userQuery,
    );
    return {
      startedAt,
      finishedAt: new Date().toISOString(),
      perUser,
      teamShared,
    };
  }
}

/**
 * Minimal MCP front-door stub modeling a shared-memory backend ("retain" and "recall").
 * Exposes JSON-RPC 2.0 Streamable HTTP at POST /mcp so any MCP client can call it.
 */
export class SharedMemoryMcpFrontDoor {
  private readonly factStore: JsonFactStore;
  private readonly enricher: BackgroundEnricher;

  constructor(params: { factStore: JsonFactStore; enricher: BackgroundEnricher }) {
    this.factStore = params.factStore;
    this.enricher = params.enricher;
  }

  async retain(params: {
    ownerOid: string;
    text: string;
    sourceId?: string;
    enrich?: boolean;
    awaitEnrichment?: boolean;
  }): Promise<{ note: StoredFact; enrichmentTriggered: boolean; enrichment?: EnrichmentOutcome }> {
    const ownerOid = params.ownerOid.trim();
    if (!ownerOid) {
      throw new Error("ownerOid must be a non-empty string");
    }
    const now = new Date().toISOString();
    const note = this.factStore.add({
      ownerOid,
      partition: `user:${ownerOid}`,
      sourceType: "note",
      sourceId: params.sourceId ?? `retain-${Date.now()}`,
      content: params.text,
      retrievedAt: now,
    });

    const gap = detectMissingM365Context(params.text);
    const shouldEnrich = params.enrich ?? gap.needsEnrichment;
    if (!shouldEnrich) {
      return { note, enrichmentTriggered: false };
    }

    const work = this.enricher.enrichForUser({
      ownerOid,
      query: gap.query || params.text,
      enrichedFromFactId: note.id,
    });

    if (params.awaitEnrichment) {
      const enrichment = await work;
      return { note, enrichmentTriggered: true, enrichment };
    }

    work.catch((err) => {
      console.error(`[memory-worker] background enrich failed for oid=${ownerOid}:`, err instanceof Error ? err.message : String(err));
    });
    return { note, enrichmentTriggered: true };
  }

  recall(params: {
    requesterOid: string;
    query?: string;
    includeTeamPartitions?: boolean;
    limit?: number;
  }): StoredFact[] {
    const requesterOid = params.requesterOid.trim();
    if (!requesterOid) {
      throw new Error("requesterOid must be a non-empty string");
    }
    return this.factStore.recall({ ...params, requesterOid });
  }

  async handleJsonRpc(body: Record<string, unknown>): Promise<Record<string, unknown> | null> {
    const id = body.id as number | string | null | undefined;
    const method = String(body.method ?? "");
    const params = (body.params ?? {}) as Record<string, unknown>;

    if (method === "notifications/initialized") {
      return null;
    }
    if (method === "initialize") {
      return {
        jsonrpc: "2.0",
        id,
        result: {
          protocolVersion: MCP_PROTOCOL_VERSION,
          capabilities: { tools: {} },
          serverInfo: { name: "workiq-agent-poc-frontdoor", version: "0.1.0" },
        },
      };
    }
    if (method === "tools/list") {
      return {
        jsonrpc: "2.0",
        id,
        result: {
          tools: [
            {
              name: "retain",
              description:
                "Store a note in shared memory and trigger unattended Work IQ enrichment when Microsoft 365 context is missing.",
              annotations: { readOnlyHint: false },
              inputSchema: {
                type: "object",
                required: ["ownerOid", "text"],
                properties: {
                  ownerOid: { type: "string" },
                  text: { type: "string" },
                  enrich: { type: "boolean" },
                  awaitEnrichment: { type: "boolean" },
                },
              },
            },
            {
              name: "recall",
              description:
                "Recall facts owned by requesterOid (plus optional team-shared facts).",
              annotations: { readOnlyHint: true },
              inputSchema: {
                type: "object",
                required: ["requesterOid"],
                properties: {
                  requesterOid: { type: "string" },
                  query: { type: "string" },
                  includeTeamPartitions: { type: "boolean" },
                  limit: { type: "number" },
                },
              },
            },
          ],
        },
      };
    }
    if (method === "tools/call") {
      const name = String(params.name ?? "");
      const args = (params.arguments ?? {}) as Record<string, unknown>;
      if (name === "retain") {
        const ownerOid = typeof args.ownerOid === "string" ? args.ownerOid.trim() : "";
        if (!ownerOid) {
          return {
            jsonrpc: "2.0",
            id,
            error: { code: -32602, message: "Invalid params: ownerOid must be a non-empty string" },
          };
        }
        const res = await this.retain({
          ownerOid,
          text: String(args.text ?? ""),
          enrich: typeof args.enrich === "boolean" ? args.enrich : undefined,
          awaitEnrichment: typeof args.awaitEnrichment === "boolean" ? args.awaitEnrichment : false,
        });
        return {
          jsonrpc: "2.0",
          id,
          result: {
            isError: false,
            content: [{ type: "text", text: JSON.stringify(res, null, 2) }],
            structuredContent: res,
          },
        };
      }
      if (name === "recall") {
        const requesterOid = typeof args.requesterOid === "string" ? args.requesterOid.trim() : "";
        if (!requesterOid) {
          return {
            jsonrpc: "2.0",
            id,
            error: { code: -32602, message: "Invalid params: requesterOid must be a non-empty string" },
          };
        }
        const facts = this.recall({
          requesterOid,
          query: typeof args.query === "string" ? args.query : undefined,
          includeTeamPartitions: Boolean(args.includeTeamPartitions),
          limit: typeof args.limit === "number" ? args.limit : undefined,
        });
        return {
          jsonrpc: "2.0",
          id,
          result: {
            isError: false,
            content: [{ type: "text", text: JSON.stringify({ count: facts.length, facts }, null, 2) }],
            structuredContent: { count: facts.length, facts },
          },
        };
      }
      return {
        jsonrpc: "2.0",
        id,
        error: { code: -32601, message: `Unknown tool: ${name}` },
      };
    }
    return {
      jsonrpc: "2.0",
      id,
      error: { code: -32601, message: `Method not found: ${method}` },
    };
  }

  createHttpServer(): http.Server {
    const MAX_BODY_BYTES = 1024 * 1024;
    return http.createServer(async (req, res) => {
      const pathname = new URL(req.url ?? "/", "http://127.0.0.1").pathname;
      if (req.method === "GET" && pathname === "/health") {
        res.writeHead(200, { "content-type": "application/json" });
        res.end(JSON.stringify({ status: "ok", service: "workiq-agent-poc-frontdoor" }));
        return;
      }
      if (pathname === "/mcp" && req.method !== "POST") {
        res.writeHead(405, { "content-type": "application/json", allow: "POST" });
        res.end(JSON.stringify({ error: "Method not allowed. Use POST /mcp." }));
        return;
      }
      if (pathname !== "/mcp") {
        res.writeHead(404, { "content-type": "application/json" });
        res.end(JSON.stringify({ error: "POST /mcp or GET /health" }));
        return;
      }

      const chunks: Buffer[] = [];
      let totalBytes = 0;
      let tooLarge = false;
      for await (const chunk of req) {
        const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
        totalBytes += buf.length;
        if (totalBytes > MAX_BODY_BYTES) {
          tooLarge = true;
          break;
        }
        chunks.push(buf);
      }
      if (tooLarge) {
        res.writeHead(413, { "content-type": "application/json", connection: "close" });
        res.end(
          JSON.stringify({
            jsonrpc: "2.0",
            id: null,
            error: { code: -32600, message: "Request body exceeds 1 MiB limit" },
          }),
        );
        req.resume();
        return;
      }

      let body: Record<string, unknown>;
      try {
        const parsed: unknown = JSON.parse(Buffer.concat(chunks).toString("utf8"));
        if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
          throw new SyntaxError("JSON-RPC payload must be a JSON object");
        }
        body = parsed as Record<string, unknown>;
      } catch (err) {
        res.writeHead(400, { "content-type": "application/json" });
        res.end(
          JSON.stringify({
            jsonrpc: "2.0",
            id: null,
            error: { code: -32700, message: err instanceof Error ? err.message : "Parse error" },
          }),
        );
        return;
      }

      try {
        const response = await this.handleJsonRpc(body);
        if (!response) {
          res.writeHead(202);
          res.end();
          return;
        }
        res.writeHead(200, { "content-type": "application/json" });
        res.end(JSON.stringify(response));
      } catch (err) {
        const reqId =
          typeof body.id === "string" || typeof body.id === "number" || body.id === null
            ? body.id
            : null;
        res.writeHead(500, { "content-type": "application/json" });
        res.end(
          JSON.stringify({
            jsonrpc: "2.0",
            id: reqId,
            error: {
              code: -32603,
              message: err instanceof Error ? err.message : "Internal error",
            },
          }),
        );
      }
    });
  }
}

async function main(): Promise<void> {
  loadDotEnv(resolveEnvFileArg());
  const cfg = loadConfig();
  if (!cfg.tenantId || !cfg.clientId || !cfg.vaultEncryptionKey) {
    console.error("Missing required env vars: TENANT_ID, CLIENT_ID, VAULT_ENCRYPTION_KEY");
    process.exit(1);
  }
  const vault = new EncryptedTokenVault(cfg.vaultPath, cfg.vaultEncryptionKey);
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
  });
  const frontDoor = new SharedMemoryMcpFrontDoor({ factStore, enricher });
  const server = frontDoor.createHttpServer();
  server.listen(cfg.memoryServerPort, cfg.memoryServerHost, () => {
    console.log(
      `Shared-memory MCP front door listening on http://${cfg.memoryServerHost}:${cfg.memoryServerPort}/mcp (enrolled users: ${vault.listOids().length})`,
    );
  });
}

if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))) {
  main().catch((err) => {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
