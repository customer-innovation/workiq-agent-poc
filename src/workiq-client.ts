import { GRAPH_API_BASE, WORKIQ_DEFAULT_MCP_ENDPOINT } from "./config.js";
import { TelemetryLedger, TelemetryMode } from "./telemetry.js";

export const MCP_PROTOCOL_VERSION = "2025-06-18";

export interface HttpDiagnostics {
  status: number;
  latencyMs: number;
  contentType: string | null;
  requestId: string | null;
  agsDiagnostic: string | null;
  wwwAuthenticate: string | null;
  mcpSessionId: string | null;
}

export interface McpContentItem {
  type: string;
  text?: string;
  [key: string]: unknown;
}

export interface McpToolCallResult {
  isError: boolean;
  content: McpContentItem[];
  structuredContent?: Record<string, unknown>;
  _meta?: Record<string, unknown>;
}

export interface McpRpcResponse<T = unknown> {
  diag: HttpDiagnostics;
  jsonrpc?: {
    jsonrpc: string;
    id?: number | string | null;
    result?: T;
    error?: { code: number; message: string; data?: unknown };
  };
  rawBody?: string;
}

export const DEFAULT_FETCH_TIMEOUT_MS = 45_000;

export interface WorkIqClientOptions {
  accessToken: string;
  endpoint?: string;
  userOid?: string;
  telemetryMode?: TelemetryMode;
  telemetry?: TelemetryLedger;
  clientName?: string;
  clientVersion?: string;
  timeoutMs?: number;
  fetchImpl?: typeof fetch;
}

/**
 * Parses a Streamable HTTP MCP response body in either JSON or SSE format.
 */
export function parseMcpHttpBody(
  bodyText: string,
  contentType: string | null,
  expectedId?: number,
): Record<string, unknown> | null {
  const ct = (contentType ?? "").toLowerCase();
  if (ct.includes("text/event-stream")) {
    let fallback: Record<string, unknown> | null = null;
    for (const block of bodyText.split(/\r?\n\r?\n/)) {
      const dataLines = block
        .split(/\r?\n/)
        .filter((l) => l.startsWith("data:"))
        .map((l) => l.slice(5).trim());
      if (dataLines.length === 0) continue;
      const payload = dataLines.join("\n");
      if (!payload || payload === "[DONE]") continue;
      try {
        const parsed = JSON.parse(payload) as Record<string, unknown>;
        fallback = parsed;
        if (expectedId !== undefined && parsed.id === expectedId) {
          return parsed;
        }
      } catch {
        // Ignore non-JSON SSE control events.
      }
    }
    return fallback;
  }

  if (!bodyText.trim()) return null;
  try {
    return JSON.parse(bodyText) as Record<string, unknown>;
  } catch {
    return null;
  }
}

export function extractErrorCode(
  diag: HttpDiagnostics,
  result?: McpToolCallResult,
  rpcError?: { code: number; message: string },
  rawBody?: string,
  hasParsedJsonRpc = true,
): string | undefined {
  if (diag.status === 401) {
    if (diag.wwwAuthenticate?.includes("insufficient_claims")) return "insufficient_claims";
    return "http_401_unauthorized";
  }
  if (diag.status === 403) {
    if (rawBody?.includes("NoPolicy")) return "NoPolicy";
    return "http_403_forbidden";
  }
  if (diag.status >= 400) return `http_${diag.status}`;
  if (!hasParsedJsonRpc) return "empty_mcp_response";
  if (rpcError) return `rpc_${rpcError.code}`;
  if (result?.isError) {
    const firstText = result.content.find((c) => c.type === "text")?.text ?? "";
    if (/billing policy/i.test(firstText)) return "NoPolicy";
    if (/insufficient_claims/i.test(firstText)) return "insufficient_claims";
    return "mcp_tool_error";
  }
  return undefined;
}

/**
 * Streamable HTTP MCP client for Work IQ (https://workiq.svc.cloud.microsoft/mcp).
 */
export class WorkIqMcpClient {
  private readonly accessToken: string;
  private readonly endpoint: string;
  private readonly userOid: string;
  private readonly telemetryMode: TelemetryMode;
  private readonly telemetry?: TelemetryLedger;
  private readonly clientName: string;
  private readonly clientVersion: string;
  private readonly timeoutMs: number;
  private readonly fetchFn: typeof fetch;
  private sessionId: string | null = null;
  private nextId = 1;
  private initialized = false;
  private initPromise: Promise<void> | null = null;

  constructor(options: WorkIqClientOptions) {
    this.accessToken = options.accessToken;
    this.endpoint = options.endpoint ?? WORKIQ_DEFAULT_MCP_ENDPOINT;
    this.userOid = options.userOid ?? "unknown";
    this.telemetryMode = options.telemetryMode ?? "workiq-delegated";
    this.telemetry = options.telemetry;
    this.clientName = options.clientName ?? "workiq-agent-poc";
    this.clientVersion = options.clientVersion ?? "0.1.0";
    this.timeoutMs = options.timeoutMs ?? DEFAULT_FETCH_TIMEOUT_MS;
    this.fetchFn = options.fetchImpl ?? fetch;
  }

  get mcpSessionId(): string | null {
    return this.sessionId;
  }

  private async rpc<T>(
    method: string,
    params: Record<string, unknown>,
    opts: { notify?: boolean; toolLabel?: string } = {},
  ): Promise<McpRpcResponse<T>> {
    const id = opts.notify ? undefined : this.nextId++;
    const payload = opts.notify
      ? { jsonrpc: "2.0", method, params }
      : { jsonrpc: "2.0", id, method, params };

    const headers: Record<string, string> = {
      authorization: `Bearer ${this.accessToken}`,
      "content-type": "application/json",
      accept: "application/json, text/event-stream",
      "mcp-protocol-version": MCP_PROTOCOL_VERSION,
    };
    if (this.sessionId) {
      headers["mcp-session-id"] = this.sessionId;
    }

    const started = Date.now();
    const res = await this.fetchFn(this.endpoint, {
      method: "POST",
      headers,
      body: JSON.stringify(payload),
      signal: AbortSignal.timeout(this.timeoutMs),
    });
    const latencyMs = Date.now() - started;

    const returnedSessionId = res.headers.get("mcp-session-id");
    if (returnedSessionId) {
      this.sessionId = returnedSessionId;
    }

    const diag: HttpDiagnostics = {
      status: res.status,
      latencyMs,
      contentType: res.headers.get("content-type"),
      requestId: res.headers.get("request-id") ?? res.headers.get("x-ms-request-id"),
      agsDiagnostic: res.headers.get("x-ms-ags-diagnostic"),
      wwwAuthenticate: res.headers.get("www-authenticate"),
      mcpSessionId: this.sessionId,
    };

    const bodyText = await res.text();
    if (opts.notify) {
      return { diag };
    }

    const parsed = parseMcpHttpBody(bodyText, diag.contentType, id);
    const jsonrpc = parsed as McpRpcResponse<T>["jsonrpc"] | undefined;
    const toolResult =
      method === "tools/call" ? (jsonrpc?.result as McpToolCallResult | undefined) : undefined;
    const errorCode = extractErrorCode(diag, toolResult, jsonrpc?.error, bodyText, Boolean(parsed));
    const isError = Boolean(errorCode);

    if (this.telemetry) {
      this.telemetry.record({
        userOid: this.userOid,
        mode: this.telemetryMode,
        tool: opts.toolLabel ?? method,
        latencyMs,
        httpStatus: diag.status,
        isError,
        errorCode,
      });
    }

    return {
      diag,
      jsonrpc,
      ...(parsed ? {} : { rawBody: bodyText.slice(0, 2000) }),
    };
  }

  async initialize(): Promise<
    McpRpcResponse<{
      protocolVersion?: string;
      serverInfo?: { name: string; version: string };
      capabilities?: Record<string, unknown>;
    }>
  > {
    const res = await this.rpc<{
      protocolVersion?: string;
      serverInfo?: { name: string; version: string };
      capabilities?: Record<string, unknown>;
    }>("initialize", {
      protocolVersion: MCP_PROTOCOL_VERSION,
      capabilities: {},
      clientInfo: { name: this.clientName, version: this.clientVersion },
    });

    if (res.diag.status === 200 && res.jsonrpc?.result && !res.jsonrpc?.error) {
      this.initialized = true;
      await this.rpc("notifications/initialized", {}, { notify: true });
    }
    return res;
  }

  private async ensureInitialized(): Promise<void> {
    if (this.initialized) return;
    if (!this.initPromise) {
      this.initPromise = (async () => {
        const init = await this.initialize();
        if (!this.initialized) {
          const detail =
            init.jsonrpc?.error?.message ??
            init.diag.wwwAuthenticate ??
            (init.rawBody || "empty or invalid initialize response");
          throw new Error(`Work IQ MCP initialize failed: HTTP ${init.diag.status} (${detail})`);
        }
      })().finally(() => {
        this.initPromise = null;
      });
    }
    await this.initPromise;
  }

  async listTools(): Promise<
    McpRpcResponse<{ tools: Array<{ name: string; description?: string; inputSchema?: unknown }> }>
  > {
    await this.ensureInitialized();
    return this.rpc("tools/list", {});
  }

  async callTool(
    name: string,
    args: Record<string, unknown>,
  ): Promise<McpRpcResponse<McpToolCallResult>> {
    await this.ensureInitialized();
    return this.rpc<McpToolCallResult>("tools/call", { name, arguments: args }, { toolLabel: name });
  }

  retrieve(params: {
    query: string;
    dataSources?: string[];
    maxResults?: number;
  }): Promise<McpRpcResponse<McpToolCallResult>> {
    return this.callTool("retrieve", {
      query: params.query,
      ...(params.dataSources ? { dataSources: params.dataSources } : {}),
      ...(params.maxResults !== undefined ? { maxResults: params.maxResults } : {}),
    });
  }

  fetch(params: { entityUrls: string[] }): Promise<McpRpcResponse<McpToolCallResult>> {
    return this.callTool("fetch", { entityUrls: params.entityUrls });
  }

  ask(params: { question: string; agentId?: string }): Promise<McpRpcResponse<McpToolCallResult>> {
    return this.callTool("ask", {
      question: params.question,
      ...(params.agentId ? { agentId: params.agentId } : {}),
    });
  }

  searchPaths(params: { query: string }): Promise<McpRpcResponse<McpToolCallResult>> {
    return this.callTool("search_paths", { query: params.query });
  }

  getSchema(params: {
    path: string;
    operationType?: "fetch" | "create" | "update" | "delete";
  }): Promise<McpRpcResponse<McpToolCallResult>> {
    return this.callTool("get_schema", {
      path: params.path,
      operationType: params.operationType ?? "fetch",
    });
  }

  listAgents(): Promise<McpRpcResponse<McpToolCallResult>> {
    return this.callTool("list_agents", {});
  }

  fetchBlob(params: { path: string }): Promise<McpRpcResponse<McpToolCallResult>> {
    return this.callTool("fetch_blob", { path: params.path });
  }
}

export interface GraphCopilotOptions {
  accessToken: string;
  userOid?: string;
  telemetry?: TelemetryLedger;
  graphBaseUrl?: string;
  timeoutMs?: number;
  fetchImpl?: typeof fetch;
}

export interface GraphRetrievalHit {
  webUrl?: string;
  resourceType?: string;
  extracts?: Array<{ text?: string; relevanceScore?: number }>;
  resourceMetadata?: Record<string, unknown>;
  sensitivityLabel?: Record<string, unknown> | null;
}

export interface GraphRetrievalResult {
  status: number;
  latencyMs: number;
  hits: GraphRetrievalHit[];
  error?: { code?: string; message?: string };
}

export interface GraphChatResult {
  conversationStatus: number;
  chatStatus?: number;
  latencyMs: number;
  conversationId?: string;
  answerText?: string;
  attributions?: Array<Record<string, unknown>>;
  error?: { code?: string; message?: string };
}

/**
 * Optional side-by-side client for the free Microsoft Graph Copilot APIs
 * (available at no extra Copilot Credit cost for Microsoft 365 Copilot-licensed users).
 */
export class GraphCopilotClient {
  private readonly accessToken: string;
  private readonly userOid: string;
  private readonly telemetry?: TelemetryLedger;
  private readonly baseUrl: string;
  private readonly timeoutMs: number;
  private readonly fetchFn: typeof fetch;

  constructor(options: GraphCopilotOptions) {
    this.accessToken = options.accessToken;
    this.userOid = options.userOid ?? "unknown";
    this.telemetry = options.telemetry;
    this.baseUrl = (options.graphBaseUrl ?? GRAPH_API_BASE).replace(/\/$/, "");
    this.timeoutMs = options.timeoutMs ?? DEFAULT_FETCH_TIMEOUT_MS;
    this.fetchFn = options.fetchImpl ?? fetch;
  }

  async retrieve(params: {
    queryString: string;
    dataSource?: "sharePoint" | "oneDriveBusiness" | "externalItem";
    maximumNumberOfResults?: number;
    resourceMetadata?: string[];
  }): Promise<GraphRetrievalResult> {
    const started = Date.now();
    const res = await this.fetchFn(`${this.baseUrl}/v1.0/copilot/retrieval`, {
      method: "POST",
      headers: {
        authorization: `Bearer ${this.accessToken}`,
        "content-type": "application/json",
      },
      body: JSON.stringify({
        queryString: params.queryString,
        dataSource: params.dataSource ?? "oneDriveBusiness",
        maximumNumberOfResults: params.maximumNumberOfResults ?? 5,
        resourceMetadata: params.resourceMetadata ?? ["title"],
      }),
      signal: AbortSignal.timeout(this.timeoutMs),
    });
    const latencyMs = Date.now() - started;
    const json = (await res.json().catch(() => ({}))) as {
      retrievalHits?: GraphRetrievalHit[];
      error?: { code?: string; message?: string };
    };
    const isError = !res.ok || Boolean(json.error);

    if (this.telemetry) {
      this.telemetry.record({
        userOid: this.userOid,
        mode: "graph-copilot",
        tool: "copilot/retrieval",
        latencyMs,
        httpStatus: res.status,
        isError,
        errorCode: json.error?.code ?? (isError ? `http_${res.status}` : undefined),
      });
    }

    return {
      status: res.status,
      latencyMs,
      hits: json.retrievalHits ?? [],
      ...(json.error ? { error: json.error } : {}),
    };
  }

  async chat(params: {
    question: string;
    timeZone?: string;
  }): Promise<GraphChatResult> {
    const started = Date.now();
    const headers = {
      authorization: `Bearer ${this.accessToken}`,
      "content-type": "application/json",
    };

    const convRes = await this.fetchFn(`${this.baseUrl}/beta/copilot/conversations`, {
      method: "POST",
      headers,
      body: JSON.stringify({}),
      signal: AbortSignal.timeout(this.timeoutMs),
    });
    const convJson = (await convRes.json().catch(() => ({}))) as {
      id?: string;
      error?: { code?: string; message?: string };
    };

    if (!convRes.ok || !convJson.id) {
      const latencyMs = Date.now() - started;
      this.telemetry?.record({
        userOid: this.userOid,
        mode: "graph-copilot",
        tool: "copilot/conversations",
        latencyMs,
        httpStatus: convRes.status,
        isError: true,
        errorCode: convJson.error?.code ?? `http_${convRes.status}`,
      });
      return {
        conversationStatus: convRes.status,
        latencyMs,
        error: convJson.error ?? { code: `http_${convRes.status}`, message: "Failed to create conversation" },
      };
    }

    const chatRes = await this.fetchFn(
      `${this.baseUrl}/beta/copilot/conversations/${encodeURIComponent(convJson.id)}/chat`,
      {
        method: "POST",
        headers,
        body: JSON.stringify({
          message: { text: params.question },
          locationHint: { timeZone: params.timeZone ?? "America/New_York" },
        }),
        signal: AbortSignal.timeout(this.timeoutMs),
      },
    );
    const latencyMs = Date.now() - started;
    const chatJson = (await chatRes.json().catch(() => ({}))) as {
      messages?: Array<{ text?: string; attributions?: Array<Record<string, unknown>> }>;
      error?: { code?: string; message?: string };
    };
    const isError = !chatRes.ok || Boolean(chatJson.error);
    const lastMessage = chatJson.messages?.at(-1);

    this.telemetry?.record({
      userOid: this.userOid,
      mode: "graph-copilot",
      tool: "copilot/chat",
      latencyMs,
      httpStatus: chatRes.status,
      isError,
      errorCode: chatJson.error?.code ?? (isError ? `http_${chatRes.status}` : undefined),
    });

    return {
      conversationStatus: convRes.status,
      chatStatus: chatRes.status,
      latencyMs,
      conversationId: convJson.id,
      answerText: lastMessage?.text,
      attributions: lastMessage?.attributions,
      ...(chatJson.error ? { error: chatJson.error } : {}),
    };
  }
}
