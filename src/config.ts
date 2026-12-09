import { existsSync, readFileSync } from "node:fs";
import path from "node:path";

export const ENTRA_LOGIN_BASE = "https://login.microsoftonline.com";
export const WORKIQ_APP_ID = "fdcc1f02-fc51-4226-8753-f668596af7f7";
export const WORKIQ_RESOURCE = "api://workiq.svc.cloud.microsoft";
export const WORKIQ_DEFAULT_MCP_ENDPOINT = "https://workiq.svc.cloud.microsoft/mcp";
export const GRAPH_API_BASE = "https://graph.microsoft.com";

export const WORKIQ_DELEGATED_SCOPES = [
  `${WORKIQ_RESOURCE}/WorkIQAgent.Ask`,
  "offline_access",
  "User.Read",
  "openid",
  "profile",
] as const;

export const WORKIQ_SILENT_SCOPES = [
  `${WORKIQ_RESOURCE}/WorkIQAgent.Ask`,
  "offline_access",
] as const;

export const GRAPH_COPILOT_SILENT_SCOPES = [
  "https://graph.microsoft.com/.default",
  "offline_access",
] as const;

export interface AgentUserConfig {
  tenantId: string;
  blueprintAppId: string;
  blueprintClientSecret?: string;
  blueprintPrivateKeyPem?: string;
  blueprintCertThumbprintSha256?: string;
  agentIdentityAppId: string;
  agentUserObjectId?: string;
  agentUserUpn?: string;
}

export interface PocConfig {
  tenantId: string;
  clientId: string;
  clientSecret?: string;
  redirectUri: string;
  vaultEncryptionKey: string;
  workiqMcpEndpoint: string;
  vaultPath: string;
  telemetryPath: string;
  factStorePath: string;
  memoryServerHost: string;
  memoryServerPort: number;
  botSsoExpectedAudience?: string;
  agentUser?: AgentUserConfig;
}

/**
 * Resolves an optional `--env-file <path>` flag from CLI args, defaulting to `./.env`.
 */
export function resolveEnvFileArg(argv: readonly string[] = process.argv.slice(2)): string {
  const idx = argv.indexOf("--env-file");
  if (idx >= 0 && argv[idx + 1]) {
    return path.resolve(process.cwd(), argv[idx + 1]);
  }
  return path.resolve(process.cwd(), ".env");
}

/**
 * Minimal zero-dependency .env loader. Existing process.env values take precedence.
 */
export function loadDotEnv(filePath = path.resolve(process.cwd(), ".env")): Record<string, string> {
  const loaded: Record<string, string> = {};
  if (!existsSync(filePath)) return loaded;
  const content = readFileSync(filePath, "utf8");
  for (const rawLine of content.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line || line.startsWith("#")) continue;
    const eq = line.indexOf("=");
    if (eq <= 0) continue;
    const key = line.slice(0, eq).trim();
    let value = line.slice(eq + 1).trim();
    if (
      (value.startsWith('"') && value.endsWith('"')) ||
      (value.startsWith("'") && value.endsWith("'"))
    ) {
      value = value.slice(1, -1);
    }
    loaded[key] = value;
    if (process.env[key] === undefined) {
      process.env[key] = value;
    }
  }
  return loaded;
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): PocConfig {
  const tenantId = (env.TENANT_ID ?? "").trim();
  const clientId = (env.CLIENT_ID ?? "").trim();
  const clientSecret = (env.CLIENT_SECRET ?? "").trim() || undefined;
  const redirectUri = (env.REDIRECT_URI ?? "http://localhost:8788/auth/callback").trim();
  const vaultEncryptionKey = (env.VAULT_ENCRYPTION_KEY ?? "").trim();
  const workiqMcpEndpoint = (env.WORKIQ_MCP_ENDPOINT ?? WORKIQ_DEFAULT_MCP_ENDPOINT).trim();
  const vaultPath = (env.VAULT_PATH ?? "data/token-vault.enc.json").trim();
  const telemetryPath = (env.TELEMETRY_PATH ?? "data/telemetry.jsonl").trim();
  const factStorePath = (env.FACT_STORE_PATH ?? "data/facts.json").trim();
  const memoryServerHost = (env.MEMORY_SERVER_HOST ?? "127.0.0.1").trim();
  const memoryServerPort = Number(env.MEMORY_SERVER_PORT ?? "8787");
  const botSsoExpectedAudience = (env.BOT_SSO_EXPECTED_AUDIENCE ?? "").trim() || undefined;

  let agentUser: AgentUserConfig | undefined;
  const blueprintAppId = (env.AGENT_BLUEPRINT_APP_ID ?? "").trim();
  const agentIdentityAppId = (env.AGENT_IDENTITY_APP_ID ?? "").trim();
  const agentUserObjectId = (env.AGENT_USER_OBJECT_ID ?? "").trim() || undefined;
  const agentUserUpn = (env.AGENT_USER_UPN ?? "").trim() || undefined;
  if (tenantId && blueprintAppId && agentIdentityAppId && (agentUserObjectId || agentUserUpn)) {
    const rawBlueprintKey = (env.AGENT_BLUEPRINT_PRIVATE_KEY_PEM ?? "").trim();
    agentUser = {
      tenantId,
      blueprintAppId,
      blueprintClientSecret: (env.AGENT_BLUEPRINT_SECRET ?? "").trim() || undefined,
      blueprintPrivateKeyPem: rawBlueprintKey ? rawBlueprintKey.replace(/\\n/g, "\n") : undefined,
      blueprintCertThumbprintSha256:
        (env.AGENT_BLUEPRINT_CERT_THUMBPRINT_SHA256 ?? "").trim() || undefined,
      agentIdentityAppId,
      agentUserObjectId,
      agentUserUpn,
    };
  }

  return {
    tenantId,
    clientId,
    clientSecret,
    redirectUri,
    vaultEncryptionKey,
    workiqMcpEndpoint,
    vaultPath,
    telemetryPath,
    factStorePath,
    memoryServerHost,
    memoryServerPort: Number.isFinite(memoryServerPort) ? memoryServerPort : 8787,
    botSsoExpectedAudience,
    agentUser,
  };
}
