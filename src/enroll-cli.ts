import path from "node:path";
import { fileURLToPath } from "node:url";
import {
  buildEnrollmentUrl,
  EncryptedTokenVault,
  startEnrollmentCallbackServer,
} from "./auth.js";
import { loadConfig, loadDotEnv, resolveEnvFileArg, WORKIQ_DELEGATED_SCOPES } from "./config.js";

async function main(): Promise<void> {
  loadDotEnv(resolveEnvFileArg());
  const cfg = loadConfig();
  if (!cfg.tenantId || !cfg.clientId || !cfg.vaultEncryptionKey) {
    console.error("Missing required env vars: TENANT_ID, CLIENT_ID, VAULT_ENCRYPTION_KEY");
    process.exit(1);
  }
  const vault = new EncryptedTokenVault(cfg.vaultPath, cfg.vaultEncryptionKey);
  const req = buildEnrollmentUrl({
    tenantId: cfg.tenantId,
    clientId: cfg.clientId,
    redirectUri: cfg.redirectUri,
    scopes: WORKIQ_DELEGATED_SCOPES,
  });

  console.log("Open this URL in a browser to enroll a user for background Work IQ access:\n");
  console.log(req.url);
  console.log(`\nWaiting for callback on ${cfg.redirectUri} ...`);

  const { claims, vaultEntry } = await startEnrollmentCallbackServer({
    tenantId: cfg.tenantId,
    clientId: cfg.clientId,
    clientSecret: cfg.clientSecret,
    redirectUri: cfg.redirectUri,
    expectedState: req.state,
    codeVerifier: req.verifier,
    scopes: req.scopes,
    vault,
  });

  console.log("\nEnrolled successfully (non-secret claims only):");
  console.log(JSON.stringify({ claims, vaultEntry }, null, 2));
}

if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))) {
  main().catch((err) => {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  });
}
