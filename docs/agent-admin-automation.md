<p align="center">
  <img src="./assets/agent-admin-hero.webp" alt="Captain relaxing with a glowing amber teacup while Stoker happily unlocks a frosted-glass vault cube as glowing teal check-orbs rise above it" width="100%">
</p>

# Let Your Coding Agents Handle the Test-Tenant Admin Work

You do not need to spend your afternoon clicking through Microsoft Entra blades, tapping MFA prompts on your personal phone, or hand-uploading dummy OneDrive files every time you spin up a test tenant. Four vendor-standard patterns in this repository let your coding agents provision Entra Agent Users, grant delegated scopes, seed synthetic Microsoft 365 data with built-in ACL canaries, and run full headless verification loops—without disabling MFA or ever going near production.

**For engineers:** set up the isolated test admin and Key Vault once, then hand the keys to repeatable scripts. **For coding agents:** every pattern below maps straight to runnable scripts in this repository so you can bootstrap, seed, and verify a test tenant end to end.

| What normally stalls the run | How we automate it cleanly | Where it lives |
|---|---|---|
| Human MFA prompts pause every unattended run | Dedicated cloud-only test admin + RFC 6238 software TOTP + Azure Key Vault | Pattern 1 (below) |
| `az` CLI delegated tokens fail on Entra Agent ID APIs | Dedicated Graph Provisioner app with least-privilege Agent ID roles + propagation backoff | `scripts/bootstrap-tenant.mjs` |
| Blank test tenants return empty retrieval results | One-command synthetic Microsoft 365 seeder with explicit ACL boundaries and a private canary | `scripts/seed-content.mjs` |
| Machine-local tokens leak or stall CI and overnight runs | AES-256-GCM refresh-token vault + headless `T1–T9` verification suite + strict claim allowlist | `src/auth.ts`, `scripts/verify-identities.mjs` |

---

## Why test-tenant admin work stalls coding agents

Coding agents fly through TypeScript edits, unit tests, and MCP tool calls—then screech to a halt the second a task crosses into Microsoft 365 or Microsoft Entra tenant setup. Four friction points cause almost every stall:

1. **Interactive MFA lives on a human's phone.** Signing in with an engineer's personal admin account stops the workflow whenever Conditional Access or Security Defaults asks for a phone tap.
2. **Azure CLI delegated tokens are rejected by Entra Agent ID endpoints.** `az login` issues a delegated token with `Directory.AccessAsUser.All`, which Microsoft Graph rejects on Agent Identity Blueprint and Agent Identity creation endpoints that require dedicated application roles.
3. **Blank test tenants have nothing to index or isolate.** A brand-new Microsoft 365 test tenant has empty drives, mailboxes, and chats, so Work IQ retrieval returns zero hits and you have no proof that private files stay private.
4. **Machine-local secrets stay trapped on one laptop.** Storing secrets only in a personal `.env` file or local OS keychain stops teammates, dev containers, CI runners, and cloud coding agents from running the same checks.

Each pattern below solves one of those four blockers using standard Microsoft Entra, Microsoft Graph, and Azure primitives.

---

## Pattern 1 — Dedicated non-human test admin + software TOTP + Azure Key Vault

Never hand an agent a human engineer's password or personal authenticator. Instead, isolate automated test-tenant administration behind a dedicated cloud-only account whose credentials live in Azure Key Vault.

### Set up the test admin once

1. **Create a cloud-only test admin in your isolated test tenant**, such as `agent-admin@<test-tenant>.onmicrosoft.com`, with a generated high-entropy password. Keep it strictly inside the test tenant—never federate or reuse it across environments.
2. **Enroll a standard RFC 6238 software TOTP factor at the tenant's own MFA prompt.** During initial sign-in, choose *Authenticator app → I want to use a different authenticator app → Can't scan image?* and capture the Base32 secret key. Security Defaults and Conditional Access stay 100% active—every sign-in completes real second-factor verification.
3. **Store the credentials in an Azure Key Vault inside the test tenant's subscription.** Put the admin password, the Base32 TOTP seed, and your bootstrapped app secrets (`CLIENT_SECRET`, `AGENT_BLUEPRINT_SECRET`, `VAULT_ENCRYPTION_KEY`) in Key Vault. Grant CI runners, dev containers, or agent identities `Key Vault Secrets User` via Managed Identity or workload identity federation (OIDC) so no static secret lives on disk.

### Generate an RFC 6238 code on demand (zero external packages)

When an unattended browser flow or device-code helper needs the 6-digit MFA code for `agent-admin`, compute it directly from the Key Vault Base32 seed using built-in `node:crypto`:

```mjs
import crypto from "node:crypto";

export function generateTotp(base32Secret, { stepSeconds = 30, digits = 6, nowMs = Date.now() } = {}) {
  const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";
  const cleaned = String(base32Secret ?? "").toUpperCase().replace(/[^A-Z2-7]/g, "");
  let bits = "";
  for (const ch of cleaned) bits += alphabet.indexOf(ch).toString(2).padStart(5, "0");
  const octets = bits.match(/.{8}/g);
  if (!octets || octets.length === 0) {
    throw new Error("TOTP secret must contain at least 2 valid Base32 characters");
  }
  const key = Buffer.from(octets.map((b) => parseInt(b, 2)));

  const counter = Buffer.alloc(8);
  counter.writeBigUInt64BE(BigInt(Math.floor(nowMs / 1000 / stepSeconds)));

  const hmac = crypto.createHmac("sha1", key).update(counter).digest();
  const offset = hmac[hmac.length - 1] & 0x0f;
  const code =
    ((hmac[offset] & 0x7f) << 24) |
    ((hmac[offset + 1] & 0xff) << 16) |
    ((hmac[offset + 2] & 0xff) << 8) |
    (hmac[offset + 3] & 0xff);
  return String(code % 10 ** digits).padStart(digits, "0");
}
```

Before submitting a TOTP code in Playwright, check the remaining 30-second step time (`30 - (Math.floor(Date.now() / 1000) % 30)`) and wait for the next step if fewer than 4 seconds remain.

### Feed tokens into bootstrap scripts via stdin

Pull secrets straight from Azure Key Vault at runtime instead of committing `.env` files, and pipe short-lived admin Graph tokens into `scripts/bootstrap-tenant.mjs` over stdin so tokens never appear in shell history or process arguments:

```bash
# Example: fetch secrets from the test tenant's Key Vault in CI or a dev container
export CLIENT_SECRET="$(az keyvault secret show --vault-name "$TEST_KV" --name client-secret --query value -o tsv)"
export VAULT_ENCRYPTION_KEY="$(az keyvault secret show --vault-name "$TEST_KV" --name vault-encryption-key --query value -o tsv)"
export AGENT_BLUEPRINT_SECRET="$(az keyvault secret show --vault-name "$TEST_KV" --name agent-blueprint-secret --query value -o tsv)"

# Pipe a short-lived admin Graph token into bootstrap without placing it in argv or logs
printf '%s' "$ADMIN_GRAPH_TOKEN" | npm run bootstrap -- \
  --tenant-id "$TEST_TENANT_ID" \
  --domain "$TEST_TENANT_DOMAIN" \
  --admin-token-stdin \
  --out-env .env.test \
  --cleanup-provisioner
```

For local macOS development, `scripts/bootstrap-tenant.mjs` defaults to storing secrets in macOS Keychain (`--keychain-service <name>`). For Linux containers or CI agents, use Key Vault or `--secrets-out <path>` (written with mode `0600` outside Git).

---

## Pattern 2 — Graph Provisioner app registration for Entra Agent ID automation

Entra Agent ID objects follow a strict four-tier chain: **Agent Identity Blueprint → Blueprint Principal → Agent Identity → Agent User**. Calling those Graph endpoints with an ordinary `az login` delegated token (`Directory.AccessAsUser.All`) fails because Microsoft Graph enforces dedicated Agent ID application roles rather than broad delegated directory scopes.

`scripts/bootstrap-tenant.mjs` solves this idempotently in a single run:

1. **Bootstraps the base apps with your initial admin token.** It ensures the Microsoft Work IQ enterprise service principal (`fdcc1f02-fc51-4226-8753-f668596af7f7`) exists, registers or reuses the confidential backend app (`WorkIQ Shared Memory Backend`), and grants admin-consented Work IQ (`WorkIQAgent.Ask`, `WorkIQ.Read`, `WorkIQ.Act`) and Microsoft Graph delegated scopes.
2. **Creates a dedicated `WorkIQ Agent Provisioner` app with least-privilege Agent ID application roles.** Instead of requesting blanket tenant admin permissions, the script assigns only the Microsoft Graph application roles needed to manage the Agent ID chain:
   - `AgentIdentityBlueprint.Create`, `AgentIdentityBlueprint.ReadWrite.All`, `AgentIdentityBlueprint.AddRemoveCreds.All`, `AgentIdentityBlueprint.UpdateAuthProperties.All`
   - `AgentIdentityBlueprintPrincipal.Create`, `AgentIdentityBlueprintPrincipal.ReadWrite.All`
   - `AgentIdentity.Create.All`, `AgentIdentity.ReadWrite.All`
   - `AgentIdUser.ReadWrite.All`, `AgentIdUser.ReadWrite.IdentityParentedBy`
   - `Application.ReadWrite.All`, `DelegatedPermissionGrant.ReadWrite.All`, `Directory.Read.All`
3. **Handles Entra directory replication automatically.** Newly created service principals, secrets, and app-role assignments routinely return `401` or `403` for 5–20 seconds while Entra propagates changes across directory replicas. `bootstrap-tenant.mjs` wraps token minting and Graph writes in `retryAsync` with configurable backoff so agents do not crash on transient replication lag.
4. **Provisions the full Agent User chain and cleans up after itself.** Using the Provisioner's short-lived (7-day) `client_credentials` token, the script creates or reuses the `AgentIdentityBlueprint`, attaches `AgentIdUser.ReadWrite.IdentityParentedBy` to the Blueprint Principal, creates the `AgentIdentity` and `AgentUser` (`shared-memory-agent@<domain>`), and assigns `Principal`-scoped delegated grants for Work IQ and Graph. Pass `--cleanup-provisioner` to delete the temporary Provisioner app once provisioning succeeds.

Re-running `npm run bootstrap` on an already-configured tenant safely reuses existing apps, service principals, and grants without duplicating objects.

---

## Pattern 3 — One-command synthetic M365 seeding with built-in ACL canaries

Never run integration tests against real employee mailboxes or customer SharePoint sites. `scripts/seed-content.mjs` populates a blank test tenant with a deterministic fictional company (**Contoso Applied Systems** / **Project Kestrel**) that tests both positive retrieval and negative ACL isolation in one command:

```bash
npm run seed -- --env-file .env.test --device-code
# Or headless with a pre-acquired test-user token over stdin:
printf '%s' "$ALICE_GRAPH_TOKEN" | npm run seed -- --env-file .env.test --alice-token-stdin
```

### Built-in access-boundary matrix

The seeder uploads four OneDrive documents under `Project-Kestrel/`, sends synthetic Exchange emails (including an optional weekly digest to the Agent User mailbox), and starts a synthetic Teams group chat (`Project Kestrel Core Team`):

| File | Shared with Agent User | Shared with Bob | Purpose in verification |
|---|---|---|---|
| `Project-Kestrel-Architecture.md` | Yes | Yes | Proves both delegated users and the Entra Agent User retrieve shared team facts (`KESTREL-SHARED-TEAM-UPDATE`) |
| `Q1-Rollout-Decisions.md` | Yes | Yes | Proves cross-document retrieval of rollout dates, pilot scope, and cost caps |
| `Security-Review-Notes.md` | No | Yes | Proves peer-shared documents without an Agent User grant stay invisible to the Agent User |
| `Alice-Private-Draft-Budget.md` | No | No | Contains canary **`KESTREL-ALICE-PRIVATE-ONLY-7419`**—proves Alice's delegated query sees it while the Agent User returns zero matches |

### Resilient to fresh-tenant warm-up

Brand-new Microsoft 365 tenants often take 5–15 minutes to finish provisioning OneDrive personal sites and Exchange mailboxes. `classifySeedError` inside `scripts/seed-content.mjs` recognizes transient warm-up codes (`MailboxNotEnabledForRESTAPI`, `MySiteNotFound`, `ProvisioningInProgress`, `503`/`504`) and reports them as `warming_up` rather than hard permission failures. Because every upload and share is idempotent, an agent can simply wait and re-run `npm run seed` until every workload reports green.

---

## Pattern 4 — Portable encrypted refresh-token vault + headless verification

Once a test user enrolls via `npm run enroll`, coding agents should be able to run unattended Work IQ and Graph verification loops in CI or overnight without storing plaintext refresh tokens or printing raw JWTs.

### AES-256-GCM token vault (`EncryptedTokenVault` in `src/auth.ts`)

- Encrypts the entire refresh-token map on disk with **AES-256-GCM** using a 32-byte `VAULT_ENCRYPTION_KEY` (64 hex chars or 44 base64 chars).
- Generates a fresh 96-bit random IV on every write, writes to a sibling temporary file with mode `0600`, and replaces the vault atomically via `renameSync`.
- Keys entries by Entra object ID (`oid`) and rotates refresh tokens automatically on every silent refresh cycle (`acquireTokenSilent`).
- Because the ciphertext envelope (`data/token-vault.enc.json`) holds no plaintext tokens and the encryption key lives in Azure Key Vault, teams can sync or mount the encrypted vault safely across dev containers or CI workspaces without leaking credentials.

### Zero-leak claim inspection and log redaction (`src/auth.ts`)

Every verification check routes tokens through two safeguards before writing output:

- `inspectTokenClaims(jwt)` decodes the JWT payload and projects **only** an explicit allowlist of non-secret metadata (`idtyp`, `scp`, `roles`, `azp`, `appid`, `oid`, `sub`, `tid`, `aud`, `xms_sub_fct`, `xms_act_fct`, `xms_par_app_azp`, `iat`, `exp`, `expiresAt`).
- `redactSecrets(text, secrets)` replaces known secret values, 3-part JWTs (`[REDACTED_JWT]`), 5-part JWEs (`[REDACTED_JWE]`), and opaque Entra refresh tokens (`[REDACTED_RT]`) before logging errors.

### Headless regression suite (`scripts/verify-identities.mjs`)

Run the full suite—or target specific tests—and write a clean, token-free JSON report alongside a `TelemetryLedger` summary. Pass `--seed-manifest <path>` (or let the script auto-load `data/seed-manifest.json` when present) to probe `Alice-Private-Draft-Budget.md` directly via `fetch` alongside the live `ask` probes:

```bash
npm run verify -- --env-file .env.test --seed-manifest data/seed-manifest.json --out data/verify-results.json
# Or run only the unattended refresh-token and Agent User checks:
npm run verify -- --env-file .env.test --only T3,T7 --out data/verify-results.json
```

`T3` and `T7` classify cleanly as `"verified_billed"` (when `initialize`, `retrieve`, `fetch`, and `ask` all return HTTP `200` with `isError !== true`, and `T7` does not leak the private canary), `"auth_verified_no_policy"` (when `initialize` returns HTTP `200` but data tools hit `NoPolicy`), or `"failed"` (on unexpected errors or a `T7` private-canary leak). The process exits with code `1` whenever `T2` or `T8` is not rejected with HTTP `401`, `T3` or `T7` ends with `"failed"`, or `T7` leaks the private canary.

| Test | Identity & flow | What it proves |
|---|---|---|
| `T1` | Public-client delegated token (when `PUBLIC_CLIENT_ID` + `PUBLIC_VAULT_PATH` are set) | Baseline interactive delegated access to Work IQ MCP (`retrieve`, `fetch`, `ask`) |
| `T2` | App-only `client_credentials` token | Proves Work IQ MCP refuses pure app-only calls with HTTP `401` |
| `T3` | Confidential client + `EncryptedTokenVault` refresh token (2 unattended cycles) | Proves silent refresh rotation and full Work IQ MCP execution (`initialize`, `tools/list`, `list_agents`, `search_paths`, `get_schema`, `retrieve`, `fetch`, `ask`, and private-canary probes) |
| `T7` | Entra Agent User 3-hop `user_fic` flow (`xms_sub_fct=13`) | Proves unattended Agent User access to Work IQ MCP (`retrieve`, `fetch`, `ask`), Graph `/v1.0/me`, and strict private-canary ACL isolation (`Alice-Private-Draft-Budget.md` / `KESTREL-ALICE-PRIVATE-ONLY-7419`) |
| `T8` | Entra Agent Identity autonomous 2-hop app-only token | Proves Work IQ MCP refuses autonomous app-only Agent Identity calls with HTTP `401` |
| `T9` | Microsoft Graph Copilot Retrieval + Chat API via stored refresh token | Proves side-by-side Graph Copilot API behavior plus app-only refusal |

---

## Guardrails that keep Security and IT happy

Automation only earns trust from Security and IT when every shortcut stays off the table. Keep these five guardrails enforced across all agent workflows:

1. **Never weaken Security Defaults or Conditional Access.** Do not disable MFA, exclude admin accounts from Conditional Access, or enable legacy auth to make a script pass. Use RFC 6238 software TOTP on an isolated non-human test admin, or least-privilege app roles where Graph supports them.
2. **Enforce a hardcoded test-tenant allowlist in code.** Refuse to run bootstrap, seeding, or verification scripts unless `TENANT_ID` matches an explicit list of approved test tenant GUIDs. Add a fail-fast check at the top of any custom automation wrapper:

   ```mjs
   const ALLOWED_TEST_TENANTS = new Set([
     // Replace with your isolated test tenant GUID(s) — never add production tenant IDs
     "00000000-0000-0000-0000-000000000000",
   ]);

   if (!ALLOWED_TEST_TENANTS.has(process.env.TENANT_ID)) {
     console.error(`Refusing to run admin automation against non-allowlisted tenant: ${process.env.TENANT_ID ?? "(unset)"}`);
     process.exit(1);
   }
   ```

3. **Never print or commit tokens, passwords, TOTP seeds, or client secrets.** Keep `.env*` and `data/` gitignored, pass tokens through stdin (`--admin-token-stdin`, `--alice-token-stdin`), write secret files with mode `0600`, and emit only allowlisted metadata via `inspectTokenClaims`.
4. **Set a hard monthly Copilot Credits spending cap on every test tenant.** In **Microsoft 365 admin center → Copilot → Cost management**, bind a pay-as-you-go policy with a strict monthly cap (for example, **$25/month = 2,500 Copilot Credits**) before granting agents unattended access, and reconcile usage weekly with `npm run report`.
5. **Keep bootstrap credentials short-lived and delete temporary provisioners.** `scripts/bootstrap-tenant.mjs` caps the Provisioner secret at 7 days and backend/blueprint secrets at 90 days; pass `--cleanup-provisioner` as soon as the Agent User chain is ready (this also removes any cached Provisioner secret so a later re-run mints a fresh one) and rotate Entra client/blueprint secrets regularly with `--rotate-secrets` (`VAULT_ENCRYPTION_KEY` stays unchanged so existing encrypted vaults remain readable; rotating the vault key requires re-enrolling users or re-encrypting the vault file).

---

## Next step

Once your test tenant has a dedicated `agent-admin` account and Key Vault in place, run the four-step loop end to end:

```bash
npm run bootstrap -- --domain <your-test-tenant>.onmicrosoft.com --device-code --out-env .env.test --write-secrets --cleanup-provisioner
npm run seed -- --env-file .env.test --device-code
npm run enroll -- --env-file .env.test
npm run verify -- --env-file .env.test --out data/verify-results.json
```

When all active tests in `data/verify-results.json` pass and `Alice-Private-Draft-Budget.md` (`KESTREL-ALICE-PRIVATE-ONLY-7419`) remains invisible to the Entra Agent User, your test tenant is ready for unattended agent runs.

---

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="./assets/cit-logo-light.png">
    <source media="(prefers-color-scheme: light)" srcset="./assets/cit-logo-dark.png">
    <img alt="Customer Innovation Team — Built with customers, for what's next" src="./assets/cit-logo-dark.png" width="180">
  </picture>
</p>
