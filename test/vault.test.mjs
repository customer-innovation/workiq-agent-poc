import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import { mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";
import { EncryptedTokenVault, parseEncryptionKey } from "../dist/src/auth.js";

const BASE_DIR = path.resolve(process.cwd(), "data", `.test-vault-${process.pid}`);

function makeTestDir(name) {
  const dir = path.join(BASE_DIR, `${name}-${crypto.randomBytes(4).toString("hex")}`);
  mkdirSync(dir, { recursive: true });
  return dir;
}

test.after(() => {
  rmSync(BASE_DIR, { recursive: true, force: true });
});

test("GivenValidHexAndBase64Keys_WhenParsed_parseEncryptionKey_Returns32BytesAndRejectsWeakKeys", () => {
  const hexKey = crypto.randomBytes(32).toString("hex");
  const b64Key = crypto.randomBytes(32).toString("base64");
  const unpaddedB64Key = b64Key.replace(/=+$/, "");
  assert.equal(parseEncryptionKey(hexKey).length, 32);
  assert.equal(parseEncryptionKey(b64Key).length, 32);
  assert.equal(parseEncryptionKey(unpaddedB64Key).length, 32);
  assert.throws(() => parseEncryptionKey("short-key"), /32-byte/);
  assert.throws(() => parseEncryptionKey(""), /32-byte/);
  assert.throws(() => parseEncryptionKey(`${b64Key}!!!!`), /32-byte/);
  assert.throws(() => parseEncryptionKey(`!@#${b64Key.slice(0, 40)}!@#`), /32-byte/);
});

test("GivenRefreshToken_WhenStoredAndReloaded_EncryptedTokenVault_EncryptsOnDiskWith0600Mode", () => {
  const dir = makeTestDir("roundtrip");
  const vaultPath = path.join(dir, "vault.enc.json");
  const key = crypto.randomBytes(32).toString("hex");
  const secretRt = "0.ARoA_fake_refresh_token_value_should_not_appear_plaintext";

  const vault = new EncryptedTokenVault(vaultPath, key);
  const meta = vault.put({
    oid: "11111111-1111-1111-1111-111111111111",
    tenantId: "22222222-2222-2222-2222-222222222222",
    upn: "alice@contoso.com",
    refreshToken: secretRt,
    scopes: ["api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask", "offline_access"],
  });

  // Metadata must never include refreshToken.
  assert.equal("refreshToken" in meta, false);
  assert.equal(meta.oid, "11111111-1111-1111-1111-111111111111");

  // Raw file on disk must NOT contain the plaintext refresh token and must be 0600.
  const rawDisk = readFileSync(vaultPath, "utf8");
  assert.equal(rawDisk.includes(secretRt), false);
  const mode = statSync(vaultPath).mode & 0o777;
  assert.equal(mode, 0o600);

  // Fresh instance decrypts cleanly.
  const reloaded = new EncryptedTokenVault(vaultPath, key);
  const entry = reloaded.get("11111111-1111-1111-1111-111111111111");
  assert.equal(entry?.refreshToken, secretRt);
  assert.equal(entry?.refreshCount, 0);
  assert.deepEqual(reloaded.listOids(), ["11111111-1111-1111-1111-111111111111"]);
  assert.equal("refreshToken" in reloaded.listMetadata()[0], false);
});

test("GivenStoredToken_WhenRotatedTwice_EncryptedTokenVault_UpdatesTokenAndUsesFreshIvEachWrite", () => {
  const dir = makeTestDir("rotate");
  const vaultPath = path.join(dir, "vault.enc.json");
  const key = crypto.randomBytes(32).toString("hex");
  const vault = new EncryptedTokenVault(vaultPath, key);

  vault.put({
    oid: "oid-1",
    tenantId: "tid-1",
    refreshToken: "rt-initial",
    scopes: ["offline_access"],
  });
  const iv1 = JSON.parse(readFileSync(vaultPath, "utf8")).iv;

  vault.recordRefresh("oid-1", "rt-rotated-1");
  const iv2 = JSON.parse(readFileSync(vaultPath, "utf8")).iv;
  assert.notEqual(iv1, iv2);

  vault.recordRefresh("oid-1", "rt-rotated-2");
  const entry = vault.get("oid-1");
  assert.equal(entry?.refreshToken, "rt-rotated-2");
  assert.equal(entry?.refreshCount, 2);
});

test("GivenEncryptedVault_WhenTamperedOrWrongKey_EncryptedTokenVault_ThrowsAuthFailure", () => {
  const dir = makeTestDir("tamper");
  const vaultPath = path.join(dir, "vault.enc.json");
  const keyA = crypto.randomBytes(32).toString("hex");
  const keyB = crypto.randomBytes(32).toString("hex");

  const vaultA = new EncryptedTokenVault(vaultPath, keyA);
  vaultA.put({
    oid: "oid-1",
    tenantId: "tid-1",
    refreshToken: "rt-secret",
    scopes: ["offline_access"],
  });

  // Wrong key fails GCM authentication.
  const vaultB = new EncryptedTokenVault(vaultPath, keyB);
  assert.throws(() => vaultB.get("oid-1"));

  // Tampered ciphertext fails GCM authentication.
  const env = JSON.parse(readFileSync(vaultPath, "utf8"));
  const bytes = Buffer.from(env.ciphertext, "base64");
  bytes[0] ^= 0xff;
  env.ciphertext = bytes.toString("base64");
  writeFileSync(vaultPath, JSON.stringify(env), "utf8");
  assert.throws(() => vaultA.get("oid-1"));
});

test("GivenMissingVaultOrUnknownOid_WhenQueriedOrDeleted_EncryptedTokenVault_ReturnsEmptySafely", () => {
  const dir = makeTestDir("empty");
  const vault = new EncryptedTokenVault(path.join(dir, "nonexistent.enc.json"), crypto.randomBytes(32).toString("hex"));
  assert.equal(vault.get("missing"), undefined);
  assert.deepEqual(vault.listOids(), []);
  assert.equal(vault.delete("missing"), false);
});
