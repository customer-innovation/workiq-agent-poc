import test from "node:test";
import assert from "node:assert/strict";
import { buildEnrollmentUrl, inspectTokenClaims, redactSecrets } from "../dist/src/auth.js";
import { loadConfig } from "../dist/src/config.js";

function makeFakeJwt(payload) {
  const header = Buffer.from(JSON.stringify({ alg: "RS256", typ: "JWT" })).toString("base64url");
  const body = Buffer.from(JSON.stringify(payload)).toString("base64url");
  return `${header}.${body}.fake_signature_bytes_must_never_leak`;
}

test("GivenEntraAccessToken_WhenInspected_inspectTokenClaims_ProjectsOnlyAllowlistedMetadata", () => {
  const jwt = makeFakeJwt({
    idtyp: "user",
    scp: "WorkIQAgent.Ask WorkIQ.Read",
    azp: "11111111-1111-1111-1111-111111111111",
    oid: "22222222-2222-2222-2222-222222222222",
    tid: "33333333-3333-3333-3333-333333333333",
    aud: "fdcc1f02-fc51-4226-8753-f668596af7f7",
    xms_sub_fct: [13],
    xms_act_fct: [11],
    xms_par_app_azp: "44444444-4444-4444-4444-444444444444",
    exp: 1800000000,
    unique_name: "private-user@contoso.example",
    ipaddr: "10.1.2.3",
    custom_secret: "should-never-appear",
  });

  const claims = inspectTokenClaims(jwt);
  assert.equal(claims.idtyp, "user");
  assert.equal(claims.scp, "WorkIQAgent.Ask WorkIQ.Read");
  assert.equal(claims.azp, "11111111-1111-1111-1111-111111111111");
  assert.equal(claims.oid, "22222222-2222-2222-2222-222222222222");
  assert.equal(claims.tid, "33333333-3333-3333-3333-333333333333");
  assert.deepEqual(claims.xms_sub_fct, [13]);
  assert.deepEqual(claims.xms_act_fct, [11]);
  assert.equal(claims.xms_par_app_azp, "44444444-4444-4444-4444-444444444444");
  assert.equal(claims.exp, 1800000000);
  assert.equal(typeof claims.expiresAt, "string");

  // Non-allowlisted fields and raw JWT signature must be absent.
  const serialized = JSON.stringify(claims);
  assert.equal(serialized.includes("fake_signature"), false);
  assert.equal(serialized.includes("private-user"), false);
  assert.equal(serialized.includes("should-never-appear"), false);
  assert.equal("unique_name" in claims, false);
});

test("GivenEntraV2SpaceSeparatedFacetStrings_WhenInspected_inspectTokenClaims_ParsesAgentFacets", () => {
  // Real Entra v2 Agent User tokens emit xms_sub_fct="3 13" and xms_act_fct="3 9 11" as strings.
  const jwt = makeFakeJwt({
    idtyp: "user",
    scp: "WorkIQAgent.Ask",
    azp: "55555555-5555-5555-5555-555555555555",
    oid: "66666666-6666-6666-6666-666666666666",
    tid: "33333333-3333-3333-3333-333333333333",
    xms_sub_fct: "3 13",
    xms_act_fct: "3 9 11",
    xms_par_app_azp: "77777777-7777-7777-7777-777777777777",
    exp: 1800000000,
  });
  const claims = inspectTokenClaims(jwt);
  assert.deepEqual(claims.xms_sub_fct, [3, 13]);
  assert.deepEqual(claims.xms_act_fct, [3, 9, 11]);
});

test("GivenMalformedJwt_WhenInspected_inspectTokenClaims_ThrowsError", () => {
  assert.throws(() => inspectTokenClaims(""), /non-empty/);
  assert.throws(() => inspectTokenClaims("not-a-jwt"), /three dot-separated/);
  assert.throws(() => inspectTokenClaims("a.!!!.c"));
});

test("GivenLogLineWithJwtJweRefreshTokenAndClientSecret_WhenRedacted_redactSecrets_RemovesAllSecrets", () => {
  const jwt = makeFakeJwt({ oid: "u1" });
  const jweHeader = Buffer.from(JSON.stringify({ alg: "RSA-OAEP", enc: "A256GCM" })).toString("base64url");
  const jwe = `${jweHeader}.encKeyBytesHere123.ivBytesHere123.cipherTextPayload123456.authTagBytes123`;
  const rt0 = "0.ARoA_fake_entra_refresh_token_value_should_never_leak_12345";
  const rt1 = "1.ATwA.fake_entra_v2_refresh_token_value_should_never_leak_999";
  const secret = "super-secret-client-value-99";
  const cleaned = redactSecrets(
    `Authorization: Bearer ${jwt} jwe=${jwe} rt0=${rt0} rt1=${rt1} secret=${secret}`,
    [secret],
  );
  assert.equal(cleaned.includes(jwt), false);
  assert.equal(cleaned.includes(jwe), false);
  assert.equal(cleaned.includes("cipherTextPayload123456"), false);
  assert.equal(cleaned.includes(rt0), false);
  assert.equal(cleaned.includes(rt1), false);
  assert.equal(cleaned.includes(secret), false);
  assert.ok(cleaned.includes("[REDACTED_JWT]"));
  assert.ok(cleaned.includes("[REDACTED_JWE]"));
  assert.ok(cleaned.includes("[REDACTED_RT]"));
  assert.ok(cleaned.includes("[REDACTED]"));
});

test("GivenEscapedNewlinesInBlueprintPem_WhenLoaded_loadConfig_UnescapesPemNewlines", () => {
  const cfg = loadConfig({
    TENANT_ID: "t1",
    CLIENT_ID: "c1",
    AGENT_BLUEPRINT_APP_ID: "bp1",
    AGENT_IDENTITY_APP_ID: "ai1",
    AGENT_USER_OBJECT_ID: "au1",
    AGENT_BLUEPRINT_PRIVATE_KEY_PEM: "-----BEGIN PRIVATE KEY-----\\nLINE1\\n-----END PRIVATE KEY-----",
    AGENT_BLUEPRINT_CERT_THUMBPRINT_SHA256: "thumb-1",
  });
  assert.equal(
    cfg.agentUser?.blueprintPrivateKeyPem,
    "-----BEGIN PRIVATE KEY-----\nLINE1\n-----END PRIVATE KEY-----",
  );
  assert.equal(cfg.agentUser?.blueprintCertThumbprintSha256, "thumb-1");
});

test("GivenTenantAndClient_WhenBuilt_buildEnrollmentUrl_IncludesPkceAndOfflineAccess", () => {
  const req = buildEnrollmentUrl({
    tenantId: "tenant-123",
    clientId: "client-456",
    redirectUri: "http://localhost:8788/auth/callback",
  });
  const parsed = new URL(req.url);
  assert.equal(parsed.pathname, "/tenant-123/oauth2/v2.0/authorize");
  assert.equal(parsed.searchParams.get("client_id"), "client-456");
  assert.equal(parsed.searchParams.get("code_challenge_method"), "S256");
  assert.equal(parsed.searchParams.get("code_challenge"), req.challenge);
  assert.ok(parsed.searchParams.get("scope")?.includes("api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask"));
  assert.ok(parsed.searchParams.get("scope")?.includes("offline_access"));
  assert.ok(parsed.searchParams.get("scope")?.includes("User.Read"));
});
