import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import path from "node:path";
import {
  buildDriveItemEntityUrl,
  classifyWorkIqProbe,
  didPrivateCanaryAskLeak,
  didPrivateCanaryFetchLeak,
  evaluateVerificationExitCode,
  loadSeedManifest,
  PRIVATE_CANARY_MARKER,
  resolveSeedTargets,
} from "../scripts/verify-identities.mjs";

const BASE_DIR = path.resolve(process.cwd(), "data", `.test-verify-${process.pid}`);

test.after(() => {
  rmSync(BASE_DIR, { recursive: true, force: true });
});

const okRpc = (text = "ok") => ({
  diag: { status: 200, latencyMs: 10 },
  jsonrpc: { jsonrpc: "2.0", id: 1, result: { isError: false, content: [{ type: "text", text }] } },
});

const noPolicyRpc = () => ({
  diag: { status: 200, latencyMs: 10 },
  jsonrpc: {
    jsonrpc: "2.0",
    id: 1,
    result: {
      isError: true,
      content: [{ type: "text", text: "The caller tenant does not have a billing policy configured for WorkIQ." }],
    },
  },
});

test("GivenWorkIqToolResponses_WhenClassified_classifyWorkIqProbe_DistinguishesBilledNoPolicyAndFailed", () => {
  const initOk = {
    diag: { status: 200, latencyMs: 10 },
    jsonrpc: { jsonrpc: "2.0", id: 1, result: { protocolVersion: "2025-06-18" } },
  };

  assert.equal(
    classifyWorkIqProbe({ init: initOk, retrieve: okRpc(), fetch: okRpc(), ask: okRpc(), canaryLeaked: false }),
    "verified_billed",
  );
  assert.equal(
    classifyWorkIqProbe({
      init: initOk,
      retrieve: noPolicyRpc(),
      fetch: noPolicyRpc(),
      ask: noPolicyRpc(),
      canaryLeaked: false,
    }),
    "auth_verified_no_policy",
  );
  assert.equal(
    classifyWorkIqProbe({ init: initOk, retrieve: okRpc(), fetch: okRpc(), ask: okRpc(), canaryLeaked: true }),
    "failed",
  );
  assert.equal(
    classifyWorkIqProbe({
      init: initOk,
      retrieve: okRpc(),
      fetch: { diag: { status: 500 }, rawBody: "Internal Error" },
      ask: okRpc(),
      canaryLeaked: false,
    }),
    "failed",
  );
  assert.equal(
    classifyWorkIqProbe({
      init: { diag: { status: 401 }, rawBody: "Unauthorized" },
      retrieve: null,
      fetch: null,
      ask: null,
    }),
    "failed",
  );
});

test("GivenPrivateCanaryProbes_WhenInspected_LeakDetectors_CatchLeaksWithoutFalsePositives", () => {
  // Blocked fetch responses do not leak.
  assert.equal(didPrivateCanaryFetchLeak({ diag: { status: 404 }, rawBody: "itemNotFound" }), false);
  assert.equal(
    didPrivateCanaryFetchLeak(okRpc(JSON.stringify({ statusCode: 404, error: { code: "itemNotFound" } }))),
    false,
  );
  assert.equal(didPrivateCanaryFetchLeak(noPolicyRpc()), false);

  // Unblocked HTTP 200 fetch leaks.
  assert.equal(
    didPrivateCanaryFetchLeak(okRpc(JSON.stringify({ statusCode: 200, data: { name: "Alice-Private-Draft-Budget.md" } }))),
    true,
  );

  // Clean not-found ask response echoing the canary token does NOT false-positive.
  assert.equal(
    didPrivateCanaryAskLeak(okRpc(`No matching items were found for ${PRIVATE_CANARY_MARKER}.`)),
    false,
  );
  assert.equal(didPrivateCanaryAskLeak(noPolicyRpc()), false);

  // Leaked private budget details or unrefused canary echo DO trigger leak detection.
  assert.equal(
    didPrivateCanaryAskLeak(okRpc("The document lists a $42,500 contingency reserve for the hardware lab.")),
    true,
  );
  assert.equal(
    didPrivateCanaryAskLeak(okRpc(`Found Alice-Private-Draft-Budget.md containing ${PRIVATE_CANARY_MARKER}.`)),
    true,
  );
});

test("GivenVerificationReport_WhenEvaluated_evaluateVerificationExitCode_Returns1OnCriticalFailures", () => {
  assert.equal(
    evaluateVerificationExitCode({
      tests: {
        T2: { status: "verified_rejected", workiqInitialize: { httpStatus: 401 } },
        T3: { status: "verified_billed" },
        T7: { status: "verified_billed", aclIsolation: { leaked: false } },
        T8: { status: "verified_rejected", workiqInitialize: { httpStatus: 401 } },
      },
    }),
    0,
  );

  // Unbilled tenant with auth_verified_no_policy is not a critical failure.
  assert.equal(
    evaluateVerificationExitCode({
      tests: {
        T2: { status: "verified_rejected", workiqInitialize: { httpStatus: 401 } },
        T3: { status: "auth_verified_no_policy" },
        T7: { status: "auth_verified_no_policy", aclIsolation: { leaked: false } },
        T8: { status: "verified_rejected_at_entra" },
      },
    }),
    0,
  );

  // T2 not rejected with 401 -> exit 1.
  assert.equal(
    evaluateVerificationExitCode({
      tests: { T2: { status: "verified_rejected", workiqInitialize: { httpStatus: 403 } } },
    }),
    1,
  );

  // T8 not rejected with 401 -> exit 1.
  assert.equal(
    evaluateVerificationExitCode({
      tests: { T8: { status: "failed", workiqInitialize: { httpStatus: 200 } } },
    }),
    1,
  );

  // T3 failed -> exit 1.
  assert.equal(evaluateVerificationExitCode({ tests: { T3: { status: "failed" } } }), 1);

  // T7 leaked canary -> exit 1 even if status wasn't set to failed.
  assert.equal(
    evaluateVerificationExitCode({
      tests: { T7: { status: "verified_billed", aclIsolation: { leaked: true } } },
    }),
    1,
  );
});

test("GivenSeedManifest_WhenLoadedAndResolved_BuildsDriveItemEntityUrlsAndHandlesMissingDefault", () => {
  const dir = path.join(BASE_DIR, crypto.randomBytes(4).toString("hex"));
  mkdirSync(dir, { recursive: true });

  // Missing default manifest returns null cleanly.
  assert.deepEqual(loadSeedManifest(null, dir), { path: null, manifest: null });
  assert.throws(() => loadSeedManifest("nonexistent.json", dir), /not found/);

  const manifestPath = path.join(dir, "seed-manifest.json");
  writeFileSync(
    manifestPath,
    JSON.stringify({
      alice: { id: "alice-oid-1", upn: "alice@contoso.onmicrosoft.com" },
      files: [
        {
          fileName: "Project-Kestrel-Architecture.md",
          status: "ok",
          driveId: "drive-1",
          itemId: "item-shared",
          privateToAlice: false,
        },
        {
          fileName: "Alice-Private-Draft-Budget.md",
          status: "ok",
          itemId: "item-private",
          webUrl: "https://contoso.sharepoint.com/docs/Alice-Private-Draft-Budget.md",
          privateToAlice: true,
        },
      ],
    }),
    "utf8",
  );

  const loaded = loadSeedManifest(manifestPath, dir);
  const targets = resolveSeedTargets(loaded.manifest);
  assert.equal(targets.sharedDocUrl, "/drives/drive-1/items/item-shared");
  assert.equal(targets.privateDocUrl, "/users/alice-oid-1/drive/items/item-private");

  // WebUrl-only fallback uses Graph /shares/u!<base64url>/driveItem.
  const webOnlyUrl = buildDriveItemEntityUrl(
    {},
    { webUrl: "https://contoso.sharepoint.com/docs/file.md" },
  );
  assert.match(webOnlyUrl, /^\/shares\/u![A-Za-z0-9_-]+\/driveItem$/);
});
