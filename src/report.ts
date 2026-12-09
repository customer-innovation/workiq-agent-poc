import path from "node:path";
import { fileURLToPath } from "node:url";
import { loadConfig, loadDotEnv, resolveEnvFileArg } from "./config.js";
import { formatTelemetryReport, summarizeTelemetry, TelemetryLedger } from "./telemetry.js";

function main(): void {
  loadDotEnv(resolveEnvFileArg());
  const cfg = loadConfig();
  const fileArgIndex = process.argv.indexOf("--file");
  const ledgerPath =
    fileArgIndex >= 0 && process.argv[fileArgIndex + 1]
      ? process.argv[fileArgIndex + 1]
      : cfg.telemetryPath;
  const asJson = process.argv.includes("--json");

  const ledger = new TelemetryLedger(ledgerPath);
  const summary = summarizeTelemetry(ledger.readAll());
  if (asJson) {
    console.log(JSON.stringify(summary, null, 2));
  } else {
    console.log(formatTelemetryReport(summary));
  }
}

if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))) {
  main();
}
