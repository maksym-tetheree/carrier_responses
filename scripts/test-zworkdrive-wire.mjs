import { readFileSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const zoho = readFileSync(join(root, "src", "zoho.ts"), "utf8");
const config = readFileSync(join(root, "src", "config.ts"), "utf8");
const publicCfg = readFileSync(join(root, "public", "js", "config.js"), "utf8");

const checks = [
  [/loadClaimPdfAttachmentsFromCrmFunction/, zoho, "src/zoho.ts calls getclaimpdffiles CRM function"],
  [/invokeWorkdriveConnection/, zoho, "src/zoho.ts defines invokeWorkdriveConnection"],
  [/workdriveConnectionName\(\)/, zoho, "WorkDrive hops call workdriveConnectionName()"],
  [/DEFAULT_ZOHO_WORKDRIVE_CONNECTION\s*=\s*"zworkdrive"/, config, "default WorkDrive connection is zworkdrive"],
  [/__CARRIER_ZOHO_WORKDRIVE_CONNECTION__\s*=\s*"zworkdrive"/, publicCfg, "public config sets zworkdrive"],
];

let failed = false;
for (const [pattern, text, label] of checks) {
  if (!pattern.test(text)) {
    console.error(`FAIL: ${label}`);
    failed = true;
  } else {
    console.log(`OK: ${label}`);
  }
}

if (
  /invokeConnection\(zohoConnectionName\(\),\s*\{[^}]*workdrive\/api/i.test(zoho) ||
  /invokeConnection\(zohoConnectionName\(\),\s*\{[^}]*download-accl\.zoho/i.test(zoho)
) {
  console.error("FAIL: WorkDrive URLs must not use zdbconnection invoke");
  failed = true;
} else {
  console.log("OK: no WorkDrive invoke via zdbconnection in src/zoho.ts");
}

if (!/formatClaimPdfOversizeNote|claimPdfOversizeFromFunctionItem/i.test(zoho)) {
  console.error("FAIL: must handle getclaimpdffiles oversize (contentType error) responses");
  failed = true;
} else {
  console.log("OK: oversize PDF (contentType error) handling");
}

if (failed) process.exit(1);
console.log("zworkdrive wire checks passed.");
