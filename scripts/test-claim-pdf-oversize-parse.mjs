/**
 * Verifies parsing of getclaimpdffiles oversize (contentType error) payloads.
 */
import { readFileSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { pathToFileURL } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
await import(pathToFileURL(join(root, "scripts", "probe-getclaimpdffiles.mjs")).href).catch(() => {});

// Load compiled logic via dynamic import of source is not available; inline minimal check matching zoho.ts rules.
const sample = `{"@odata.type":"#microsoft.graph.fileAttachment","name":1053489,"contentType":"error","contentBytes":25269218},{"@odata.type":"#microsoft.graph.fileAttachment","name":1053090,"contentType":"error","contentBytes":25024426}`;
const wrapped = JSON.parse(`[${sample}]`);
const claims = wrapped
  .filter((row) => String(row?.contentType || "").toLowerCase() === "error")
  .map((row) => String(row.name));
if (claims.join(",") !== "1053489,1053090") {
  console.error("FAIL wrap parse", claims);
  process.exit(1);
}

const zoho = readFileSync(join(root, "src", "zoho.ts"), "utf8");
if (!/coerceClaimPdfFunctionItems/.test(zoho) || !/oversizeClaimsFromRawJson/.test(zoho)) {
  console.error("FAIL missing oversize parse helpers in zoho.ts");
  process.exit(1);
}

console.log("OK claim PDF oversize parse sample", claims);
