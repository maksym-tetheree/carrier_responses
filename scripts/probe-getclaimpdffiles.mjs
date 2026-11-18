/**
 * Probe CRM function getclaimpdffiles (GET + claimNumbers query param).
 * Usage: node scripts/probe-getclaimpdffiles.mjs [claimNumbers]
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const claimNumbers = String(process.argv[2] || "1046944").trim();
const zapikey =
  process.env.ZOHO_FUNCTION_ZAPIKEY ||
  "1003.48d19c43accd531998fb80ad6346a1c6.2066c78a100fe329b7c9eeb3ba668a54";
const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
const url = new URL(`${api}/crm/v7/functions/getclaimpdffiles/actions/execute`);
url.searchParams.set("auth_type", "apikey");
url.searchParams.set("zapikey", zapikey);
url.searchParams.set("claimNumbers", claimNumbers);

const res = await fetch(url, { method: "GET" });
const data = await res.json().catch(() => ({}));
console.log("status", res.status, "code", data.code);
const output = data?.details?.output;
let parsed = output;
if (typeof output === "string") {
  try {
    parsed = JSON.parse(output);
  } catch {
    parsed = output;
  }
}
const list = Array.isArray(parsed) ? parsed : parsed?.name ? [parsed] : [];
console.log("attachments", list.length);
for (const item of list) {
  const name = item?.name || "";
  const bytes = String(item?.contentBytes || "").length;
  const head = String(item?.contentBytes || "").slice(0, 8);
  console.log("file", { name, contentBytesLen: bytes, headB64: head });
}
if (!list.length) {
  console.log("raw", JSON.stringify(data).slice(0, 800));
  process.exit(1);
}
