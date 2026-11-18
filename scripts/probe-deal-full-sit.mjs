/**
 * Dump all Deal keys that look like status/stage for one Deal. No tokens.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const CLAIM = process.argv[2] || "1046823";

async function zohoToken() {
  const accounts = (process.env.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com").replace(/\/+$/, "");
  const res = await fetch(`${accounts}/oauth/v2/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      refresh_token: process.env.ZOHO_REFRESH_TOKEN || "",
      client_id: process.env.ZOHO_CLIENT_ID || "",
      client_secret: process.env.ZOHO_CLIENT_SECRET || "",
      grant_type: "refresh_token",
    }),
  });
  const data = await res.json();
  if (!res.ok || !data.access_token) throw new Error(`zoho_token status=${res.status}`);
  return data.access_token;
}

function apiBase() {
  return (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
}

async function zoho(token, method, path) {
  const res = await fetch(`${apiBase()}${path}`, {
    method,
    headers: { Authorization: `Zoho-oauthtoken ${token}` },
  });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, data };
}

function pick(value) {
  if (value == null || value === "") return value == null ? "null" : "empty";
  if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") return String(value).slice(0, 120);
  if (typeof value === "object") {
    return `${value.name || value.Name || value.display_value || value.value || "obj"}`.slice(0, 120);
  }
  return String(value);
}

const token = await zohoToken();
const search = await zoho(token, "GET", `/crm/v2/Deals/search?criteria=${encodeURIComponent(`(Deal_Name:equals:${CLAIM})`)}`);
const id = search.data?.data?.[0]?.id;
console.log(`search status=${search.status} id=${id ? "yes" : "no"}`);
if (!id) process.exit(0);
const full = await zoho(token, "GET", `/crm/v2/Deals/${id}`);
const record = (full.data?.data || [])[0] || {};
const keys = Object.keys(record).sort();
console.log(`full status=${full.status} keys=${keys.length}`);
for (const key of keys) {
  if (!/stage|situat|status|confidence|code|claim/i.test(key)) continue;
  console.log(`${key}=${pick(record[key])}`);
}

const fields = await zoho(token, "GET", "/crm/v2/settings/fields?module=Deals");
for (const field of fields.data?.fields || []) {
  if (!/situational|Claim_Stage/i.test(`${field.api_name} ${field.field_label}`)) continue;
  const opts = (field.pick_list_values || []).map((item) => item.display_value || item.actual_value).filter(Boolean);
  console.log(`picklist ${field.api_name} n=${opts.length} sample=${opts.slice(0, 12).join(" | ")}`);
}
