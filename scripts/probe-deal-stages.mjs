/**
 * Live probe: Deal Claim_Stage / situational / Confidence for related claims.
 * Scalar fields and API names only. No tokens.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const CLAIMS = process.argv.slice(2);
const DEFAULT_CLAIMS = [
  "1039757",
  "1039755",
  "1039745",
  "1039722",
  "1039716",
  "1039712",
  "1039710",
  "1039704",
  "1039685",
  "1039444",
];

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
  if (value == null || value === "") return "";
  if (typeof value === "string" || typeof value === "number") return String(value);
  if (typeof value === "object") return String(value.name || value.Name || value.display_value || value.value || "");
  return "";
}

function stageish(record) {
  const out = {};
  for (const [key, value] of Object.entries(record || {})) {
    if (!/stage|situational|confidence|claim_number|deal_name/i.test(key)) continue;
    const text = pick(value);
    if (text) out[key] = text.slice(0, 80);
    else if (Object.prototype.hasOwnProperty.call(record, key)) out[key] = value == null ? "null" : "empty";
  }
  return out;
}

const token = await zohoToken();
const fields = await zoho(token, "GET", "/crm/v2/settings/fields?module=Deals");
const fieldRows = fields.data?.fields || [];
const named = fieldRows
  .filter((field) => /stage|situational|confidence|claim_number/i.test(`${field.api_name} ${field.field_label}`))
  .map((field) => `${field.api_name}|${field.field_label}|${field.data_type}`);
console.log(`fields status=${fields.status} n=${named.length}`);
for (const row of named) console.log("field", row);

const claims = CLAIMS.length ? CLAIMS : DEFAULT_CLAIMS;
let withStage = 0;
for (const claim of claims) {
  const searches = [
    `/crm/v2/Deals/search?criteria=${encodeURIComponent(`(Deal_Name:equals:${claim})`)}`,
    `/crm/v2/Deals/search?criteria=${encodeURIComponent(`(Claim_Number:equals:${claim})`)}`,
    `/crm/v2/Deals/search?word=${encodeURIComponent(claim)}`,
  ];
  let deal = null;
  let how = "";
  for (const path of searches) {
    const result = await zoho(token, "GET", path);
    const rows = result.data?.data || [];
    if (rows[0]?.id) {
      deal = rows[0];
      how = path.includes("Claim_Number") ? "claim_number" : path.includes("equals") ? "deal_name" : "word";
      break;
    }
  }
  if (!deal?.id) {
    console.log(`claim ${claim} deal=no`);
    continue;
  }
  const full = await zoho(
    token,
    "GET",
    `/crm/v2/Deals/${deal.id}?fields=id,Deal_Name,Claim_Number,Claim_Stage,new_situational_status,new_situational_status_code,claim_situational_status_code,Confidence`,
  );
  const record = (full.data?.data || [])[0] || deal;
  const stage = pick(record.Claim_Stage);
  if (stage) withStage += 1;
  console.log(
    `claim ${claim} how=${how} get=${full.status} stage=${stage || "-"} sit=${pick(record.new_situational_status) || "-"} conf=${pick(record.Confidence) || "-"} extra=${JSON.stringify(stageish(record))}`,
  );
}
console.log(`with_stage ${withStage}/${claims.length}`);
