/**
 * Probe situational picklists for specific claims. No tokens.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const CLAIMS = process.argv.slice(2);
const FIELDS = [
  "id",
  "Deal_Name",
  "claim_number",
  "Claim_Stage",
  "new_situational_status",
  "new_situational_status_code",
  "claim_situational_status_code",
  "claim_situational_status_code_definition",
  "Confidence",
].join(",");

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

const token = await zohoToken();
for (const claim of CLAIMS) {
  const paths = [
    ["name", `/crm/v2/Deals/search?criteria=${encodeURIComponent(`(Deal_Name:equals:${claim})`)}`],
    ["claim_number", `/crm/v2/Deals/search?criteria=${encodeURIComponent(`(claim_number:equals:${claim})`)}`],
    ["starts", `/crm/v2/Deals/search?criteria=${encodeURIComponent(`(Deal_Name:starts_with:${claim})`)}`],
    ["word", `/crm/v2/Deals/search?word=${encodeURIComponent(claim)}`],
  ];
  let deal = null;
  let how = "";
  for (const [label, path] of paths) {
    const result = await zoho(token, "GET", path);
    const rows = result.data?.data || [];
    const match = rows.find((row) => String(row.Deal_Name || "").startsWith(claim) || String(row.claim_number || "") === claim) || rows[0];
    console.log(
      `search ${claim} ${label} status=${result.status} n=${rows.length} names=${rows
        .slice(0, 5)
        .map((row) => row.Deal_Name || "")
        .join("|")}`,
    );
    if (match?.id) {
      deal = match;
      how = label;
      if (label === "name" || label === "claim_number") break;
    }
  }
  if (!deal?.id) {
    console.log(`claim ${claim} deal=no`);
    continue;
  }
  const full = await zoho(token, "GET", `/crm/v2/Deals/${deal.id}?fields=${FIELDS}`);
  const record = (full.data?.data || [])[0] || {};
  console.log(
    JSON.stringify({
      claim,
      how,
      get: full.status,
      name: record.Deal_Name || "",
      stage: pick(record.Claim_Stage) || "-",
      new_sit: pick(record.new_situational_status) || "-",
      new_code: pick(record.new_situational_status_code) || "-",
      sit_code: pick(record.claim_situational_status_code) || "-",
      sit_def: pick(record.claim_situational_status_code_definition) || "-",
    }),
  );
}
