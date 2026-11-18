/**
 * Inspect CRM Email History / Claim Emails for deal 1004819.
 * Scalar fields and counts only. No tokens or file bytes.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const CLAIM = "1004819";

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

async function zoho(token, method, path, body) {
  const res = await fetch(`${apiBase()}${path}`, {
    method,
    headers: {
      Authorization: `Zoho-oauthtoken ${token}`,
      ...(body ? { "Content-Type": "application/json" } : {}),
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, data };
}

function scalars(record) {
  const out = {};
  for (const [key, value] of Object.entries(record || {})) {
    if (value == null || value === "") continue;
    if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
      out[key] = String(value).replace(/\s+/g, " ").trim().slice(0, 160);
      continue;
    }
    if (typeof value === "object") {
      const rec = value;
      const name = rec.name || rec.Name || rec.api_name;
      const id = rec.id;
      if (name || id) out[key] = `${name || ""}/${id || ""}`.slice(0, 160);
    }
  }
  return out;
}

const token = await zohoToken();
const dealSearch = await zoho(token, "GET", `/crm/v2/Deals/search?criteria=${encodeURIComponent(`(Deal_Name:equals:${CLAIM})`)}`);
const deal = (dealSearch.data?.data || [])[0] || {};
const dealId = String(deal.id || "");
console.log(`deal status=${dealSearch.status} id=${dealId ? "yes" : "no"} name=${deal.Deal_Name || ""}`);

const claimEmails = await zoho(token, "GET", `/crm/v2/Deals/${dealId}/Claim_Emails18?per_page=20`);
const rows = claimEmails.data?.data || [];
console.log(`Claim_Emails18 status=${claimEmails.status} n=${rows.length}`);
for (const row of rows) {
  console.log("claim_email", JSON.stringify(scalars(row)));
  const emailId = row.Claims_Emails?.id || row.Claims_Emails_Connection?.id;
  if (emailId) {
    for (const moduleName of ["Claim_Emails", "Claims_Emails", "Emails", "Emails_History"]) {
      const rec = await zoho(token, "GET", `/crm/v2/${moduleName}/${emailId}`);
      const item = (rec.data?.data || [])[0];
      console.log(`  lookup ${moduleName} status=${rec.status} n=${item ? 1 : 0}`, item ? JSON.stringify(scalars(item)) : rec.data?.code || rec.data?.message || "");
    }
  }
}

for (const name of ["Emails_History", "Email_Attachments", "Claims_Emails_Connection", "Claim_Emails"]) {
  const fields = await zoho(token, "GET", `/crm/v2/settings/fields?module=${encodeURIComponent(name)}`);
  const fieldNames = (fields.data?.fields || []).map((f) => f.api_name).slice(0, 60);
  console.log(`fields ${name} status=${fields.status} n=${fieldNames.length} ${fieldNames.join(",")}`);
}

const history = await zoho(token, "GET", `/crm/v2/Deals/${dealId}/Emails_History?per_page=20`);
console.log(
  `Emails_History related status=${history.status} code=${history.data?.code || ""} msg=${String(history.data?.message || "").slice(0, 180)} n=${(history.data?.data || []).length}`,
);

const historySearch = await zoho(token, "GET", `/crm/v2/Emails_History/search?word=${encodeURIComponent(CLAIM)}`);
const historyRows = historySearch.data?.data || [];
console.log(`Emails_History search status=${historySearch.status} n=${historyRows.length} code=${historySearch.data?.code || ""}`);
for (const row of historyRows.slice(0, 8)) console.log("history", JSON.stringify(scalars(row)));

const attachments = await zoho(token, "GET", `/crm/v2/Email_Attachments/search?word=${encodeURIComponent(CLAIM)}`);
const attRows = attachments.data?.data || [];
console.log(`Email_Attachments search status=${attachments.status} n=${attRows.length} code=${attachments.data?.code || ""}`);
for (const row of attRows.slice(0, 8)) console.log("attach", JSON.stringify(scalars(row)));

const connection = await zoho(token, "GET", `/crm/v2/Claims_Emails_Connection/search?word=${encodeURIComponent(CLAIM)}`);
const connRows = connection.data?.data || [];
console.log(`Claims_Emails_Connection search status=${connection.status} n=${connRows.length}`);
for (const row of connRows.slice(0, 8)) console.log("conn", JSON.stringify(scalars(row)));

const claimEmailMod = await zoho(token, "GET", `/crm/v2/Claim_Emails/search?word=${encodeURIComponent(CLAIM)}`);
const ceRows = claimEmailMod.data?.data || [];
console.log(`Claim_Emails search status=${claimEmailMod.status} n=${ceRows.length} code=${claimEmailMod.data?.code || ""}`);
for (const row of ceRows.slice(0, 8)) console.log("ce", JSON.stringify(scalars(row)));

if (rows[0]?.id) {
  const attachmentsOnRow = await zoho(token, "GET", `/crm/v2/Claim_Emails/${rows[0].id}/Attachments`);
  console.log(
    `Claim_Emails first attachments status=${attachmentsOnRow.status} n=${(attachmentsOnRow.data?.data || []).length} code=${attachmentsOnRow.data?.code || ""}`,
  );
}
