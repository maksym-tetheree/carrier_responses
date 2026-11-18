/**
 * Confirm CRM org vars ZOHO_CLIENT_ID / ZOHO_CLIENT_SECRET / ZOHO_REFRESH_TOKEN
 * exist, mint a token from those values, update Deal 1046944.
 * Prints codes only. Never prints secrets.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const NAMES = ["ZOHO_CLIENT_ID", "ZOHO_CLIENT_SECRET", "ZOHO_REFRESH_TOKEN"];

async function tokenFrom(fields) {
  const accounts = (process.env.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com").replace(/\/+$/, "");
  const res = await fetch(`${accounts}/oauth/v2/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      refresh_token: fields.refresh_token || "",
      client_id: fields.client_id || "",
      client_secret: fields.client_secret || "",
      grant_type: "refresh_token",
    }),
  });
  const data = await res.json();
  return {
    status: res.status,
    token: data.access_token || "",
    api: String(data.api_domain || process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, ""),
    error: data.error || "",
  };
}

const bootstrap = await tokenFrom({
  refresh_token: process.env.ZOHO_REFRESH_TOKEN || "",
  client_id: process.env.ZOHO_CLIENT_ID || "",
  client_secret: process.env.ZOHO_CLIENT_SECRET || "",
});
console.log("bootstrap token", `http=${bootstrap.status}`, `has_token=${bootstrap.token ? "yes" : "no"}`, `error=${bootstrap.error || "-"}`);
if (!bootstrap.token) process.exit(1);

const listRes = await fetch(`${bootstrap.api}/crm/v2/settings/variables`, {
  headers: { Authorization: `Zoho-oauthtoken ${bootstrap.token}` },
});
const list = await listRes.json();
const rows = list.variables || list.data || [];
const picked = {};
for (const name of NAMES) {
  const row = rows.find((item) => String(item.api_name || "").toLowerCase() === name.toLowerCase());
  picked[name] = row?.value ? String(row.value) : "";
  console.log(
    "org var",
    name,
    `present=${row ? "yes" : "no"}`,
    `type=${row?.type || "-"}`,
    `has_value=${picked[name] ? "yes" : "no"}`,
    `len=${picked[name].length}`,
  );
}
if (NAMES.some((name) => !picked[name])) process.exit(1);

const minted = await tokenFrom({
  client_id: picked.ZOHO_CLIENT_ID,
  client_secret: picked.ZOHO_CLIENT_SECRET,
  refresh_token: picked.ZOHO_REFRESH_TOKEN,
});
console.log("org-var token form", `http=${minted.status}`, `has_token=${minted.token ? "yes" : "no"}`, `error=${minted.error || "-"}`);
if (!minted.token) process.exit(1);

const accounts = (process.env.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com").replace(/\/+$/, "");
const query = new URLSearchParams({
  refresh_token: picked.ZOHO_REFRESH_TOKEN,
  client_id: picked.ZOHO_CLIENT_ID,
  client_secret: picked.ZOHO_CLIENT_SECRET,
  grant_type: "refresh_token",
}).toString();
const queryRes = await fetch(`${accounts}/oauth/v2/token?${query}`, { method: "POST" });
const queryData = await queryRes.json();
console.log("org-var token query", `http=${queryRes.status}`, `has_token=${queryData.access_token ? "yes" : "no"}`, `error=${queryData.error || "-"}`);
if (!queryData.access_token) process.exit(1);

const coqlRes = await fetch(`${minted.api}/crm/v2/coql`, {
  method: "POST",
  headers: { Authorization: `Zoho-oauthtoken ${minted.token}`, "Content-Type": "application/json" },
  body: JSON.stringify({
    select_query:
      "select id, Deal_Name, Claim_Stage, new_situational_status from Deals where Deal_Name = '1046944' limit 1",
  }),
});
const coql = await coqlRes.json();
const deal = (coql.data || [])[0] || {};
console.log("deal", `http=${coqlRes.status}`, `id=${deal.id ? "yes" : "no"}`, `stage=${deal.Claim_Stage || "-"}`);
if (!deal.id) process.exit(1);

const putRes = await fetch(`${minted.api}/crm/v2/Deals/${deal.id}`, {
  method: "PUT",
  headers: { Authorization: `Zoho-oauthtoken ${minted.token}`, "Content-Type": "application/json" },
  body: JSON.stringify({
    data: [
      {
        Claim_Stage: "Resubmitted",
        new_situational_status: "Escalated to Account Management",
        new_situational_status_code: "EAM",
      },
    ],
  }),
});
const put = await putRes.json();
const row = (put.data || [])[0] || {};
console.log("org-var PUT", `http=${putRes.status}`, `code=${row.code || put.code || "-"}`, String(row.message || put.message || "").slice(0, 80));
if (!/SUCCESS/i.test(String(row.code || ""))) process.exit(1);

const verifyRes = await fetch(`${minted.api}/crm/v2/Deals/${deal.id}?fields=Claim_Stage,new_situational_status`, {
  headers: { Authorization: `Zoho-oauthtoken ${minted.token}` },
});
const verify = await verifyRes.json();
const got = (verify.data || [])[0] || {};
const ok = String(got.Claim_Stage || "") === "Resubmitted";
console.log("verify", `http=${verifyRes.status}`, `stage=${got.Claim_Stage || "-"}`, `ok=${ok ? "yes" : "no"}`);
if (!ok) process.exit(1);

const zohoVar = rows.find((item) => String(item.api_name || "").toLowerCase() === "zoho");
if (zohoVar?.id) {
  let current = {};
  try {
    current = JSON.parse(String(zohoVar.value || "{}"));
  } catch {
    current = {};
  }
  const stored = {
    ...current,
    client_id: picked.ZOHO_CLIENT_ID,
    client_secret: picked.ZOHO_CLIENT_SECRET,
    refresh_token: picked.ZOHO_REFRESH_TOKEN,
    accounts_url: accounts,
    api_url: minted.api,
    access_token: minted.token,
    issued_at: Date.now(),
  };
  const saveRes = await fetch(`${minted.api}/crm/v2/settings/variables`, {
    method: "PUT",
    headers: { Authorization: `Zoho-oauthtoken ${minted.token}`, "Content-Type": "application/json" },
    body: JSON.stringify({ variables: [{ id: zohoVar.id, value: JSON.stringify(stored) }] }),
  });
  const save = await saveRes.json();
  const saveRow = (save.variables || save.data || [])[0] || {};
  console.log("store access_token on zoho var", `http=${saveRes.status}`, `code=${saveRow.code || save.code || "-"}`);
}

console.log("OK org variables minted bearer and updated 1046944");
