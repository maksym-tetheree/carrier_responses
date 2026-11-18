/**
 * Generate a Zoho bearer token, then same-value PUT Deal 1046944.
 * Prints codes only. Never prints tokens.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

function apiBase() {
  return (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
}

function accountsBase() {
  return (process.env.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com").replace(/\/+$/, "");
}

async function zohoToken() {
  const res = await fetch(`${accountsBase()}/oauth/v2/token`, {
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
  const token = String(data.access_token || "");
  console.log(
    "token",
    `http=${res.status}`,
    `has_token=${token ? "yes" : "no"}`,
    `type=${data.token_type || "-"}`,
    `expires=${data.expires_in || "-"}`,
    `api_domain=${data.api_domain || "-"}`,
    `error=${data.error || "-"}`,
  );
  if (!token) throw new Error("no access_token");
  return { token, api: String(data.api_domain || apiBase()).replace(/\/+$/, "") };
}

async function zoho(token, api, method, path, body) {
  const res = await fetch(`${api}${path}`, {
    method,
    headers: {
      Authorization: `Zoho-oauthtoken ${token}`,
      ...(body ? { "Content-Type": "application/json" } : {}),
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  return { status: res.status, data: await res.json().catch(() => ({})) };
}

const { token, api } = await zohoToken();
const me = await zoho(token, api, "GET", "/crm/v2/users?type=CurrentUser");
const user = (me.data?.users || [])[0] || {};
console.log("user", `http=${me.status}`, `profile=${user.profile?.name || "-"}`, `name=${user.full_name ? "yes" : "no"}`);

const vars = await zoho(token, api, "GET", "/crm/v2/settings/variables");
const names = (vars.data?.variables || []).map((row) => row.api_name || row.name).filter(Boolean);
console.log("variables", `http=${vars.status}`, `n=${names.length}`, names.includes("zoho") ? "zoho=yes" : "zoho=no", names.includes("graph") ? "graph=yes" : "graph=no");

const coql = await zoho(token, api, "POST", "/crm/v2/coql", {
  select_query:
    "select id, Deal_Name, Claim_Stage, new_situational_status from Deals where Deal_Name = '1046944' limit 1",
});
const deal = (coql.data?.data || [])[0] || {};
console.log("deal", `http=${coql.status}`, `id=${deal.id ? "yes" : "no"}`, `stage=${deal.Claim_Stage || "-"}`);
if (!deal.id) process.exit(1);

const put = await zoho(token, api, "PUT", `/crm/v2/Deals/${deal.id}`, {
  data: [{ Claim_Stage: deal.Claim_Stage || "Acknowledged" }],
});
const row = put.data?.data?.[0] || {};
console.log("put", `http=${put.status}`, `code=${row.code || put.data?.code || "-"}`, String(row.message || "").slice(0, 80));
if (!/SUCCESS/i.test(String(row.code || ""))) process.exit(1);
console.log("OK bearer Deal update");
