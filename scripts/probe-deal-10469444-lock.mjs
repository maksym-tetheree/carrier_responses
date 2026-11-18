/**
 * Inspect Deal 10469444 lock + whether this OAuth user can update it.
 * Prints codes only. No tokens.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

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
  if (!res.ok || !data.access_token) throw new Error(`zoho_token status=${res.status} keys=${Object.keys(data)}`);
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

function summary(label, result) {
  const rows = result.data?.data;
  const first = Array.isArray(rows) ? rows[0] : null;
  const code = first?.code || result.data?.code || "";
  const message = String(first?.message || result.data?.message || "").slice(0, 180);
  const id = first?.id || first?.details?.id || "";
  console.log(label, `http=${result.status}`, `code=${code || "-"}`, `id=${id ? "yes" : "no"}`, message);
}

const token = await zohoToken();
let deal = {};
const coql = await zoho(token, "POST", "/crm/v2/coql", {
  select_query: "select id, Deal_Name, Claim_Stage, new_situational_status from Deals where Deal_Name = '10469444' limit 1",
});
console.log("coql", `http=${coql.status}`, `n=${(coql.data?.data || []).length}`, `code=${coql.data?.code || "-"}`);
if ((coql.data?.data || [])[0]) deal = coql.data.data[0];
if (!deal.id) {
  const word = await zoho(token, "GET", "/crm/v2/Deals/search?word=10469444");
  console.log("word", `http=${word.status}`, `n=${(word.data?.data || []).length}`);
  deal = (word.data?.data || [])[0] || {};
}
const dealId = String(deal.id || "");
console.log(
  "deal",
  `id=${dealId ? "yes" : "no"}`,
  `stage=${deal.Claim_Stage || "-"}`,
  `sit=${deal.new_situational_status || deal.claim_situational_status_code || "-"}`,
);
if (!dealId) process.exit(1);

for (const version of ["v2", "v6", "v8"]) {
  const lock = await zoho(token, "GET", `/crm/${version}/Deals/${dealId}/Locking_Information__s`);
  const rows = lock.data?.data || [];
  console.log(
    `locking ${version}`,
    `http=${lock.status}`,
    `n=${rows.length}`,
    `code=${lock.data?.code || rows[0]?.code || "-"}`,
    `source=${rows[0]?.Lock_Source__s || "-"}`,
  );
}

const same = await zoho(token, "PUT", `/crm/v2/Deals/${dealId}`, {
  data: [{ Claim_Stage: deal.Claim_Stage || "Approved" }],
});
summary("same-value PUT", same);

const users = await zoho(token, "GET", "/crm/v2/users?type=CurrentUser");
const me = (users.data?.users || [])[0] || {};
console.log("oauth user", me.full_name ? "yes" : "no", `profile=${me.profile?.name || "-"}`);
