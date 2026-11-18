/**
 * Field-by-field PUT of the remaining StageMapping / updater keys on 1046944.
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
  return { status: res.status, data: await res.json().catch(() => ({})) };
}

const token = await zohoToken();
const coql = await zoho(token, "POST", "/crm/v2/coql", {
  select_query: "select id, Deal_Name from Deals where Deal_Name = '1046944' limit 1",
});
const deal = (coql.data?.data || [])[0] || {};
if (!deal.id) {
  console.log("deal missing");
  process.exit(1);
}

const fields = {
  suspense_process_type: "SU",
  suspense_process_type_definition: "Suspense",
  suspense_party_responder: "CL",
  suspense_party_responder_definition: "Client",
  new_suspense_party_responder: "Client",
  Updated_By: "maksym.k@tetheree.com",
  uts_pid: "1",
};

for (const [key, value] of Object.entries(fields)) {
  const one = await zoho(token, "PUT", `/crm/v2/Deals/${deal.id}`, { data: [{ [key]: value }] });
  const row = one.data?.data?.[0] || {};
  console.log(
    key,
    `http=${one.status}`,
    `code=${row.code || one.data?.code || "-"}`,
    `api=${row.details?.api_name || one.data?.details?.api_name || "-"}`,
    `type=${row.details?.expected_data_type || "-"}`,
    String(row.message || one.data?.message || "").slice(0, 120),
  );
}
