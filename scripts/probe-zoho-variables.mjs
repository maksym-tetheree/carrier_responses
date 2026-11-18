/**
 * Inspect CRM variable metadata so we can create org var `zoho`.
 * Prints names/types/groups only. Never prints values.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

async function token() {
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
  if (!data.access_token) throw new Error(`token http=${res.status}`);
  return { token: data.access_token, api: String(data.api_domain || "https://www.zohoapis.com").replace(/\/+$/, "") };
}

const { token: access, api } = await token();
const res = await fetch(`${api}/crm/v2/settings/variables`, {
  headers: { Authorization: `Zoho-oauthtoken ${access}` },
});
const data = await res.json();
const rows = data.variables || data.data || [];
console.log("variables", `http=${res.status}`, `n=${rows.length}`);
for (const row of rows) {
  const group = row.variable_group || {};
  console.log(
    "var",
    `api=${row.api_name || "-"}`,
    `type=${row.type || "-"}`,
    `source=${row.source || "-"}`,
    `group=${group.api_name || group.name || "-"}`,
    `group_id=${group.id ? "yes" : "no"}`,
    `has_value=${row.value ? "yes" : "no"}`,
  );
}
