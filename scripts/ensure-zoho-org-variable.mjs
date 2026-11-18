/**
 * Create CRM Organization Variable `zoho` (textarea, Admin group) if missing.
 * Value is JSON OAuth settings. Never prints secrets.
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
const listed = await fetch(`${api}/crm/v2/settings/variables`, {
  headers: { Authorization: `Zoho-oauthtoken ${access}` },
});
const listData = await listed.json();
const rows = listData.variables || listData.data || [];
const existing = rows.find((row) => String(row.api_name || "").toLowerCase() === "zoho");
const graph = rows.find((row) => String(row.api_name || "").toLowerCase() === "graph");
const group = graph?.variable_group || { api_name: "Admin" };
console.log("existing", existing ? "yes" : "no", `group=${group.api_name || "-"}`);

const value = JSON.stringify({
  client_id: process.env.ZOHO_CLIENT_ID || "",
  client_secret: process.env.ZOHO_CLIENT_SECRET || "",
  refresh_token: process.env.ZOHO_REFRESH_TOKEN || "",
  accounts_url: process.env.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com",
  api_url: process.env.ZOHO_API_URL || "https://www.zohoapis.com",
  grant_type: "refresh_token",
});

const payload = existing
  ? {
      variables: [
        {
          id: existing.id,
          value,
        },
      ],
    }
  : {
      variables: [
        {
          name: "zoho",
          api_name: "zoho",
          type: "textarea",
          variable_group: group.id ? { id: group.id } : { api_name: "Admin" },
          value,
        },
      ],
    };

const res = await fetch(`${api}/crm/v2/settings/variables`, {
  method: existing ? "PUT" : "POST",
  headers: {
    Authorization: `Zoho-oauthtoken ${access}`,
    "Content-Type": "application/json",
  },
  body: JSON.stringify(payload),
});
const data = await res.json();
const row = (data.variables || data.data || [])[0] || {};
console.log(
  existing ? "update" : "create",
  `http=${res.status}`,
  `code=${row.code || data.code || "-"}`,
  String(row.message || data.message || "").slice(0, 120),
);
if (res.status >= 400 && !/SUCCESS/i.test(String(row.code || ""))) process.exit(1);
