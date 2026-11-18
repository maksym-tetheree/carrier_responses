/**
 * Claim Emails field names for 1052153. No secrets or email bodies.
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

const token = await zohoToken();
const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
const emails = await fetch(`${api}/crm/v2/Claim_Emails/search?word=1052153`, {
  headers: { Authorization: `Zoho-oauthtoken ${token}` },
}).then((r) => r.json());

for (const row of emails.data || []) {
  const keys = Object.keys(row).sort();
  const slim = {};
  for (const key of keys) {
    const value = row[key];
    if (value == null || value === "") continue;
    if (typeof value === "string" && value.length > 180) slim[key] = `str:${value.length}`;
    else if (typeof value === "object") slim[key] = Array.isArray(value) ? `arr:${value.length}` : Object.keys(value).join(",");
    else slim[key] = value;
  }
  console.log("---", slim.Subject || slim.Name);
  console.log(slim);
}
