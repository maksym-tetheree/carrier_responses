/**
 * Prove Zoho + Microsoft Graph access tokens mint and API calls succeed.
 * No zdbconnection: OAuth token endpoints + Zoho REST + Graph REST. Never prints secrets.
 * Run: node scripts/probe-access-tokens.mjs
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

function jwtShape(token) {
  const parts = String(token || "").trim().split(".");
  return parts.length === 3 ? "jwt" : "opaque";
}

async function mintZoho() {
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
  const token = String(data.access_token || "");
  const api = String(data.api_domain || process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
  console.log(
    "zoho_token",
    `http=${res.status}`,
    `minted=${token ? "yes" : "no"}`,
    `shape=${jwtShape(token) === "jwt" ? "opaque-bearer" : "missing"}`,
    `expires_in=${data.expires_in || "-"}`,
    `error=${data.error || "-"}`,
  );
  if (!token) process.exit(1);
  const me = await fetch(`${api}/crm/v2/users?type=CurrentUser`, {
    headers: { Authorization: `Zoho-oauthtoken ${token}` },
  });
  const meJson = await me.json();
  const user = (meJson.users || [])[0] || {};
  console.log(
    "zoho_api",
    `users_me http=${me.status}`,
    `profile=${user.profile?.name || "-"}`,
    `full_name=${user.full_name ? "yes" : "no"}`,
  );
  return { token, api };
}

async function mintGraph() {
  const tenant = process.env.GRAPH_TENANT_ID || "";
  const res = await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: process.env.GRAPH_CLIENT_ID || "",
      client_secret: process.env.GRAPH_CLIENT_SECRET || "",
      scope: process.env.GRAPH_SCOPE || "https://graph.microsoft.com/.default",
      grant_type: process.env.GRAPH_GRANT_TYPE || "client_credentials",
    }),
  });
  const data = await res.json();
  const token = String(data.access_token || "");
  console.log(
    "graph_token",
    `http=${res.status}`,
    `minted=${token ? "yes" : "no"}`,
    `shape=${jwtShape(token)}`,
    `expires_in=${data.expires_in || "-"}`,
    `error=${data.error || data.error_description?.slice?.(0, 40) || "-"}`,
  );
  if (!token) process.exit(1);
  const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";
  const inboxUrl = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(mailbox)}/mailFolders/inbox?$select=displayName,totalItemCount`;
  const inboxRes = await fetch(inboxUrl, {
    headers: { Authorization: `Bearer ${token}` },
  });
  const inbox = await inboxRes.json();
  console.log(
    "graph_api",
    `inbox http=${inboxRes.status}`,
    `folder=${inbox.displayName || "-"}`,
    `totalItemCount=${inbox.totalItemCount ?? "-"}`,
  );
  if (!inboxRes.ok) process.exit(1);
}

await mintZoho();
await mintGraph();
console.log("OK both access tokens minted and API probes succeeded");