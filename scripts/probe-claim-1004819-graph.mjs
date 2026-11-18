/**
 * Graph follow-up for real Claim Emails Thread IDs / Outlook ItemID.
 * No tokens, secrets, or bodies.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const GRAPH = "https://graph.microsoft.com/v1.0";
const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";

async function graphToken() {
  const res = await fetch(`https://login.microsoftonline.com/${process.env.GRAPH_TENANT_ID}/oauth2/v2.0/token`, {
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
  if (!res.ok || !data.access_token) throw new Error(`graph_token status=${res.status}`);
  return data.access_token;
}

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

async function zohoGet(token, path) {
  const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
  const res = await fetch(`${api}${path}`, { headers: { Authorization: `Zoho-oauthtoken ${token}` } });
  return res.json();
}

async function graphGet(token, url) {
  const res = await fetch(url, { headers: { Authorization: `Bearer ${token}`, ConsistencyLevel: "eventual" } });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, data };
}

function summarize(message) {
  return {
    subject: String(message?.subject || "").replace(/\s+/g, " ").trim().slice(0, 140),
    received: message?.receivedDateTime || "",
    from: message?.from?.emailAddress?.address || "",
  };
}

const zToken = await zohoToken();
const emails = (await zohoGet(zToken, `/crm/v2/Claim_Emails/search?word=1004819`)).data || [];
const links = emails.map((row) => ({
  thread: row.Thread_ID,
  subject: row.Subject,
  link: row.Email_Link,
  sender: row.Sender,
  sent: row.Sent_Date,
}));
console.log(
  "crm_emails",
  links.map((row) => ({ thread: row.thread, sent: row.sent, linkHost: String(row.link || "").split("?")[0], itemIdLen: (String(row.link || "").match(/ItemID=([^&]+)/) || [])[1]?.length || 0 })),
);

const gToken = await graphToken();
const box = `/users/${encodeURIComponent(mailbox)}`;
const queries = ["44222", '"Thread ID: 44222"', "16872", '"Thread ID: 16872"', "1004837", '"Follow-Up on Claim Acknowledgment"'];
for (const query of queries) {
  for (const folder of ["sentitems", "inbox", ""]) {
    const folderPath = folder ? `/mailFolders/${folder}` : "";
    const url = `${GRAPH}${box}${folderPath}/messages?$top=10&$select=id,subject,from,receivedDateTime&$search="${String(query).replace(/"/g, "")}"`;
    const result = await graphGet(gToken, url);
    const rows = result.data?.value || [];
    const hit = rows.filter((m) => /44222|16872|1004819|1004837/i.test(m.subject || ""));
    console.log(`search folder=${folder || "all"} q=${query} status=${result.status} n=${rows.length} hit=${hit.length}`);
    for (const row of hit) console.log("  ", summarize(row));
  }
}

for (const row of links) {
  const itemId = decodeURIComponent((String(row.link || "").match(/ItemID=([^&]+)/) || [])[1] || "");
  if (!itemId) {
    console.log(`no_itemid thread=${row.thread} host=${String(row.link || "").split("/")[2] || ""}`);
    continue;
  }
  const encoded = encodeURIComponent(itemId);
  const urls = [
    `${GRAPH}${box}/messages/${encoded}?$select=id,subject,from,receivedDateTime`,
    `${GRAPH}${box}/messages/${itemId}?$select=id,subject,from,receivedDateTime`,
  ];
  for (const url of urls) {
    const result = await graphGet(gToken, url);
    console.log(`itemid thread=${row.thread} status=${result.status} code=${result.data?.error?.code || ""} subject=${result.data?.subject || ""}`);
  }
}
