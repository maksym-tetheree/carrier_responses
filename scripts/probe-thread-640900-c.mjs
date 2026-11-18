/**
 * Scan Archive and CRM for 1052153 / 640900. No secrets or bodies.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const GRAPH = "https://graph.microsoft.com/v1.0";
const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";
const needle = /1052153|640900|overchargeclaims@odfl/i;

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

async function graphGet(token, url) {
  const res = await fetch(url.startsWith("http") ? url : `${GRAPH}${url}`, {
    headers: { Authorization: `Bearer ${token}`, ConsistencyLevel: "eventual" },
  });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, error: data.error?.message || "", next: data["@odata.nextLink"] || "", value: data.value || [] };
}

function sum(message) {
  return {
    from: message?.from?.emailAddress?.address || "",
    received: message?.receivedDateTime || "",
    subject: String(message?.subject || "").replace(/\s+/g, " ").trim().slice(0, 110),
  };
}

const gToken = await graphToken();
const box = `/users/${encodeURIComponent(mailbox)}`;
const select = "id,subject,from,receivedDateTime,parentFolderId";
let url = `${GRAPH}${box}/mailFolders/archive/messages?$select=${select}&$top=50&$orderby=receivedDateTime desc`;
const archive = [];
for (let page = 0; page < 8 && url; page += 1) {
  const hit = await graphGet(gToken, url);
  archive.push(...hit.value);
  url = hit.next;
  if (!hit.next) break;
}
const archiveHits = archive.filter((m) => needle.test(`${m.subject} ${m.from?.emailAddress?.address || ""}`));
console.log("archive_scanned", archive.length, "hits", archiveHits.length, archiveHits.map(sum));
console.log("archive_newest", archive.slice(0, 8).map(sum));

const inboxSearch = await graphGet(gToken, `${box}/mailFolders/inbox/messages?$search="1052153"&$top=25&$select=${select}`);
console.log("inbox_search_claim", inboxSearch.status, inboxSearch.value.length, inboxSearch.value.map(sum));

const archiveSearch = await graphGet(gToken, `${box}/mailFolders/archive/messages?$search="1052153"&$top=25&$select=${select}`);
console.log("archive_search_claim", archiveSearch.status, archiveSearch.value.length, archiveSearch.error, archiveSearch.value.map(sum));

try {
  const zToken = await zohoToken();
  const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
  const emails = await fetch(`${api}/crm/v2/Claim_Emails/search?word=1052153`, {
    headers: { Authorization: `Zoho-oauthtoken ${zToken}` },
  }).then((r) => r.json());
  const rows = emails.data || [];
  console.log(
    "crm_claim_emails",
    rows.length,
    rows.map((row) => ({
      thread: row.Thread_ID,
      sender: row.Sender,
      subject: String(row.Subject || "").replace(/\s+/g, " ").trim().slice(0, 90),
      sent: row.Sent_Date,
    })),
  );
} catch (err) {
  console.log("crm_claim_emails_failed", err instanceof Error ? err.message : "error");
}
