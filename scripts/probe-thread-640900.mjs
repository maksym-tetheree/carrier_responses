/**
 * Locate Thread ID 640900 / claim 1052153 in Graph folders.
 * Counts, subjects, from, folder only. No tokens, secrets, or bodies.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const GRAPH = "https://graph.microsoft.com/v1.0";
const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";
const THREAD = "640900";
const CLAIM = "1052153";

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
  if (!res.ok || !data.access_token) throw new Error(`graph_token status=${res.status} ${data.error || ""}`);
  return data.access_token;
}

async function graphGet(token, url) {
  const res = await fetch(url.startsWith("http") ? url : `${GRAPH}${url}`, {
    headers: { Authorization: `Bearer ${token}`, ConsistencyLevel: "eventual" },
  });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, error: data.error?.code || data.error?.message || "", count: data.value?.length || 0, value: data.value || [] };
}

function sum(message) {
  return {
    from: message?.from?.emailAddress?.address || "",
    received: message?.receivedDateTime || "",
    parent: String(message?.parentFolderId || "").slice(0, 8),
    subject: String(message?.subject || "").replace(/\s+/g, " ").trim().slice(0, 90),
  };
}

const token = await graphToken();
const box = `/users/${encodeURIComponent(mailbox)}`;
const select = "id,subject,from,receivedDateTime,parentFolderId,conversationId";

const folders = await graphGet(token, `${box}/mailFolders?$top=50&$select=id,displayName,wellKnownName,totalItemCount`);
console.log(
  "folders",
  folders.status,
  (folders.value || []).map((f) => `${f.displayName}/${f.wellKnownName || "-"} n=${f.totalItemCount}`).join(" | "),
);

const archive = await graphGet(token, `${box}/mailFolders/archive?$select=id,displayName,wellKnownName,totalItemCount`);
console.log("wellKnown_archive", archive.status, archive.error || archive.value?.[0] || archive.value);

const tries = [
  ["all_search_thread", `${box}/messages?$search="Thread ID: ${THREAD}"&$top=20&$select=${select}`],
  ["all_search_claim", `${box}/messages?$search="${CLAIM}"&$top=20&$select=${select}`],
  ["inbox_search_thread", `${box}/mailFolders/inbox/messages?$search="Thread ID: ${THREAD}"&$top=20&$select=${select}`],
  ["archive_search_thread", `${box}/mailFolders/archive/messages?$search="Thread ID: ${THREAD}"&$top=20&$select=${select}`],
  ["sent_search_thread", `${box}/mailFolders/sentitems/messages?$search="Thread ID: ${THREAD}"&$top=20&$select=${select}`],
  ["inbox_filter_thread", `${box}/mailFolders/inbox/messages?$filter=contains(subject,'Thread ID: ${THREAD}')&$top=20&$select=${select}`],
  ["archive_filter_thread", `${box}/mailFolders/archive/messages?$filter=contains(subject,'Thread ID: ${THREAD}')&$top=20&$select=${select}`],
  ["sent_filter_thread", `${box}/mailFolders/sentitems/messages?$filter=contains(subject,'Thread ID: ${THREAD}')&$top=20&$select=${select}`],
  ["all_filter_thread", `${box}/messages?$filter=contains(subject,'Thread ID: ${THREAD}')&$top=20&$select=${select}`],
];

for (const [name, url] of tries) {
  const hit = await graphGet(token, url);
  console.log(name, `status=${hit.status}`, `n=${hit.count}`, hit.error || "", hit.value.map(sum));
}

const children = await graphGet(token, `${box}/mailFolders?$filter=displayName eq 'Archive'&$select=id,displayName,wellKnownName,totalItemCount`);
console.log("named_Archive", children.status, children.count, children.error || "", children.value.map((f) => `${f.displayName} ${f.wellKnownName || "-"} n=${f.totalItemCount}`));
