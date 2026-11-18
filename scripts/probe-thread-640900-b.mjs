/**
 * Follow-up Graph probe for 1052153 / ODFL reply. No secrets or bodies.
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

async function graphGet(token, url) {
  const res = await fetch(url.startsWith("http") ? url : `${GRAPH}${url}`, {
    headers: { Authorization: `Bearer ${token}`, ConsistencyLevel: "eventual" },
  });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, error: data.error?.code || data.error?.message || "", next: Boolean(data["@odata.nextLink"]), count: data.value?.length || 0, value: data.value || [], raw: data };
}

function sum(message) {
  return {
    from: message?.from?.emailAddress?.address || "",
    received: message?.receivedDateTime || "",
    parent: String(message?.parentFolderId || "").slice(0, 12),
    conv: String(message?.conversationId || "").slice(0, 16),
    subject: String(message?.subject || "").replace(/\s+/g, " ").trim().slice(0, 100),
  };
}

const token = await graphToken();
const box = `/users/${encodeURIComponent(mailbox)}`;
const select = "id,subject,from,receivedDateTime,parentFolderId,conversationId";

const folders = await graphGet(token, `${box}/mailFolders?$top=80`);
console.log(
  "folders",
  folders.status,
  folders.error || "",
  (folders.value || []).map((f) => `${f.displayName} well=${f.wellKnownName || "-"} n=${f.totalItemCount}`).join(" | "),
);

const archive = await graphGet(token, `${box}/mailFolders/archive`);
console.log("archive_folder", archive.status, archive.error || "", archive.raw.displayName || "", archive.raw.totalItemCount, String(archive.raw.id || "").slice(0, 12));

const found = await graphGet(token, `${box}/messages?$search="1052153"&$top=25&$select=${select}`);
console.log("search_1052153", found.status, found.count, found.value.map(sum));

const odfl = await graphGet(token, `${box}/messages?$search="overchargeclaims@odfl.com"&$top=15&$select=${select}`);
console.log("search_odfl", odfl.status, odfl.count, odfl.value.map(sum));

const re = await graphGet(token, `${box}/messages?$search="RE: New Overpayment Claim"&$top=15&$select=${select}`);
console.log("search_re", re.status, re.count, re.value.map(sum));

const orig = found.value.find((m) => /1052153/.test(m.subject || "") && !/carrier email results/i.test(m.subject || ""));
if (orig?.conversationId) {
  const conv = String(orig.conversationId).replace(/'/g, "''");
  const byConv = await graphGet(token, `${box}/messages?$filter=conversationId eq '${conv}'&$top=20&$select=${select}`);
  console.log("by_conversation", byConv.status, byConv.count, byConv.error || "", byConv.value.map(sum));
  const inboxConv = await graphGet(token, `${box}/mailFolders/inbox/messages?$filter=conversationId eq '${conv}'&$top=20&$select=${select}`);
  console.log("inbox_conversation", inboxConv.status, inboxConv.count, inboxConv.error || "", inboxConv.value.map(sum));
  const archConv = await graphGet(token, `${box}/mailFolders/archive/messages?$filter=conversationId eq '${conv}'&$top=20&$select=${select}`);
  console.log("archive_conversation", archConv.status, archConv.count, archConv.error || "", archConv.value.map(sum));
  const sentConv = await graphGet(token, `${box}/mailFolders/sentitems/messages?$filter=conversationId eq '${conv}'&$top=20&$select=${select}`);
  console.log("sent_conversation", sentConv.status, sentConv.count, sentConv.error || "", sentConv.value.map(sum));
  if (orig.parentFolderId) {
    const parent = await graphGet(token, `${box}/mailFolders/${orig.parentFolderId}`);
    console.log("orig_parent", parent.status, parent.raw.displayName, parent.raw.wellKnownName, parent.raw.totalItemCount);
  }
}

if (archive.raw.id) {
  const kids = await graphGet(token, `${box}/mailFolders/${archive.raw.id}/childFolders?$top=50`);
  console.log("archive_children", kids.status, kids.count, kids.error || "", kids.value.map((f) => `${f.displayName} n=${f.totalItemCount}`).join(" | "));
}
