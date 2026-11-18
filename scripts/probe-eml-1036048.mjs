/**
 * Find a working way to load inbound Claim Email .eml bodies.
 * Prints metadata only — no secrets, no full email bodies.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const GRAPH = "https://graph.microsoft.com/v1.0";
const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";
const CLAIM = "1036048";
const THREAD = "52200";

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

function looksLikeEml(text) {
  return /^(from:|subject:|mime-version:|return-path:|received:)/im.test(String(text || "").slice(0, 4000));
}

function summarizeText(text) {
  const raw = String(text || "");
  return {
    length: raw.length,
    eml: looksLikeEml(raw),
    html: /<html|<!doctype html/i.test(raw),
    head: raw.replace(/\s+/g, " ").trim().slice(0, 120),
  };
}

const zToken = await zohoToken();
let gToken = "";
try {
  gToken = await graphToken();
} catch (error) {
  console.log("graph_token_skip", String(error.message || error));
}
const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
const zHeaders = { Authorization: `Zoho-oauthtoken ${zToken}` };

const emails = await fetch(`${api}/crm/v2/Claim_Emails/search?word=${CLAIM}`, { headers: zHeaders }).then((r) => r.json());
const rows = Array.isArray(emails.data) ? emails.data : [];
console.log("crm_rows", rows.length);
for (const row of rows) {
  const inbound = /inbound/i.test(String(row.Email_Type || "")) || /^delivered-/i.test(String(row.Subject || row.Name || ""));
  console.log(inbound ? "IN" : "OUT", {
    id: row.id,
    type: row.Email_Type,
    subject: String(row.Subject || "").slice(0, 90),
    thread: row.Thread_ID,
    sender: row.Sender || "",
    link: row.Email_Link || "",
    created: row.Created_Time,
  });
}

const inbound = rows.find((row) => /inbound/i.test(String(row.Email_Type || "")) || /^delivered-/i.test(String(row.Subject || "")));
if (!inbound) {
  console.log("no inbound row");
  process.exit(0);
}

const attachRes = await fetch(`${api}/crm/v2/Claim_Emails/${inbound.id}/Attachments`, { headers: zHeaders });
const attachText = await attachRes.text();
let attachBody = {};
try {
  attachBody = JSON.parse(attachText);
} catch {
  attachBody = {};
}
console.log("crm_attachments", attachRes.status, summarizeText(attachText), (attachBody.data || []).map((row) => ({
  id: row.id,
  name: row.File_Name || row.file_name,
  fileId: row.$file_id || row.file_id,
  link: row.$link_url || row.download_url || "",
})));

const fields = await fetch(`${api}/crm/v2/settings/fields?module=Claim_Emails`, { headers: zHeaders }).then((r) => r.json());
console.log("crm_fields", (fields.fields || []).map((f) => f.api_name).filter((name) => /email|body|html|content|file|link|attach|message/i.test(name)));

const record = await fetch(`${api}/crm/v2/Claim_Emails/${inbound.id}`, { headers: zHeaders }).then((r) => r.json());
const full = (record.data && record.data[0]) || {};
console.log("inbound_keys", Object.keys(full).sort().filter((key) => full[key] != null && full[key] !== ""));

const fileId = String(inbound.Email_Link || "").match(/\/file\/([a-z0-9]+)/i)?.[1] || "";
const urls = [
  inbound.Email_Link,
  fileId ? `https://workdrive.zoho.com/api/v1/download/${fileId}` : "",
  fileId ? `https://www.zohoapis.com/workdrive/api/v1/download/${fileId}` : "",
  fileId ? `${api}/workdrive/api/v1/download/${fileId}` : "",
  fileId ? `https://workdrive.zoho.com/api/v1/files/${fileId}/download` : "",
].filter(Boolean);

for (const url of urls) {
  const res = await fetch(url, { headers: zHeaders, redirect: "follow" });
  const text = await res.text();
  console.log("download", res.status, url.replace(fileId, "FILE"), summarizeText(text));
}

if (gToken) {
  const box = `/users/${encodeURIComponent(mailbox)}`;
  const select = "id,subject,from,receivedDateTime,parentFolderId,conversationId";
  for (const query of [`"${THREAD}"`, `"Thread ID: ${THREAD}"`, CLAIM]) {
    const res = await fetch(`${GRAPH}${box}/messages?$search=${encodeURIComponent(query)}&$top=15&$select=${select}`, {
      headers: { Authorization: `Bearer ${gToken}`, ConsistencyLevel: "eventual" },
    });
    const data = await res.json();
    console.log("graph_search", query, res.status, (data.value || []).map((m) => ({
      from: m.from?.emailAddress?.address || "",
      received: m.receivedDateTime,
      subject: String(m.subject || "").slice(0, 80),
    })));
  }
}

function headerValue(headers, name) {
  const match = headers.match(new RegExp(`^${name}:\\s*(.*(?:\\r?\\n[ \\t].*)*)`, "im"));
  return match ? match[1].replace(/\r?\n[ \\t]/g, " ").trim() : "";
}

function decodeQuotedPrintable(value) {
  return String(value || "")
    .replace(/=\r?\n/g, "")
    .replace(/=([0-9A-Fa-f]{2})/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function decodeBase64Text(value) {
  try {
    return Buffer.from(String(value || "").replace(/\s+/g, ""), "base64").toString("utf8");
  } catch {
    return "";
  }
}

function decodePartBody(raw, encoding) {
  const enc = String(encoding || "").toLowerCase();
  if (enc.includes("base64")) return decodeBase64Text(raw);
  if (enc.includes("quoted-printable")) return decodeQuotedPrintable(raw);
  return raw;
}

function splitMimeParts(raw, boundary) {
  if (!boundary) return [raw];
  const token = `--${boundary}`;
  return String(raw || "")
    .split(token)
    .map((part) => part.replace(/^\r?\n/, "").replace(/--\s*$/, ""))
    .filter((part) => part && !/^\s*--/.test(part));
}

function parseMimeTree(raw, depth = 0) {
  if (depth > 6) return { from: "", subject: "", html: "", text: "", encoding: "" };
  const splitAt = raw.search(/\r?\n\r?\n/);
  const headers = splitAt >= 0 ? raw.slice(0, splitAt) : raw;
  const body = splitAt >= 0 ? raw.slice(splitAt).replace(/^\r?\n\r?\n/, "") : "";
  const contentType = headerValue(headers, "Content-Type");
  const encoding = headerValue(headers, "Content-Transfer-Encoding");
  const from = headerValue(headers, "From");
  const subject = headerValue(headers, "Subject");
  const boundary = (contentType.match(/boundary="?([^";\r\n]+)"?/i) || [])[1] || "";
  const decoded = decodePartBody(body, encoding);
  if (/multipart\//i.test(contentType) && boundary) {
    const parts = splitMimeParts(body, boundary).map((part) => parseMimeTree(part, depth + 1));
    return {
      from: from || parts.find((p) => p.from)?.from || "",
      subject: subject || parts.find((p) => p.subject)?.subject || "",
      html: parts.find((p) => p.html)?.html || "",
      text: parts.find((p) => p.text)?.text || "",
      encoding: parts.map((p) => p.encoding).filter(Boolean).join(","),
    };
  }
  if (/text\/html/i.test(contentType)) {
    return { from, subject, html: decoded, text: "", encoding };
  }
  if (/text\/plain/i.test(contentType)) {
    return { from, subject, html: "", text: decoded, encoding };
  }
  return { from, subject, html: "", text: "", encoding };
}

const emlRes = await fetch(`https://www.zohoapis.com/workdrive/api/v1/download/${fileId}`, { headers: zHeaders });
const eml = await emlRes.text();
const parsed = parseMimeTree(eml);
console.log("parsed_eml", {
  status: emlRes.status,
  bytes: eml.length,
  from: parsed.from.slice(0, 80),
  subject: parsed.subject.slice(0, 80),
  html: parsed.html.length,
  text: parsed.text.length,
  encoding: parsed.encoding,
});
