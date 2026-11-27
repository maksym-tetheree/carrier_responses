/**
 * Live Graph: count inbox messages addressed to a user (To/Cc/Bcc).
 * Usage: node scripts/probe-user-inbox-count.mjs [email]
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const USER = (process.argv[2] || "hmohammad@condata.com").trim().toLowerCase();
const MAILBOX = (process.env.GRAPH_MAILBOX || "correspondence@condata.com").trim().toLowerCase();
const MAX_PAGES = 30;
const TOP = 50;

async function graphToken() {
  const tenant = process.env.GRAPH_TENANT_ID;
  const clientId = process.env.GRAPH_CLIENT_ID;
  const clientSecret = process.env.GRAPH_CLIENT_SECRET;
  const scope = process.env.GRAPH_SCOPE || "https://graph.microsoft.com/.default";
  const res = await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: clientId,
      client_secret: clientSecret,
      scope,
      grant_type: "client_credentials",
    }),
  });
  const data = await res.json();
  if (!res.ok || !data.access_token) throw new Error(`graph_token status=${res.status} ${JSON.stringify(data)}`);
  return data.access_token;
}

function involvesUser(message) {
  const wanted = new Set([USER]);
  const seen = new Set();
  const add = (value) => {
    const address = String(value || "").trim().toLowerCase();
    if (!address || seen.has(address)) return;
    seen.add(address);
    if (wanted.has(address)) return true;
    return false;
  };
  const lists = [
    message?.from,
    ...(message?.replyTo || []),
    ...(message?.toRecipients || []),
    ...(message?.ccRecipients || []),
    ...(message?.bccRecipients || []),
  ];
  for (const item of lists) {
    if (add(item?.emailAddress?.address)) return true;
  }
  return false;
}

function isInbound(message) {
  const from = String(message?.from?.emailAddress?.address || "").trim().toLowerCase();
  if (!from) return false;
  return from !== MAILBOX;
}

async function main() {
  const token = await graphToken();
  const mailbox = encodeURIComponent(MAILBOX);
  let url = `https://graph.microsoft.com/v1.0/users/${mailbox}/mailFolders/inbox/messages?$top=${TOP}&$orderby=receivedDateTime desc&$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime`;
  let pages = 0;
  let scanned = 0;
  let matched = 0;
  const samples = [];

  while (url && pages < MAX_PAGES) {
    const res = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
    const data = await res.json();
    if (!res.ok) throw new Error(`graph list status=${res.status} ${JSON.stringify(data)}`);
    const value = data.value || [];
    scanned += value.length;
    for (const message of value) {
      if (!isInbound(message) || !involvesUser(message)) continue;
      matched += 1;
      if (samples.length < 5) {
        samples.push({
          subject: message.subject,
          from: message.from?.emailAddress?.address,
          receivedDateTime: message.receivedDateTime,
        });
      }
    }
    url = data["@odata.nextLink"] || "";
    pages += 1;
  }

  console.log(`mailbox=${MAILBOX} user=${USER}`);
  console.log(`inbox_scanned=${scanned} pages=${pages} direct_inbound_matches=${matched}`);
  if (samples.length) {
    console.log("sample_matches:");
    for (const row of samples) console.log(" ", JSON.stringify(row));
  }
  if (matched <= 1) {
    console.warn("WARN: Graph shows at most one direct match; UI may be correct unless thread-based mail exists.");
    process.exitCode = 2;
  } else {
    console.log("OK: more than one inbox message is addressed to this user; widget should list them after 1.8.1.");
  }
}

main().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});