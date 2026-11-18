/**
 * Counts-only Graph probe for selected-user Reply-To. Never prints secrets, tokens, bodies.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, "..", ".env") });

const GRAPH = "https://graph.microsoft.com/v1.0";
const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";
const emails = process.argv.slice(2).length ? process.argv.slice(2) : ["blugo@condata.com"];

function boxOf(value) {
  return String(value || "").trim().toLowerCase();
}

function fromAddress(message) {
  return String(message?.from?.emailAddress?.address || message?.sender?.emailAddress?.address || "")
    .trim()
    .toLowerCase();
}

function replyToAddresses(message) {
  return (message?.replyTo || [])
    .map((r) => String(r.emailAddress?.address || "").trim().toLowerCase())
    .filter(Boolean);
}

async function getToken() {
  const tenantId = process.env.GRAPH_TENANT_ID;
  const clientId = process.env.GRAPH_CLIENT_ID;
  const clientSecret = process.env.GRAPH_CLIENT_SECRET;
  const scope = process.env.GRAPH_SCOPE || "https://graph.microsoft.com/.default";
  const grantType = process.env.GRAPH_GRANT_TYPE || "client_credentials";
  if (!tenantId || !clientId || !clientSecret) throw new Error("GRAPH credentials missing");
  const res = await fetch(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: clientId,
      client_secret: clientSecret,
      scope,
      grant_type: grantType,
    }),
  });
  const data = await res.json();
  if (!res.ok || !data.access_token) {
    throw new Error(`token_failed status=${res.status} code=${data.error || "unknown"}`);
  }
  return data.access_token;
}

async function graphGet(token, pathOrUrl) {
  const url = pathOrUrl.startsWith("http") ? pathOrUrl : `${GRAPH}${pathOrUrl}`;
  const res = await fetch(url, {
    headers: {
      Authorization: `Bearer ${token}`,
      ConsistencyLevel: "eventual",
    },
  });
  const text = await res.text();
  let data = null;
  try {
    data = text ? JSON.parse(text) : null;
  } catch {
    data = { raw: true };
  }
  return { status: res.status, ok: res.ok, data };
}

function encodeMailbox(value) {
  return encodeURIComponent(value);
}

async function inboxForConv(token, inboxBase, conversationId, variants) {
  const filter = `conversationId eq '${conversationId.replace(/'/g, "''")}'`;
  const results = {};
  for (const [name, extra] of Object.entries(variants)) {
    const qs = `$top=20&$select=id,conversationId,from&$filter=${encodeURIComponent(filter)}${extra}`;
    const row = await graphGet(token, `${inboxBase}?${qs}`);
    results[name] = {
      accepted: row.ok ? "yes" : "no",
      status: row.status,
      error: row.ok ? undefined : row.data?.error?.code || `http_${row.status}`,
      count: row.ok ? (row.data?.value || []).length : 0,
    };
  }
  return results;
}

async function probeEmail(token, email) {
  const box = boxOf(mailbox);
  const user = email.toLowerCase();
  const sentBase = `/users/${encodeMailbox(mailbox)}/mailFolders/sentitems/messages`;
  const inboxBase = `/users/${encodeMailbox(mailbox)}/mailFolders/inbox/messages`;
  const select = "id,subject,from,replyTo,conversationId";
  const out = { email: user };

  const search = await graphGet(token, `${sentBase}?$top=50&$select=${select}&$search="${user}"`);
  out.searchAccepted = search.ok ? "yes" : "no";
  out.searchStatus = search.status;
  const searchItems = search.ok ? search.data?.value || [] : [];
  out.searchHits = searchItems.length;
  out.searchHasReplyTo = searchItems.filter((m) => replyToAddresses(m).length > 0).length;
  out.searchReplyToUser = searchItems.filter((m) => replyToAddresses(m).includes(user)).length;
  out.searchBlankReplyTo = searchItems.filter((m) => replyToAddresses(m).length === 0).length;
  const searchStrictIds = [
    ...new Set(
      searchItems
        .filter((m) => fromAddress(m) === box && replyToAddresses(m).includes(user))
        .map((m) => String(m.conversationId || "").trim())
        .filter((id) => id && id !== "-"),
    ),
  ];
  const searchLooseIds = [
    ...new Set(
      searchItems
        .filter((m) => fromAddress(m) === box && (replyToAddresses(m).length === 0 || replyToAddresses(m).includes(user)))
        .map((m) => String(m.conversationId || "").trim())
        .filter((id) => id && id !== "-"),
    ),
  ];

  const filter = `replyTo/any(r:r/emailAddress/address eq '${user}')`;
  const filtered = await graphGet(
    token,
    `${sentBase}?$top=50&$select=${select}&$filter=${encodeURIComponent(filter)}`,
  );
  out.filterAccepted = filtered.ok ? "yes" : "no";
  out.filterStatus = filtered.status;
  out.filterHits = filtered.ok ? (filtered.data?.value || []).length : 0;
  out.filterError = filtered.ok ? undefined : filtered.data?.error?.code || `http_${filtered.status}`;

  const LIST_PAGES = 8;
  const listIds = [];
  let listScanned = 0;
  let listReplyToUser = 0;
  let listLink = `${sentBase}?$top=50&$select=${select}&$orderby=${encodeURIComponent("sentDateTime desc")}`;
  let listPages = 0;
  for (let page = 0; page < LIST_PAGES && listLink; page += 1) {
    const listed = await graphGet(token, listLink);
    if (!listed.ok) {
      out.listAccepted = "no";
      out.listStatus = listed.status;
      break;
    }
    out.listAccepted = "yes";
    listPages += 1;
    const items = listed.data?.value || [];
    listScanned += items.length;
    for (const message of items) {
      if (fromAddress(message) !== box) continue;
      if (!replyToAddresses(message).includes(user)) continue;
      listReplyToUser += 1;
      const conversationId = String(message.conversationId || "").trim();
      if (conversationId && conversationId !== "-" && !listIds.includes(conversationId)) listIds.push(conversationId);
    }
    listLink = listed.data?.["@odata.nextLink"] || "";
  }
  out.listPages = listPages;
  out.listScanned = listScanned;
  out.listReplyToUser = listReplyToUser;
  out.listConvIds = listIds.length;

  const sampleId = listIds[0] || searchStrictIds[0];
  if (sampleId) {
    const variants = await inboxForConv(token, inboxBase, sampleId, {
      filterOnly: "",
      filterOrderby: `&$orderby=${encodeURIComponent("receivedDateTime desc")}`,
    });
    out.inboxFilterOnlyAccepted = variants.filterOnly.accepted;
    out.inboxFilterOnlyStatus = variants.filterOnly.status;
    out.inboxFilterOnlyCount = variants.filterOnly.count;
    out.inboxFilterOrderbyAccepted = variants.filterOrderby.accepted;
    out.inboxFilterOrderbyStatus = variants.filterOrderby.status;
    out.inboxFilterOrderbyError = variants.filterOrderby.error;
    out.inboxFilterOrderbyCount = variants.filterOrderby.count;
  }

  async function inboundCount(ids, limit) {
    let total = 0;
    let yes = 0;
    const checked = ids.slice(0, limit);
    for (const conversationId of checked) {
      const filterQs = `conversationId eq '${conversationId.replace(/'/g, "''")}'`;
      const row = await graphGet(
        token,
        `${inboxBase}?$top=20&$select=id,conversationId,from&$filter=${encodeURIComponent(filterQs)}`,
      );
      if (!row.ok) continue;
      const inbound = (row.data?.value || []).filter((m) => fromAddress(m) !== box).length;
      total += inbound;
      if (inbound) yes += 1;
    }
    return { checked: checked.length, inboundYes: yes, inboundTotal: total };
  }

  const searchLooseInbox = await inboundCount(searchLooseIds, 12);
  const searchStrictInbox = await inboundCount(searchStrictIds, 12);
  const listInbox = await inboundCount(listIds, 20);
  out.searchLooseConvIds = searchLooseIds.length;
  out.searchLooseInbox = searchLooseInbox;
  out.searchStrictConvIds = searchStrictIds.length;
  out.searchStrictInbox = searchStrictInbox;
  out.listInbox = listInbox;

  return out;
}

async function main() {
  console.log(`mailbox_set=${mailbox ? "yes" : "no"} emails=${emails.length}`);
  let token;
  try {
    token = await getToken();
    console.log("token=ok");
  } catch (err) {
    console.log(`token=fail reason=${err.message.includes("token_failed") ? err.message : "auth_error"}`);
    process.exit(1);
  }
  for (const email of emails) {
    try {
      console.log(JSON.stringify(await probeEmail(token, email)));
    } catch {
      console.log(JSON.stringify({ email, error: "probe_failed" }));
    }
  }
}

main();
