/**
 * Counts-only page-size gate. No secrets, tokens, bodies, or subjects.
 * All Users: inbox $top=20 inbound + nextLink.
 * Selected user: Sent Reply-To originals, inbound in those conversations,
 * then server listMessages (same function /api/messages uses).
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";
import { listMessages } from "../server/graph.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, "..", ".env") });

const GRAPH = "https://graph.microsoft.com/v1.0";
const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";
const PAGE_SIZE = 20;
const SENT_TOP = 50;
const SENT_SCAN_PAGES = 40;
const INBOX_OR_BATCH = 12;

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

function isInbound(message, box) {
  if (message?.isDraft) return false;
  const from = fromAddress(message);
  return Boolean(from && from !== box);
}

function isDsn(message) {
  const subject = String(message?.subject || "");
  const from = fromAddress(message);
  return /^\s*undeliverable\b/i.test(subject) || /microsoftexchange|mailer-daemon|postmaster/i.test(from);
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
  if (!res.ok || !data.access_token) throw new Error(`token_failed status=${res.status}`);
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

function pageTopCounts(page, box) {
  const items = page.data?.value || [];
  const inbound = items.filter((m) => isInbound(m, box) && !isDsn(m));
  return {
    raw: items.length,
    inbound: inbound.length,
    hasNext: Boolean(page.data?.["@odata.nextLink"]),
  };
}

async function allUsersFirstPage(token, box) {
  const path = `/users/${encodeMailbox(mailbox)}/mailFolders/inbox/messages?$top=${PAGE_SIZE}&$select=id,from,isDraft,conversationId,receivedDateTime&$orderby=${encodeURIComponent("receivedDateTime desc")}`;
  const page = await graphGet(token, path);
  if (!page.ok) {
    return { ok: false, status: page.status, error: page.data?.error?.code || `http_${page.status}` };
  }
  const counts = pageTopCounts(page, box);
  let page2Inbound = 0;
  if (counts.hasNext) {
    const next = await graphGet(token, page.data["@odata.nextLink"]);
    page2Inbound = next.ok ? pageTopCounts(next, box).inbound : 0;
  }
  return {
    ok: true,
    firstRaw: counts.raw,
    firstInbound: counts.inbound,
    hasNextLink: counts.hasNext,
    page2Inbound,
  };
}

async function scanUser(token, box, email) {
  const user = email.toLowerCase();
  const sentBase = `/users/${encodeMailbox(mailbox)}/mailFolders/sentitems/messages`;
  const inboxBase = `/users/${encodeMailbox(mailbox)}/mailFolders/inbox/messages`;
  const select = "id,from,replyTo,conversationId,sentDateTime";
  const convIds = [];
  let originals = 0;
  let scanned = 0;
  let pages = 0;
  let link = `${sentBase}?$top=${SENT_TOP}&$select=${select}&$orderby=${encodeURIComponent("sentDateTime desc")}`;
  let sentHasMore = false;

  for (let page = 0; page < SENT_SCAN_PAGES && link; page += 1) {
    const listed = await graphGet(token, link);
    if (!listed.ok) {
      return { email: user, ok: false, status: listed.status, error: listed.data?.error?.code || `http_${listed.status}` };
    }
    pages += 1;
    const items = listed.data?.value || [];
    scanned += items.length;
    for (const message of items) {
      if (fromAddress(message) !== box) continue;
      if (!replyToAddresses(message).includes(user)) continue;
      originals += 1;
      const conversationId = String(message.conversationId || "").trim();
      if (conversationId && conversationId !== "-" && !convIds.includes(conversationId)) convIds.push(conversationId);
    }
    link = listed.data?.["@odata.nextLink"] || "";
    sentHasMore = Boolean(link);
    if (originals >= 80) break;
  }

  const inboundIds = new Set();
  let filterBatches = 0;
  let filterOk = 0;
  let filterOrderbyRejected = 0;
  for (let i = 0; i < convIds.length; i += INBOX_OR_BATCH) {
    const batch = convIds.slice(i, i + INBOX_OR_BATCH);
    const filter = batch.map((id) => `conversationId eq '${id.replace(/'/g, "''")}'`).join(" or ");
    filterBatches += 1;
    const qs = `$top=50&$select=id,from,isDraft,conversationId&$filter=${encodeURIComponent(filter)}`;
    const row = await graphGet(token, `${inboxBase}?${qs}`);
    if (row.ok) {
      filterOk += 1;
      for (const message of row.data?.value || []) {
        if (!isInbound(message, box) || isDsn(message) || !message.id) continue;
        inboundIds.add(message.id);
      }
    } else if (row.data?.error?.code === "InefficientFilter") {
      filterOrderbyRejected += 1;
    }
  }

  return {
    email: user,
    ok: true,
    sentPages: pages,
    sentScanned: scanned,
    sentHasMore,
    originals,
    convIds: convIds.length,
    inbound: inboundIds.size,
    filterBatches,
    filterOk,
    filterOrderbyRejected,
  };
}

async function uiList(token, recipient) {
  const page = await listMessages(token, mailbox, {
    folder: "inbox",
    recipient,
    top: PAGE_SIZE,
  });
  const box = boxOf(mailbox);
  const inbound = (page.value || []).filter((m) => isInbound(m, box) && !isDsn(m));
  return {
    rows: (page.value || []).length,
    inbound: inbound.length,
    hasMore: Boolean(page.hasMore || page["@odata.nextLink"] || page.nextLink),
    leftover: (page.leftover || []).length,
  };
}

function decide(allUsers, gustavo, brianna, uiAll, uiGustavo, uiBrianna) {
  const reasons = [];
  if (!allUsers.ok) reasons.push(`all_users_graph_failed status=${allUsers.status}`);
  else {
    if (allUsers.firstInbound < PAGE_SIZE && allUsers.hasNextLink) {
      reasons.push(`all_users_page1_inbound=${allUsers.firstInbound} but inbox has nextLink`);
    }
    if (allUsers.firstInbound >= PAGE_SIZE && !allUsers.hasNextLink && allUsers.page2Inbound === 0) {
      /* full last page is ok */
    }
  }
  if (gustavo.ok && gustavo.inbound >= PAGE_SIZE && uiGustavo.inbound < PAGE_SIZE) {
    reasons.push(`gustavo_ui=${uiGustavo.inbound} while graph_inbound=${gustavo.inbound}`);
  }
  if (brianna.ok && brianna.inbound >= PAGE_SIZE && uiBrianna.inbound < PAGE_SIZE) {
    reasons.push(`brianna_ui=${uiBrianna.inbound} while graph_inbound=${brianna.inbound}`);
  }
  if (gustavo.ok && gustavo.inbound < PAGE_SIZE && gustavo.sentHasMore && !uiGustavo.hasMore) {
    reasons.push("gustavo_scan_incomplete_but_hasMore_false");
  }
  if (allUsers.ok && allUsers.firstInbound >= PAGE_SIZE && uiAll.inbound < PAGE_SIZE) {
    reasons.push(`all_users_ui=${uiAll.inbound} while graph_inbound=${allUsers.firstInbound}`);
  }
  return { pass: reasons.length === 0, reasons };
}

async function main() {
  const box = boxOf(mailbox);
  console.log(`mailbox_set=${mailbox ? "yes" : "no"} pageSize=${PAGE_SIZE}`);
  const token = await getToken();
  console.log("token=ok");

  const allUsers = await allUsersFirstPage(token, box);
  console.log(JSON.stringify({ case: "all_users_graph", ...allUsers }));

  const gustavo = await scanUser(token, box, "ggarcia@condata.com");
  console.log(JSON.stringify({ case: "gustavo_graph", ...gustavo }));

  const brianna = await scanUser(token, box, "blugo@condata.com");
  console.log(JSON.stringify({ case: "brianna_graph", ...brianna }));

  const uiAll = await uiList(token, "");
  console.log(JSON.stringify({ case: "all_users_ui_listMessages", ...uiAll }));

  const uiGustavo = await uiList(token, "ggarcia@condata.com");
  console.log(JSON.stringify({ case: "gustavo_ui_listMessages", ...uiGustavo }));

  const uiBrianna = await uiList(token, "blugo@condata.com");
  console.log(JSON.stringify({ case: "brianna_ui_listMessages", ...uiBrianna }));

  const verdict = decide(allUsers, gustavo, brianna, uiAll, uiGustavo, uiBrianna);
  console.log(JSON.stringify({ gate: verdict.pass ? "pass" : "fail", reasons: verdict.reasons }));
  if (!verdict.pass) process.exit(2);
}

main().catch((err) => {
  console.log(JSON.stringify({ gate: "fail", error: err instanceof Error ? err.message.replace(/token|secret|Bearer\s+\S+/gi, "[redacted]") : "probe_failed" }));
  process.exit(1);
});
