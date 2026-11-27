const GRAPH = "https://graph.microsoft.com/v1.0";

const MESSAGE_LIST_SELECT = [
  "id",
  "receivedDateTime",
  "sentDateTime",
  "subject",
  "bodyPreview",
  "from",
  "sender",
  "replyTo",
  "toRecipients",
  "ccRecipients",
  "bccRecipients",
  "isRead",
  "hasAttachments",
  "importance",
  "conversationId",
  "parentFolderId",
  "flag",
  "webLink",
  "isDraft",
  "categories",
].join(",");

const MESSAGE_DETAIL_SELECT = `${MESSAGE_LIST_SELECT},body,uniqueBody,internetMessageId`;
const MESSAGE_THREAD_SELECT = `${MESSAGE_LIST_SELECT},internetMessageId`;

const MAX_GRAPH_ATTEMPTS = 5;

let graphQueue = Promise.resolve();

function encodeMailbox(mailbox) {
  return encodeURIComponent(mailbox);
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function enqueueGraph(task) {
  const run = graphQueue.then(task, task);
  graphQueue = run.then(
    () => undefined,
    () => undefined,
  );
  return run;
}

function retryDelayMs(res, attempt) {
  const raw = res.headers.get("Retry-After");
  if (raw) {
    const seconds = Number(raw);
    if (Number.isFinite(seconds) && seconds >= 0) {
      return Math.min(Math.max(seconds, 0.4) * 1000, 30000);
    }
    const date = Date.parse(raw);
    if (Number.isFinite(date)) {
      return Math.min(Math.max(date - Date.now(), 400), 30000);
    }
  }
  return Math.min(1000 * 2 ** attempt, 16000);
}

function shouldRetryGraph(status, data) {
  if (status === 429 || status === 503) return true;
  const code = data?.error?.code || "";
  const message = data?.error?.message || "";
  return /throttl|MailboxConcurrency|ApplicationThrottled|TooManyRequests/i.test(`${code} ${message}`);
}

function parseGraphBody(text) {
  if (!text) return null;
  try {
    return JSON.parse(text);
  } catch {
    return { raw: text };
  }
}

async function graphFetchOnce(token, path, options = {}) {
  const url = path.startsWith("http") ? path : `${GRAPH}${path}`;
  let lastError = null;

  for (let attempt = 0; attempt < MAX_GRAPH_ATTEMPTS; attempt += 1) {
    const res = await fetch(url, {
      ...options,
      headers: {
        Authorization: `Bearer ${token}`,
        ConsistencyLevel: "eventual",
        Prefer: 'outlook.body-content-type="html"',
        ...(options.body ? { "Content-Type": "application/json" } : {}),
        ...options.headers,
      },
    });

    if (res.status === 204) return null;

    const text = await res.text();
    const data = parseGraphBody(text);

    if (res.ok) return data;

    if (shouldRetryGraph(res.status, data) && attempt < MAX_GRAPH_ATTEMPTS - 1) {
      await sleep(retryDelayMs(res, attempt));
      continue;
    }

    const error = new Error(data?.error?.message || `Graph request failed (${res.status})`);
    error.status = res.status;
    error.graph = data?.error || data;
    lastError = error;
    throw error;
  }

  throw lastError || new Error("Graph request failed");
}

export async function graphFetch(token, path, options = {}) {
  return enqueueGraph(() => graphFetchOnce(token, path, options));
}

function stripHtml(content) {
  return String(content || "")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/\s+/g, " ")
    .trim();
}

function hasMeaningfulContent(body) {
  return stripHtml(body?.content).length > 0;
}

function bodyScore(message) {
  return (
    stripHtml(message?.body?.content).length + stripHtml(message?.uniqueBody?.content).length + String(message?.bodyPreview || "").trim().length
  );
}

function ensureBody(message) {
  if (!message) return message;
  if (hasMeaningfulContent(message.body) || hasMeaningfulContent(message.uniqueBody)) return message;
  const preview = String(message.bodyPreview || "").trim();
  if (!preview) return message;
  return {
    ...message,
    body: { contentType: "text", content: preview },
  };
}

export async function listMailboxes(token) {
  try {
    return await graphFetch(
      token,
      "/users?$select=id,displayName,mail,userPrincipalName,accountEnabled&$top=100",
    );
  } catch (firstError) {
    try {
      return await graphFetch(
        token,
        "/users?$select=id,displayName,mail,userPrincipalName,accountEnabled&$top=100&$count=true",
      );
    } catch {
      throw firstError;
    }
  }
}

export async function listMailEnabledGroups(token) {
  return graphFetch(
    token,
    "/groups?$select=id,displayName,mail,mailEnabled,groupTypes&$top=100",
  );
}

export async function listVerifiedDomains(token) {
  try {
    return await graphFetch(token, "/organization?$select=verifiedDomains");
  } catch {
    return graphFetch(token, "/domains?$select=id,isDefault,isVerified");
  }
}

export async function listFolders(token, mailbox) {
  return graphFetch(
    token,
    `/users/${encodeMailbox(mailbox)}/mailFolders?$top=50&$select=id,displayName,unreadItemCount,totalItemCount,wellKnownName,parentFolderId`,
  );
}

export async function getFolder(token, mailbox, folderId) {
  const path =
    folderId === "inbox" ||
    folderId === "sentitems" ||
    folderId === "drafts" ||
    folderId === "deleteditems" ||
    folderId === "archive"
      ? `/users/${encodeMailbox(mailbox)}/mailFolders/${folderId}?$select=id,displayName,unreadItemCount,totalItemCount,wellKnownName`
      : `/users/${encodeMailbox(mailbox)}/mailFolders/${encodeURIComponent(folderId)}?$select=id,displayName,unreadItemCount,totalItemCount,wellKnownName`;
  return graphFetch(token, path);
}

function parseRecipientEmails(value) {
  const raw = Array.isArray(value) ? value.join(",") : String(value || "");
  const seen = new Set();
  const emails = [];
  for (const part of raw.split(/[,;\s]+/)) {
    const email = part.trim().toLowerCase().replace(/"/g, "");
    if (!email.includes("@") || seen.has(email)) continue;
    seen.add(email);
    emails.push(email);
  }
  return emails;
}

function replyToSearchKql(emails, extraSearch = "") {
  const terms = emails.map((email) => email.replace(/"/g, "")).filter(Boolean);
  let kql = terms.length > 1 ? `(${terms.join(" OR ")})` : terms[0] || "";
  const extra = extraSearch.replace(/"/g, "").trim();
  if (extra) kql = kql ? `${kql} AND ${extra}` : extra;
  return kql;
}

async function searchMessagesKql(token, mailbox, folder, kql, top = 50) {
  const query = String(kql || "").trim();
  if (!query) return { value: [] };
  const base = `/users/${encodeMailbox(mailbox)}`;
  const folderPath = folder && folder !== "all" ? `/mailFolders/${encodeURIComponent(folder)}` : "";
  const params = new URLSearchParams();
  params.set("$top", String(top));
  params.set("$select", MESSAGE_LIST_SELECT);
  params.set("$search", `"${query}"`);
  const first = await graphFetch(token, `${base}${folderPath}/messages?${params}`);
  const items = [...(first.value || [])];
  let nextLink = first["@odata.nextLink"];
  while (nextLink && items.length < 400) {
    const page = await graphFetch(token, nextLink);
    items.push(...(page.value || []));
    nextLink = page["@odata.nextLink"];
  }
  return { value: items };
}

function pageTop(top) {
  const n = Math.floor(Number(top) || 20);
  if (n === 10 || n === 20 || n === 50) return n;
  return 20;
}

function mailFolderMessagesPath(mailbox, folder) {
  const base = `/users/${encodeMailbox(mailbox)}`;
  if (folder === "archive") return `${base}/mailFolders/archive/messages`;
  if (folder && folder !== "all") return `${base}/mailFolders/${encodeURIComponent(folder)}/messages`;
  return `${base}/mailFolders/inbox/messages`;
}

async function listRecentMessages(token, mailbox, folder, top = 20, nextLink = "") {
  if (nextLink) return graphFetch(token, nextLink);
  const path = mailFolderMessagesPath(mailbox, folder);
  const params = new URLSearchParams();
  params.set("$top", String(top));
  params.set("$select", MESSAGE_LIST_SELECT);
  params.set("$orderby", "receivedDateTime desc");
  try {
    return await graphFetch(token, `${path}?${params}`);
  } catch {
    const fallback = new URLSearchParams();
    fallback.set("$top", String(top));
    fallback.set("$select", MESSAGE_LIST_SELECT);
    return graphFetch(token, `${path}?${fallback}`);
  }
}

function keepListInbound(message, mailbox) {
  return Boolean(message?.id) && isInbound(message, mailbox) && !isDeliveryStatus(message);
}

async function fillInboundFolderPage(token, mailbox, first, pageSize) {
  const unique = [];
  const seen = new Set();
  const push = (items) => {
    for (const message of items || []) {
      if (!keepListInbound(message, mailbox) || seen.has(message.id)) continue;
      seen.add(message.id);
      unique.push(message);
    }
  };
  push(first?.value);
  let link = first?.["@odata.nextLink"] || "";
  let hops = first ? 1 : 0;
  while (unique.length < pageSize && link && hops < 5) {
    const page = await graphFetch(token, link);
    push(page.value);
    link = page["@odata.nextLink"] || "";
    hops += 1;
  }
  return {
    value: unique.slice(0, pageSize),
    leftover: unique.slice(pageSize),
    nextLink: link || undefined,
    hasMore: unique.length > pageSize || Boolean(link),
  };
}

function sortNewestReceived(messages) {
  return [...messages].sort((a, b) => {
    const aTime = Date.parse(a.receivedDateTime || a.sentDateTime || 0) || 0;
    const bTime = Date.parse(b.receivedDateTime || b.sentDateTime || 0) || 0;
    return bTime - aTime;
  });
}

function isDeliveryStatus(message) {
  const subject = String(message?.subject || "");
  const from = fromAddress(message);
  return /^\s*undeliverable\b/i.test(subject) || /microsoftexchange|mailer-daemon|postmaster/i.test(from);
}

function humanReplyToAddresses(message, mailbox) {
  const box = mailboxAddress(mailbox);
  const seen = new Set();
  const addresses = [];
  for (const recipient of message?.replyTo || []) {
    const address = String(recipient.emailAddress?.address || "").trim().toLowerCase();
    if (!address || address === box || seen.has(address)) continue;
    seen.add(address);
    addresses.push(address);
  }
  return addresses;
}

function originalReplyToMatchesUser(outbound, emails, mailbox) {
  const box = mailboxAddress(mailbox);
  const wanted = new Set(parseRecipientEmails(emails));
  wanted.delete(box);
  if (!wanted.size) return false;
  return humanReplyToAddresses(outbound, mailbox).some((address) => wanted.has(address));
}

function isOriginalMailboxOutbound(message, mailbox) {
  return fromAddress(message) === mailboxAddress(mailbox);
}

function outboundAssignedUserAddresses(outbound, mailbox) {
  const box = mailboxAddress(mailbox);
  const seen = new Set();
  const addresses = [];
  for (const list of [outbound?.toRecipients, outbound?.ccRecipients, outbound?.bccRecipients]) {
    for (const recipient of list || []) {
      const address = String(recipient.emailAddress?.address || "").trim().toLowerCase();
      if (!address || address === box || seen.has(address)) continue;
      seen.add(address);
      addresses.push(address);
    }
  }
  return addresses;
}

function userOwnsOriginalOutbound(outbound, emails, mailbox) {
  if (!isOriginalMailboxOutbound(outbound, mailbox)) return false;
  if (originalReplyToMatchesUser(outbound, emails, mailbox)) return true;
  if (humanReplyToAddresses(outbound, mailbox).length) return false;
  const box = mailboxAddress(mailbox);
  const wanted = new Set(parseRecipientEmails(emails));
  wanted.delete(box);
  return outboundAssignedUserAddresses(outbound, mailbox).some((address) => wanted.has(address));
}

function isCandidateOriginalForUser(outbound, emails, mailbox) {
  return userOwnsOriginalOutbound(outbound, emails, mailbox);
}

function oldestOutbound(messages, mailbox) {
  const outbound = (messages || [])
    .filter((message) => isOriginalMailboxOutbound(message, mailbox))
    .sort((a, b) => {
      const aTime = Date.parse(a.sentDateTime || a.receivedDateTime || 0) || 0;
      const bTime = Date.parse(b.sentDateTime || b.receivedDateTime || 0) || 0;
      return aTime - bTime;
    });
  return outbound[0] || null;
}

const SENT_LIST_TOP = 50;
const SENT_LIST_FILL_MAX_PAGES = 80;
const SENT_LIST_SELECT = "id,conversationId,subject,replyTo,sentDateTime,from,receivedDateTime";
const INBOX_CONV_FILTER_BATCH = 12;
const selectedUserCursors = new Map();

function userCursorKey(mailbox, emails, folder) {
  return `${mailboxAddress(mailbox)}|${emails.join(",")}|${folder}`;
}

async function fetchSentListPage(token, mailbox, nextLink) {
  if (nextLink) return graphFetch(token, nextLink);
  const path = `/users/${encodeMailbox(mailbox)}/mailFolders/sentitems/messages`;
  const withOrder = new URLSearchParams();
  withOrder.set("$top", String(SENT_LIST_TOP));
  withOrder.set("$select", SENT_LIST_SELECT);
  withOrder.set("$orderby", "sentDateTime desc");
  try {
    return await graphFetch(token, `${path}?${withOrder}`);
  } catch {
    const plain = new URLSearchParams();
    plain.set("$top", String(SENT_LIST_TOP));
    plain.set("$select", SENT_LIST_SELECT);
    return graphFetch(token, `${path}?${plain}`);
  }
}

async function searchSentOriginalsFallback(token, mailbox, emails, searchTerm) {
  const kql = replyToSearchKql(emails, searchTerm);
  try {
    const searched = (await searchMessagesKql(token, mailbox, "sentitems", kql, 50)).value || [];
    return searched.filter((message) => isCandidateOriginalForUser(message, emails, mailbox));
  } catch {
    return [];
  }
}

function conversationIdOf(message) {
  return String(message?.conversationId || "").trim();
}

async function fetchInboxMatchingConversations(token, mailbox, inboxFolder, convIds, pageSize, keep, byId, hydrated) {
  const ids = convIds.filter((id) => id && id !== "-" && !hydrated.has(id));
  if (!ids.length) return [];
  const path = mailFolderMessagesPath(mailbox, inboxFolder);
  for (let i = 0; i < ids.length && byId.size < pageSize; i += INBOX_CONV_FILTER_BATCH) {
    const batch = ids.slice(i, i + INBOX_CONV_FILTER_BATCH);
    const filter = batch.map((id) => `conversationId eq '${id.replace(/'/g, "''")}'`).join(" or ");
    const params = new URLSearchParams();
    params.set("$top", String(Math.min(50, Math.max(pageSize, batch.length))));
    params.set("$select", MESSAGE_LIST_SELECT);
    params.set("$filter", filter);
    try {
      const page = await graphFetch(token, `${path}?${params}`);
      for (const message of page.value || []) {
        if (!message?.id || byId.has(message.id)) continue;
        if (keep && !keep(message)) continue;
        byId.set(message.id, message);
      }
    } catch {
      /* next batch */
    }
    for (const id of batch) hydrated.add(id);
  }
  return ids.filter((id) => !hydrated.has(id));
}

async function listMessagesMatchingRecipients(
  token,
  mailbox,
  { folder = "inbox", searchTerm = "", top = 20, emails, nextLink = "", more = false, leftover = [] },
) {
  const inboxFolder = folder && folder !== "all" ? folder : "inbox";
  const box = mailboxAddress(mailbox);
  const wanted = parseRecipientEmails(emails).filter((email) => email !== box);
  const pageSize = pageTop(top);
  const started = Date.now();
  if (!wanted.length) return { value: [], leftover: [], searchedEmails: [], hasMore: false };

  const key = userCursorKey(mailbox, wanted, inboxFolder);
  const paging = Boolean(more || nextLink || (leftover && leftover.length));
  let cursor = paging ? selectedUserCursors.get(key) : null;
  if (!paging) selectedUserCursors.delete(key);

  const served = new Set(paging ? cursor?.servedIds || [] : []);
  const hydrated = new Set(cursor?.hydratedConvIds || []);
  const pending = [...(cursor?.pendingConvIds || [])];
  const byId = new Map();
  const seed = [...(leftover || []), ...(cursor?.leftover || [])];
  for (const message of seed) {
    if (!message?.id || served.has(message.id) || !keepListInbound(message, mailbox)) continue;
    byId.set(message.id, message);
  }

  const keep = (message) => {
    if (!keepListInbound(message, mailbox) || served.has(message.id)) return false;
    if (!searchTerm) return true;
    const hay = `${message.subject || ""} ${message.bodyPreview || ""} ${fromAddress(message)}`.toLowerCase();
    return hay.includes(searchTerm.toLowerCase());
  };

  let sentLink = nextLink || cursor?.sentLink || "";
  let scanned = cursor?.scanned || 0;
  let pages = cursor?.pages || 0;
  let originals = cursor?.originals || 0;

  const unservedCount = () => [...byId.values()].filter((message) => !served.has(message.id)).length;

  if (inboxFolder === "sentitems") {
    const sent = [];
    if (!sentLink && !pages) {
      let page = await fetchSentListPage(token, mailbox);
      while (pages < SENT_LIST_FILL_MAX_PAGES) {
        const chunk = page.value || [];
        scanned += chunk.length;
        pages += 1;
        sentLink = page["@odata.nextLink"] || "";
        for (const message of chunk) {
          if (isCandidateOriginalForUser(message, wanted, mailbox)) sent.push(message);
        }
        if (sent.length >= pageSize) break;
        if (!sentLink) break;
        page = await graphFetch(token, sentLink);
      }
    }
    const pendingSent = sortNewestReceived(sent);
    const value = pendingSent.slice(0, pageSize);
    const rest = pendingSent.slice(pageSize);
    const hasMore = rest.length > 0 || Boolean(sentLink);
    selectedUserCursors.set(key, {
      sentLink,
      leftover: rest,
      pendingConvIds: [],
      hydratedConvIds: [...hydrated],
      servedIds: [...served, ...value.map((message) => message.id)],
      scanned,
      pages,
      originals: sent.length,
    });
    console.log(
      `[graph] original outbound Reply-To ${wanted.join(", ")} sent=${scanned} inbox=0 threads=${value.length} kept=${value.length} list + client replyTo (not All Users page)`,
    );
    return { value, leftover: rest, nextLink: sentLink || undefined, hasMore, searchedEmails: wanted };
  }

  const leftoverConvIds = [
    ...(await fetchInboxMatchingConversations(token, mailbox, inboxFolder, pending, pageSize, keep, byId, hydrated)),
  ];

  while (unservedCount() < pageSize && pages < SENT_LIST_FILL_MAX_PAGES && (pages === 0 || sentLink)) {
    const page = await fetchSentListPage(token, mailbox, pages === 0 && !sentLink ? undefined : sentLink || undefined);
    const chunk = page.value || [];
    scanned += chunk.length;
    pages += 1;
    sentLink = page["@odata.nextLink"] || "";
    const fresh = [];
    for (const message of chunk) {
      if (!isCandidateOriginalForUser(message, wanted, mailbox)) continue;
      originals += 1;
      const conversationId = conversationIdOf(message);
      if (conversationId && conversationId !== "-" && !hydrated.has(conversationId) && !fresh.includes(conversationId)) {
        fresh.push(conversationId);
      }
    }
    leftoverConvIds.push(
      ...(await fetchInboxMatchingConversations(token, mailbox, inboxFolder, fresh, pageSize, keep, byId, hydrated)),
    );
    if (!sentLink) break;
  }

  if (unservedCount() < pageSize && originals === 0) {
    const found = await searchSentOriginalsFallback(token, mailbox, wanted, searchTerm);
    scanned = Math.max(scanned, found.length);
    const fresh = [];
    for (const message of found) {
      originals += 1;
      const conversationId = conversationIdOf(message);
      if (conversationId && conversationId !== "-" && !hydrated.has(conversationId) && !fresh.includes(conversationId)) {
        fresh.push(conversationId);
      }
    }
    leftoverConvIds.push(
      ...(await fetchInboxMatchingConversations(token, mailbox, inboxFolder, fresh, pageSize, keep, byId, hydrated)),
    );
  }

  const pendingConvIds = [...new Set(leftoverConvIds.filter((id) => id && !hydrated.has(id)))];
  const scanIncomplete = Boolean(sentLink) || pendingConvIds.length > 0;
  let value = sortNewestReceived([...byId.values()].filter((message) => !served.has(message.id) && keep(message)));
  const pageRows = value.slice(0, pageSize);
  const rest = value.slice(pageSize);
  const hasMore = rest.length > 0 || scanIncomplete;
  selectedUserCursors.set(key, {
    sentLink,
    leftover: rest,
    pendingConvIds,
    hydratedConvIds: [...hydrated],
    servedIds: [...served, ...pageRows.map((message) => message.id)],
    scanned,
    pages,
    originals,
  });
  console.log(
    `[graph] original outbound Reply-To ${wanted.join(", ")} sent=${scanned} inbox=${pageRows.length} threads=${hydrated.size} kept=${pageRows.length} list + client replyTo pages=${pages} ms=${Date.now() - started} (not All Users page)`,
  );
  return {
    value: pageRows,
    leftover: rest,
    nextLink: sentLink || undefined,
    hasMore,
    searchedEmails: wanted,
  };
}

export async function listMessages(
  token,
  mailbox,
  { folder = "inbox", search = "", top = 20, recipient = "", nextLink = "", more = false, leftover = [] } = {},
) {
  const emails = parseRecipientEmails(recipient);
  const searchTerm = String(search || "").trim().replace(/"/g, "");
  const pageSize = pageTop(top);
  if (emails.length) {
    return listMessagesMatchingRecipients(token, mailbox, {
      folder,
      searchTerm,
      top: pageSize,
      emails,
      nextLink,
      more,
      leftover,
    });
  }
  if (searchTerm) {
    const searched = await searchMessagesKql(token, mailbox, folder, searchTerm, pageSize);
    return fillInboundFolderPage(token, mailbox, searched, pageSize);
  }
  const first = await listRecentMessages(token, mailbox, folder, pageSize, nextLink);
  return fillInboundFolderPage(token, mailbox, first, pageSize);
}

export function recipientAddresses(message) {
  const lists = [message.toRecipients, message.ccRecipients, message.bccRecipients];
  const addresses = [];
  for (const list of lists) {
    for (const recipient of list || []) {
      const address = (recipient.emailAddress?.address || "").trim().toLowerCase();
      if (address) addresses.push(address);
    }
  }
  return addresses;
}

export function involvedAddresses(message) {
  const addresses = [];
  const seen = new Set();
  const add = (value) => {
    const address = String(value || "").trim().toLowerCase();
    if (!address || seen.has(address)) return;
    seen.add(address);
    addresses.push(address);
  };
  add(message?.from?.emailAddress?.address || "");
  add(message?.sender?.emailAddress?.address || "");
  for (const list of [message?.replyTo, message?.toRecipients, message?.ccRecipients, message?.bccRecipients]) {
    for (const recipient of list || []) add(recipient.emailAddress?.address || "");
  }
  return addresses;
}

export function messageInvolvesUser(message, emails) {
  const wanted = new Set(parseRecipientEmails(emails));
  if (!wanted.size) return false;
  return involvedAddresses(message).some((address) => wanted.has(address));
}

export function isRecipient(message, email) {
  return messageInvolvesUser(message, email);
}

export async function getMessage(token, mailbox, messageId) {
  const selected = await graphFetch(
    token,
    `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}?$select=${MESSAGE_DETAIL_SELECT}`,
  );
  if (hasMeaningfulContent(selected?.body) || hasMeaningfulContent(selected?.uniqueBody) || String(selected?.bodyPreview || "").trim()) {
    return ensureBody(selected);
  }
  try {
    const full = await graphFetch(
      token,
      `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}`,
    );
    return ensureBody({ ...selected, ...full });
  } catch {
    return ensureBody(selected);
  }
}

function conversationParams(conversationId, orderby) {
  const escaped = conversationId.replace(/'/g, "''");
  const params = new URLSearchParams();
  params.set("$select", MESSAGE_THREAD_SELECT);
  params.set("$filter", `conversationId eq '${escaped}'`);
  if (orderby) params.set("$orderby", orderby);
  params.set("$top", "50");
  return params;
}

async function fetchConversationMessages(token, mailbox, conversationId, folder = "") {
  if (!conversationId || conversationId === "-") return { value: [] };
  const mailboxPath = `/users/${encodeMailbox(mailbox)}`;
  const folderPath = folder ? `/mailFolders/${folder}` : "";
  const base = `${mailboxPath}${folderPath}/messages`;
  try {
    return await graphFetch(token, `${base}?${conversationParams(conversationId, "receivedDateTime asc")}`);
  } catch {
    try {
      return await graphFetch(token, `${base}?${conversationParams(conversationId)}`);
    } catch {
      return { value: [] };
    }
  }
}

function sortOldestFirst(messages) {
  return [...messages].sort((a, b) => {
    const aTime = Date.parse(a.receivedDateTime || a.sentDateTime || 0) || 0;
    const bTime = Date.parse(b.receivedDateTime || b.sentDateTime || 0) || 0;
    return aTime - bTime;
  });
}

function mergeConversationMessages(...pages) {
  const byId = new Map();
  for (const page of pages) {
    for (const message of page?.value || []) {
      if (!message?.id) continue;
      const existing = byId.get(message.id);
      if (!existing || bodyScore(message) > bodyScore(existing)) byId.set(message.id, message);
    }
  }

  const seenInternet = new Map();
  const merged = [];
  for (const message of byId.values()) {
    const internetId = String(message.internetMessageId || "").trim().toLowerCase();
    if (internetId) {
      const previous = seenInternet.get(internetId);
      if (previous) {
        if (!previous.from && message.from) previous.from = message.from;
        if (!previous.sender && message.sender) previous.sender = message.sender;
        if (!previous.replyTo?.length && message.replyTo?.length) previous.replyTo = message.replyTo;
        if (!previous.toRecipients?.length && message.toRecipients?.length) previous.toRecipients = message.toRecipients;
        if (!previous.ccRecipients?.length && message.ccRecipients?.length) previous.ccRecipients = message.ccRecipients;
        if (!previous.bccRecipients?.length && message.bccRecipients?.length) previous.bccRecipients = message.bccRecipients;
        continue;
      }
      seenInternet.set(internetId, message);
    }
    merged.push(message);
  }
  return sortOldestFirst(merged);
}

function extractThreadId(...subjects) {
  for (const subject of subjects) {
    const match = String(subject || "").match(/Thread ID:\s*(\d+)/i);
    if (match) return match[1];
  }
  return "";
}

function extractReferenceNumbers(...subjects) {
  const text = subjects.filter(Boolean).join(" ");
  const numbers = [];
  const patterns = [
    /Claim Number:\s*(\d+)/gi,
    /Case Submitted\s*#:\s*(\d+)/gi,
    /Carrier Claim Number:\s*(\d+)/gi,
  ];
  for (const re of patterns) {
    let match = re.exec(text);
    while (match) {
      if (!numbers.includes(match[1])) numbers.push(match[1]);
      match = re.exec(text);
    }
  }
  return numbers;
}

function mailboxAddress(mailbox) {
  return String(mailbox || "").trim().toLowerCase();
}

function fromAddress(message) {
  return String(
    message?.from?.emailAddress?.address || message?.sender?.emailAddress?.address || "",
  )
    .trim()
    .toLowerCase();
}

function hasOutboundFromMailbox(messages, mailbox) {
  const box = mailboxAddress(mailbox);
  if (!box) return false;
  return (messages || []).some((message) => fromAddress(message) === box);
}

function kqlLiteral(value) {
  return String(value || "").replace(/"/g, "").trim();
}

async function searchFolderMessages(token, mailbox, folder, kql) {
  const query = kqlLiteral(kql);
  if (!query) return { value: [] };
  const mailboxPath = `/users/${encodeMailbox(mailbox)}`;
  const folderPath = folder ? `/mailFolders/${folder}` : "";
  const params = new URLSearchParams();
  params.set("$select", MESSAGE_THREAD_SELECT);
  params.set("$search", `"${query}"`);
  params.set("$top", "25");
  const data = await graphFetch(token, `${mailboxPath}${folderPath}/messages?${params}`);
  return { value: data?.value || [] };
}

async function filterMessagesBySubjectContains(token, mailbox, folder, needle) {
  const escaped = String(needle || "").replace(/'/g, "''").trim();
  if (!escaped) return { value: [] };
  const mailboxPath = `/users/${encodeMailbox(mailbox)}`;
  const folderPath = folder ? `/mailFolders/${folder}` : "";
  const params = new URLSearchParams();
  params.set("$select", MESSAGE_THREAD_SELECT);
  params.set("$filter", `contains(subject,'${escaped}')`);
  params.set("$top", "25");
  try {
    const data = await graphFetch(token, `${mailboxPath}${folderPath}/messages?${params}`);
    return { value: data?.value || [] };
  } catch {
    return { value: [] };
  }
}

async function searchMessagesMatching(token, mailbox, queries, subjectTest, outboundOnly) {
  const box = mailboxAddress(mailbox);
  const folders = ["sentitems", ""];
  for (const query of queries) {
    for (const folder of folders) {
      try {
        const page = await searchFolderMessages(token, mailbox, folder, query);
        let matched = (page.value || []).filter((message) => subjectTest(message.subject || ""));
        if (outboundOnly) {
          matched = matched.filter((message) => fromAddress(message) === box);
        }
        if (matched.length) return { value: matched };
      } catch {
        // Try the next folder or query variant.
      }
    }
  }
  return { value: [] };
}

async function findOriginalOutbound(token, mailbox, subjects) {
  const threadId = extractThreadId(...subjects);
  const box = mailboxAddress(mailbox);
  if (threadId) {
    const threadRe = new RegExp(`Thread ID:\\s*${threadId}\\b`, "i");
    const extras = await searchMessagesMatching(
      token,
      mailbox,
      [`subject:${threadId}`, threadId, `Thread ID ${threadId}`],
      (subject) => threadRe.test(subject),
      true,
    );
    if (extras.value.length) return extras;
    for (const folder of ["sentitems", ""]) {
      const page = await filterMessagesBySubjectContains(token, mailbox, folder, `Thread ID: ${threadId}`);
      const matched = (page.value || []).filter(
        (message) => threadRe.test(message.subject || "") && fromAddress(message) === box,
      );
      if (matched.length) return { value: matched };
    }
  }

  for (const number of extractReferenceNumbers(...subjects)) {
    const extras = await searchMessagesMatching(
      token,
      mailbox,
      [`subject:${number}`, number],
      (subject) => subject.includes(number),
      true,
    );
    if (extras.value.length) return extras;
  }

  return { value: [] };
}

async function hydrateConversationBodies(token, mailbox, messages) {
  const box = mailboxAddress(mailbox);
  const result = [];
  for (const message of messages) {
    const outbound = fromAddress(message) === box;
    const hasBody = hasMeaningfulContent(message.body) || hasMeaningfulContent(message.uniqueBody);
    if (hasBody && !outbound) {
      result.push(ensureBody(message));
      continue;
    }
    try {
      result.push(await getMessage(token, mailbox, message.id));
    } catch {
      result.push(ensureBody(message));
    }
  }
  return result;
}

export async function getConversation(token, mailbox, conversationId, hintSubject = "") {
  const conversationKey = conversationId && conversationId !== "-" ? conversationId : "";
  const empty = { value: [] };
  const [allFolders, sentItems] = await Promise.all([
    conversationKey ? fetchConversationMessages(token, mailbox, conversationKey).catch(() => empty) : Promise.resolve(empty),
    conversationKey
      ? fetchConversationMessages(token, mailbox, conversationKey, "sentitems").catch(() => empty)
      : Promise.resolve(empty),
  ]);
  let value = mergeConversationMessages(allFolders, sentItems);

  if (!hasOutboundFromMailbox(value, mailbox)) {
    const extras = await findOriginalOutbound(token, mailbox, [
      hintSubject,
      ...value.map((message) => message.subject),
    ]);
    value = mergeConversationMessages({ value }, extras);
  }

  const outboundRelatedIds = new Set(
    value
      .filter((message) => fromAddress(message) === mailboxAddress(mailbox))
      .map((message) => message.conversationId)
      .filter((id) => id && id !== conversationKey),
  );
  for (const relatedId of outboundRelatedIds) {
    const related = await fetchConversationMessages(token, mailbox, relatedId).catch(() => ({ value: [] }));
    value = mergeConversationMessages({ value }, related);
  }

  value = await hydrateConversationBodies(token, mailbox, value);
  console.log(
    `[graph] conversation messages=${value.length} outbound=${value.filter((message) => fromAddress(message) === mailboxAddress(mailbox)).length} threadId=${extractThreadId(hintSubject, ...value.map((message) => message.subject)) || "-"}`,
  );
  return { value };
}

export async function markRead(token, mailbox, messageId, isRead = true) {
  return graphFetch(
    token,
    `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}`,
    {
      method: "PATCH",
      body: JSON.stringify({ isRead }),
    },
  );
}

export async function archiveMessage(token, mailbox, messageId) {
  return moveMessage(token, mailbox, messageId, "archive");
}

export async function unarchiveMessage(token, mailbox, messageId) {
  return moveMessage(token, mailbox, messageId, "inbox");
}

async function moveMessage(token, mailbox, messageId, destinationId) {
  const path = `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}/move`;
  try {
    return await graphFetch(token, path, {
      method: "POST",
      body: JSON.stringify({ destinationId }),
    });
  } catch (err) {
    if (err?.status !== 400 && err?.status !== 404) throw err;
    const folder = await getFolder(token, mailbox, destinationId);
    return graphFetch(token, path, {
      method: "POST",
      body: JSON.stringify({ destinationId: folder.id }),
    });
  }
}

export async function listAttachments(token, mailbox, messageId) {
  const path = `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}/attachments`;
  try {
    return await graphFetch(
      token,
      `${path}?$select=id,name,contentType,size,isInline,contentId,contentBytes`,
    );
  } catch (err) {
    if (err?.status === 400) return graphFetch(token, path);
    throw err;
  }
}

export async function getAttachment(token, mailbox, messageId, attachmentId) {
  return graphFetch(
    token,
    `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`,
  );
}

export function isInbound(message, mailbox) {
  if (message.isDraft) return false;
  const from = fromAddress(message);
  const box = mailboxAddress(mailbox);
  if (from && box && from === box) return false;
  return true;
}

export function isLikelyResponse(message, mailbox) {
  if (!isInbound(message, mailbox)) return false;
  const subject = message.subject || "";
  return /^\s*(re|fw|fwd)\s*:/i.test(subject);
}
