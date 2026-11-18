import { APP_VERSION, apiUrl, dealSearchUrl, extractClaimNumber, getGraphMailbox, hasExpressFallback, listApiBases, rememberApiBase, usesExpressFirst } from "./config";
import { extractClaimNumbersFromThread, pickOriginalOutbound } from "./claims";
import { resolveClaims } from "./deals";
import { isFromMailbox, replaceUnresolvedImages, rewriteCidImages, sortOldestFirst } from "./format";
import * as graph from "./graph";
import {
  claimEmailToMessage,
  getCachedCrmMessage,
  hydrateCrmThreadMessages,
  isCrmMessageId,
  listClaimEmailRecordsForDeal,
  threadIdFromMessage,
} from "./zoho";
import type { ClaimLink, GraphFolder, GraphMessage, HealthResponse, ItemBody, MailFolderId } from "./types";

export type { NewEmailPayload, ReplyAttachment } from "./graph";

export type AttachmentMeta = {
  id: string;
  name?: string;
  contentType?: string;
  size?: number;
  isInline?: boolean;
  url?: string;
};

function mailboxHeaders(mailbox: string): HeadersInit {
  return mailbox ? { "x-mailbox": mailbox } : {};
}

async function parseError(res: Response): Promise<string> {
  try {
    const data = await res.json();
    return data.error || data.details?.message || res.statusText;
  } catch {
    return res.statusText;
  }
}

function isNetworkError(err: unknown): boolean {
  if (!(err instanceof Error)) return true;
  if (err.name === "TypeError") return true;
  return /failed to fetch|networkerror|load failed|network request failed/i.test(err.message);
}

export function describeNetworkError(err: unknown, url: string): string {
  const name = err instanceof Error ? err.name : "Error";
  const raw = err instanceof Error ? err.message : String(err);
  return [
    `Widget v${APP_VERSION} could not reach the optional Express API.`,
    `URL: ${url}`,
    `${name}: ${raw}`,
  ].join("\n");
}

async function expressRequestOnce<T>(path: string, mailbox: string, init: RequestInit | undefined, base: string): Promise<T> {
  const url = apiUrl(path, base);
  try {
    const res = await fetch(url, {
      ...init,
      headers: {
        ...mailboxHeaders(mailbox),
        ...(init?.body ? { "Content-Type": "application/json" } : {}),
        ...init?.headers,
      },
    });
    if (!res.ok) {
      throw new Error(await parseError(res));
    }
    if (base) rememberApiBase(base);
    return res.json() as Promise<T>;
  } catch (err) {
    if (!isNetworkError(err)) throw err;
    throw new Error(describeNetworkError(err, url));
  }
}

async function expressRequest<T>(path: string, mailbox = "", init?: RequestInit): Promise<T> {
  const bases = listApiBases();
  if (usesExpressFirst() && !bases.length) bases.push("");
  if (!bases.length) {
    throw new Error(`Widget v${APP_VERSION} has no Express API URL configured.`);
  }
  let lastError: unknown;
  for (const base of bases) {
    try {
      return await expressRequestOnce<T>(path, mailbox, init, base);
    } catch (err) {
      lastError = err;
      if (!isNetworkError(err) && !(err instanceof Error && /could not reach the optional Express API/i.test(err.message))) {
        throw err;
      }
    }
  }
  throw lastError instanceof Error ? lastError : new Error(String(lastError || "Express API failed"));
}

async function graphThenExpress<T>(graphFn: () => Promise<T>, expressFn: () => Promise<T>): Promise<T> {
  if (usesExpressFirst()) return expressFn();
  try {
    return await graphFn();
  } catch (err) {
    if (!hasExpressFallback()) throw err;
    try {
      return await expressFn();
    } catch (expressErr) {
      if (isNetworkError(expressErr) || (expressErr instanceof Error && /could not reach the optional Express API/i.test(expressErr.message))) {
        throw err;
      }
      throw expressErr;
    }
  }
}

function withMailbox(message: GraphMessage, mailbox: string): GraphMessage {
  return { ...message, mailbox: message.mailbox || mailbox };
}

function dropCrmDuplicates(messages: GraphMessage[], mailbox: string): GraphMessage[] {
  const graphKeys = new Set(
    messages
      .filter((message) => !isCrmMessageId(message.id))
      .map((message) => `${threadIdFromMessage(message)}:${isFromMailbox(message, mailbox) ? "out" : "in"}`),
  );
  return messages.filter((message) => {
    if (!isCrmMessageId(message.id)) return true;
    return !graphKeys.has(`${threadIdFromMessage(message)}:${isFromMailbox(message, mailbox) ? "out" : "in"}`);
  });
}

function mergeThreadMessages(mailbox: string, ...groups: Array<GraphMessage[] | undefined>): GraphMessage[] {
  const merged = new Map<string, GraphMessage>();
  for (const group of groups) {
    for (const item of group || []) {
      if (!item?.id) continue;
      const existing = merged.get(item.id);
      merged.set(item.id, existing ? { ...existing, ...item, mailbox: item.mailbox || existing.mailbox || mailbox } : withMailbox(item, mailbox));
    }
  }
  return sortOldestFirst([...merged.values()]);
}

function isCanvasClaimUrl(url?: string | null): boolean {
  return Boolean(url && /\/tab\/Potentials\//i.test(url));
}

function numberedClaims(numbers: string[], searchError?: string | null): ClaimLink[] {
  return numbers.map((number) => ({
    number,
    dealId: null,
    dealName: null,
    aiStatusSuggestion: null,
    url: dealSearchUrl(number),
    searchError: searchError || null,
  }));
}

export function replaceClaimList(current: ClaimLink[] | undefined, incoming: ClaimLink[]): ClaimLink[] {
  if (!incoming.length) return current || [];
  const keep = new Set(incoming.map((claim) => String(claim?.number || "").trim()).filter(Boolean));
  return mergeClaimLists(current, incoming).filter((claim) => keep.has(String(claim.number || "").trim()));
}

export function mergeClaimLists(...lists: Array<ClaimLink[] | undefined>): ClaimLink[] {
  const map = new Map<string, ClaimLink>();
  for (const list of lists) {
    for (const claim of list || []) {
      const number = String(claim?.number || "").trim();
      if (!number) continue;
      const existing = map.get(number);
      if (!existing) {
        map.set(number, { ...claim, url: claim.url || dealSearchUrl(number) });
        continue;
      }
      const nextUrl = claim.url || existing.url || dealSearchUrl(number);
      const preferIncoming =
        (claim.dealId && !existing.dealId) ||
        (isCanvasClaimUrl(claim.url) && !isCanvasClaimUrl(existing.url)) ||
        (claim.url && !existing.url);
      if (preferIncoming) {
        map.set(number, { ...existing, ...claim, url: nextUrl, searchError: claim.dealId ? null : existing.searchError });
      } else if (claim.dealName && !existing.dealName) {
        map.set(number, { ...existing, dealName: claim.dealName, url: existing.url || dealSearchUrl(number) });
      } else if (claim.aiStatusSuggestion && !existing.aiStatusSuggestion) {
        map.set(number, { ...existing, aiStatusSuggestion: claim.aiStatusSuggestion });
      } else if (claim.searchError && !existing.dealId && !existing.searchError) {
        map.set(number, { ...existing, searchError: claim.searchError, url: existing.url || dealSearchUrl(number) });
      } else if (!existing.url) {
        map.set(number, { ...existing, url: dealSearchUrl(number) });
      }
    }
  }
  return [...map.values()];
}

export function clearMailCache() {
  graph.clearSentReplyIndexCache();
}

export function invalidateListFetches() {
  return graph.invalidateListFetches();
}

export function invalidateDetailFetches() {
  return graph.invalidateDetailFetches();
}

export function isListFetchSuperseded(err: unknown) {
  return graph.isListFetchSuperseded(err);
}

export function previewClaims(messages: GraphMessage[], mailbox: string): ClaimLink[] {
  return numberedClaims(extractClaimNumbersFromThread(messages, mailbox));
}

async function claimsForConversation(messages: GraphMessage[], mailbox: string) {
  const original = pickOriginalOutbound(messages, mailbox);
  const numbers = extractClaimNumbersFromThread(messages, mailbox);
  try {
    const claims = await resolveClaims(numbers);
    return {
      claims,
      originalMessageId: original?.id || null,
    };
  } catch (error) {
    const searchError = error instanceof Error ? error.message.split("\n")[0] : "Deal search failed";
    return {
      claims: numberedClaims(numbers, searchError),
      originalMessageId: original?.id || null,
    };
  }
}

const syntheticHealth = (): HealthResponse => ({
  ok: true,
  version: APP_VERSION,
  mailbox: getGraphMailbox(),
  mailboxCount: 1,
  configured: true,
  zohoConfigured: true,
});

export function getHealth() {
  if (usesExpressFirst() || hasExpressFallback()) {
    return expressRequest<HealthResponse>("/api/health").catch(() => syntheticHealth());
  }
  return Promise.resolve(syntheticHealth());
}

function graphListFolder(view: string, folderId: MailFolderId | string = "inbox"): string {
  if (view === "sent") return "sentitems";
  if (folderId === "archive") return "archive";
  return "inbox";
}

export type MessageListPage = {
  value: GraphMessage[];
  folder: GraphFolder | null;
  mailboxes?: string[];
  searchedEmails?: string[];
  nextLink?: string;
  leftover?: GraphMessage[];
  hasMore?: boolean;
  searching?: boolean;
};

export function getMailFolder(folderId: MailFolderId | string = "inbox", generation?: number) {
  const mailbox = getGraphMailbox();
  const folder = folderId === "archive" ? "archive" : "inbox";
  const viaGraph = () => graph.getFolder(mailbox, folder, generation);
  if (!import.meta.env.DEV) return viaGraph();
  return graphThenExpress(viaGraph, async () => ({
    id: folder,
    displayName: folder,
    totalItemCount: undefined,
    unreadItemCount: undefined,
  }));
}

export function getMessages(
  view: string,
  query = "",
  user: string | string[] = "",
  folderId: MailFolderId | string = "inbox",
  options: {
    top?: number;
    nextLink?: string;
    leftover?: GraphMessage[];
    generation?: number;
    maxFillHops?: number;
    onListUpdate?: (page: MessageListPage) => void;
  } = {},
) {
  const emails = (Array.isArray(user) ? user : String(user || "").split(/[,;]/))
    .map((item) => item.trim())
    .filter((item) => item.includes("@"));
  const userParam = [...new Set(emails.map((item) => item.toLowerCase()))].join(",");
  const top = options.top === 10 || options.top === 20 || options.top === 50 ? options.top : 20;
  const viaExpress = () => {
    const params = new URLSearchParams({ view });
    if (query.trim()) params.set("q", query.trim());
    if (userParam) params.set("user", userParam);
    params.set("folder", graphListFolder(view, folderId));
    params.set("top", String(top));
    if (options.nextLink) params.set("next", options.nextLink);
    if (options.leftover != null || options.nextLink) params.set("more", "1");
    return expressRequest<MessageListPage>(`/api/messages?${params}`);
  };
  const viaGraph = async (): Promise<MessageListPage> => {
    const mailbox = getGraphMailbox();
    const folder = graphListFolder(view, folderId);
    const stamp = (message: GraphMessage) => withMailbox(message, mailbox);
    const toPage = (data: Awaited<ReturnType<typeof graph.listMessages>>): MessageListPage => {
      let messages = (data.value || []).map(stamp);
      if (view === "unread") {
        messages = messages.filter((message) => message.isRead === false && graph.isInbound(message, mailbox));
      } else if (view === "inbound" || view === "inbox" || folder === "archive") {
        messages = messages.filter((message) => graph.isInbound(message, mailbox));
      }
      return {
        value: messages,
        folder: null,
        mailboxes: [mailbox],
        searchedEmails: data.searchedEmails || (userParam ? userParam.split(",") : []),
        nextLink: data["@odata.nextLink"] || data.nextLink,
        leftover: (data.leftover || []).map(stamp),
        hasMore: Boolean(data.hasMore),
        searching: Boolean(data.searching),
      };
    };
    const data = await graph.listMessages(mailbox, {
      folder,
      search: query,
      top,
      recipient: userParam,
      unread: view === "unread",
      nextLink: options.nextLink,
      leftover: options.leftover,
      generation: options.generation,
      maxFillHops: options.maxFillHops,
      onListUpdate: options.onListUpdate
        ? (page) => {
            options.onListUpdate?.(toPage(page));
          }
        : undefined,
    });
    return toPage(data);
  };
  return import.meta.env.DEV ? graphThenExpress(viaGraph, viaExpress) : viaGraph();
}

/** Related-list: sent + inbox + archive $search in parallel; paint rows as each folder returns. */
export async function loadRelatedClaimThreads(
  claimNumber: string,
  threadIds: string[] | Promise<string[]> = [],
  options: { top?: number; onRows?: (rows: GraphMessage[]) => void } = {},
): Promise<MessageListPage> {
  const mailbox = getGraphMailbox();
  const claim = String(claimNumber || "").trim();
  const found: GraphMessage[] = [];
  let ids: string[] = [];
  const add = (messages: GraphMessage[]) => {
    for (const message of messages || []) {
      if (!message?.id) continue;
      const next = withMailbox(message, mailbox);
      const index = found.findIndex((item) => item.id === next.id);
      if (index >= 0) found[index] = next;
      else found.push(next);
    }
  };
  const publish = (label: string) => {
    const rows = graph.relatedListRows(
      found.filter((message) => graph.messageMatchesClaim(message, claim, ids)),
      ids,
    );
    console.log(`[graph] related list first folder ${label} claim=${claim} ids=${ids.length} rows=${rows.length} keep only this claim include archived as well`);
    options.onRows?.(rows);
    return rows;
  };
  const crmSearch = listClaimEmailRecordsForDeal(undefined, claim)
    .catch(() => [] as Record<string, unknown>[])
    .then(async (records) => {
      const crmMessages = records.map((record) => claimEmailToMessage(record)).filter((message): message is GraphMessage => Boolean(message));
      const crmIds = crmMessages.flatMap((message) => {
        const match = String(message.conversationId || "").match(/^crm-thread:(.+)$/);
        return match ? [match[1]] : [];
      });
      ids = [...new Set([...ids, ...crmIds])];
      add(crmMessages);
      return publish("crm");
    });
  const sentSearch = claim
    ? graph.searchClaimFolder(mailbox, "sentitems", claim).then((messages) => {
        add(messages);
        return publish("sent");
      })
    : Promise.resolve([]);
  const inboxSearch = claim
    ? graph.searchClaimFolder(mailbox, "inbox", claim).then((messages) => {
        add(messages);
        return publish("inbox");
      })
    : Promise.resolve([]);
  const archiveSearch = claim
    ? graph.searchClaimFolder(mailbox, "archive", claim).then((messages) => {
        add(messages);
        return publish("archive");
      })
    : Promise.resolve([]);
  const threadSearch = Promise.resolve(threadIds)
    .catch(() => [] as string[])
    .then(async (value) => {
      ids = [...new Set([...ids, ...(value || []).map((id) => String(id || "").trim()).filter(Boolean)])];
      if (ids.length) {
        const data = await graph.listMessagesForThreadIds(mailbox, ids, {
          claimNumber: claim,
          folder: "all",
        });
        add(data.value || []);
      }
      return publish("threads");
    });
  await Promise.all([crmSearch, sentSearch, inboxSearch, archiveSearch, threadSearch]);
  const rows = publish("done");
  return {
    value: rows,
    leftover: [],
    hasMore: false,
    searching: false,
    folder: null,
    mailboxes: [mailbox],
    searchedEmails: [],
  };
}

/** Related-list claim view: every Claim Emails thread (sent originals and inbound replies). */
export function getClaimThreadMessages(
  threadIds: string[],
  folderId: MailFolderId | string = "inbox",
  options: {
    unread?: boolean;
    top?: number;
    leftover?: GraphMessage[];
    generation?: number;
    claimNumber?: string;
  } = {},
) {
  const viaGraph = async (): Promise<MessageListPage> => {
    const mailbox = getGraphMailbox();
    const folder = folderId === "archive" ? "archive" : "inbox";
    const data = await graph.listMessagesForThreadIds(mailbox, threadIds, {
      folder,
      unread: options.unread,
      top: options.top,
      leftover: options.leftover,
      generation: options.generation,
      claimNumber: options.claimNumber,
    });
    return {
      value: (data.value || []).map((message) => withMailbox(message, mailbox)),
      folder: null,
      mailboxes: [mailbox],
      searchedEmails: [],
      leftover: (data.leftover || []).map((message) => withMailbox(message, mailbox)),
      hasMore: Boolean(data.hasMore),
      searching: false,
    };
  };
  return viaGraph();
}

export function getMessage(mailbox: string, id: string, generation?: number) {
  if (isCrmMessageId(id)) {
    const cached = getCachedCrmMessage(id) || { id, subject: "(no subject)" };
    return hydrateCrmThreadMessages([cached]).then((rows) => withMailbox(rows[0] || cached, mailbox));
  }
  const viaGraph = () => graph.getMessage(mailbox, id, generation).then((message) => withMailbox(message, mailbox));
  if (!import.meta.env.DEV) return viaGraph();
  return graphThenExpress(viaGraph, () =>
    expressRequest<GraphMessage>(`/api/messages/${encodeURIComponent(id)}`, mailbox),
  );
}

type ConversationPayload = {
  value: GraphMessage[];
  claims?: ClaimLink[];
  originalMessageId?: string | null;
};

function expressConversationQuery(subject = "") {
  const params = new URLSearchParams();
  if (subject.trim()) params.set("subject", subject.trim());
  const query = params.toString();
  return query ? `?${query}` : "";
}

export function getConversation(mailbox: string, conversationId: string, subject = "", generation?: number) {
  const viaExpress = () =>
    expressRequest<ConversationPayload>(
      `/api/conversations/${encodeURIComponent(conversationId)}${expressConversationQuery(subject)}`,
      mailbox,
    );
  const viaGraph = async () => {
    const data = await graph.getConversation(mailbox, conversationId, subject, generation);
    const value = (data.value || []).map((message) => withMailbox(message, mailbox));
    const related = await claimsForConversation(value, mailbox);
    return { value, ...related };
  };
  return import.meta.env.DEV ? graphThenExpress(viaGraph, viaExpress) : viaGraph();
}

export function getMessageConversation(mailbox: string, id: string, subject = "", generation?: number) {
  const viaExpress = () =>
    expressRequest<ConversationPayload>(
      `/api/messages/${encodeURIComponent(id)}/conversation${expressConversationQuery(subject)}`,
      mailbox,
    );
  const viaGraph = async () => {
    const message = withMailbox(await graph.getMessage(mailbox, id, generation), mailbox);
    const data = await graph.getConversation(mailbox, message.conversationId || "-", subject || message.subject || "", generation);
    const value = mergeThreadMessages(mailbox, data.value || [], [message]);
    const related = await claimsForConversation(value, mailbox);
    return { value, ...related };
  };
  return import.meta.env.DEV ? graphThenExpress(viaGraph, viaExpress) : viaGraph();
}

async function expressMessageClaims(mailbox: string, id: string) {
  return expressRequest<{ claims: ClaimLink[]; originalMessageId?: string | null }>(
    `/api/messages/${encodeURIComponent(id)}/claims`,
    mailbox,
  );
}

/** Always try Express /api/messages/:id/claims, then client extract + zdbconnection. 404 is not fatal. */
export async function loadRelatedClaims(
  mailbox: string,
  id: string,
  conversation: GraphMessage[] = [],
): Promise<{ claims: ClaimLink[]; originalMessageId?: string | null }> {
  let expressClaims: ClaimLink[] = [];
  let originalMessageId: string | null = pickOriginalOutbound(conversation, mailbox)?.id || null;
  if (usesExpressFirst() || hasExpressFallback()) {
    try {
      const data = await expressMessageClaims(mailbox, id);
      expressClaims = data.claims || [];
      if (data.originalMessageId) originalMessageId = data.originalMessageId;
    } catch {
      /* 404 or tunnel down — extract in the widget and search Deals via zdbconnection */
    }
  }
  const local = await claimsForConversation(conversation, mailbox);
  if (local.originalMessageId) originalMessageId = local.originalMessageId;
  return {
    claims: local.claims.length ? replaceClaimList(expressClaims, local.claims) : expressClaims,
    originalMessageId,
  };
}

export function getMessageClaims(mailbox: string, id: string, conversation?: GraphMessage[]) {
  return loadRelatedClaims(mailbox, id, conversation || []);
}

/** Load the Graph conversation (Sent Items + Thread ID) and claim chips when a list item is opened. */
export async function openThread(mailbox: string, message: GraphMessage, generation?: number): Promise<ConversationPayload> {
  const detail = withMailbox(message, mailbox);
  let value = [detail];
  let claims: ClaimLink[] = [];
  let originalMessageId: string | null = null;
  const claim = extractClaimNumber(detail.subject);
  const threadId = threadIdFromMessage(detail);
  const graphSubject = threadId && !/Thread\s*ID/i.test(detail.subject || "") ? `Thread ID: ${threadId}` : detail.subject || "";

  if (!isCrmMessageId(detail.id) || threadId) {
    try {
      const data = await getConversation(
        mailbox,
        isCrmMessageId(detail.id) ? "-" : detail.conversationId || "-",
        graphSubject || detail.subject || "",
        generation,
      );
      value = mergeThreadMessages(mailbox, data.value || [], [detail]);
      claims = data.claims || [];
      originalMessageId = data.originalMessageId || null;
    } catch (err) {
      if (graph.isListFetchSuperseded(err)) throw err;
      value = [detail];
    }
  }

  if (!isCrmMessageId(detail.id) && !graph.hasOutboundFromMailbox(value, mailbox) && hasExpressFallback()) {
    try {
      const data = await expressRequest<ConversationPayload>(
        `/api/messages/${encodeURIComponent(detail.id)}/conversation${expressConversationQuery(detail.subject || "")}`,
        mailbox,
      );
      value = mergeThreadMessages(mailbox, value, data.value || []);
      if (data.claims?.length) claims = mergeClaimLists(claims, data.claims);
      if (data.originalMessageId) originalMessageId = data.originalMessageId;
    } catch {
      try {
        const data = await expressRequest<ConversationPayload>(
          `/api/conversations/${encodeURIComponent(detail.conversationId || "-")}${expressConversationQuery(detail.subject || "")}`,
          mailbox,
        );
        value = mergeThreadMessages(mailbox, value, data.value || []);
        if (data.claims?.length) claims = mergeClaimLists(claims, data.claims);
        if (data.originalMessageId) originalMessageId = data.originalMessageId;
      } catch {
        /* keep Graph/inbox messages */
      }
    }
  }

  try {
    const records = await listClaimEmailRecordsForDeal(undefined, claim);
    const crmMessages = records
      .map((record) => claimEmailToMessage(record))
      .filter((item): item is GraphMessage => Boolean(item))
      .filter((item) => !threadId || threadIdFromMessage(item) === threadId);
    value = dropCrmDuplicates(mergeThreadMessages(mailbox, value, crmMessages), mailbox);
    console.log(
      `[graph] include crm inbound delivered eml claim=${claim} thread=${threadId || "-"} crm=${crmMessages.length}`,
    );
  } catch (error) {
    console.warn("CRM inbound merge failed", error);
  }

  try {
    value = await hydrateCrmThreadMessages(value);
    console.log("[graph] show real emails from workdrive eml body");
  } catch (error) {
    console.warn("CRM inbound body hydrate failed", error);
  }

  const extracted = previewClaims(value, mailbox);
  claims = extracted.length ? replaceClaimList(claims, extracted) : claims;
  if (!originalMessageId) {
    originalMessageId = pickOriginalOutbound(value, mailbox)?.id || null;
  }

  return { value, claims, originalMessageId };
}

function rewriteMessageHtml(body: ItemBody | undefined, attachments: graph.GraphAttachment[]): ItemBody | undefined {
  if (!body?.content || body.contentType === "text") return body;
  const withCid = rewriteCidImages(body.content, attachments);
  return { ...body, content: replaceUnresolvedImages(withCid) };
}

function withRewrittenBodies(message: GraphMessage, attachments: graph.GraphAttachment[]): GraphMessage {
  return {
    ...message,
    body: rewriteMessageHtml(message.body, attachments),
    uniqueBody: rewriteMessageHtml(message.uniqueBody, attachments),
  };
}

async function loadAttachments(mailbox: string, messageId: string, generation?: number): Promise<graph.GraphAttachment[]> {
  const viaGraph = async () => {
    const listed = await graph.listAttachments(mailbox, messageId, generation);
    const items: graph.GraphAttachment[] = [];
    for (const item of listed.value || []) {
      if (item.contentBytes) {
        items.push(item);
        continue;
      }
      try {
        const full = await graph.getAttachment(mailbox, messageId, item.id, generation);
        items.push({ ...item, ...full });
      } catch (err) {
        if (graph.isListFetchSuperseded(err)) throw err;
        items.push(item);
      }
    }
    return items;
  };
  const viaExpress = async () => {
    const data = await expressRequest<{ value: graph.GraphAttachment[] }>(
      `/api/messages/${encodeURIComponent(messageId)}/attachments`,
      mailbox,
    );
    return data.value || [];
  };
  return import.meta.env.DEV ? graphThenExpress(viaGraph, viaExpress) : viaGraph();
}

function isDisplayableFile(item: graph.GraphAttachment): boolean {
  if (!item.isInline) return true;
  const type = (item.contentType || "").toLowerCase();
  const name = (item.name || "").toLowerCase();
  if (type.startsWith("image/")) return false;
  if (/\.(png|jpe?g|gif|webp|bmp|svg)$/i.test(name)) return false;
  return Boolean(item.name);
}

function toFileMeta(item: graph.GraphAttachment): AttachmentMeta {
  return {
    id: item.id,
    name: item.name,
    contentType: item.contentType,
    size: item.size,
    isInline: item.isInline,
    url: graph.attachmentToBlobUrl(item),
  };
}

export async function getAttachments(mailbox: string, messageId: string, generation?: number): Promise<{ value: AttachmentMeta[] }> {
  const items = await loadAttachments(mailbox, messageId, generation);
  return { value: items.filter(isDisplayableFile).map(toFileMeta) };
}

export async function prepareThreadBodies(
  mailbox: string,
  messages: GraphMessage[],
  fileMessageId: string,
  generation?: number,
): Promise<{ messages: GraphMessage[]; files: AttachmentMeta[]; filesById: Record<string, AttachmentMeta[]> }> {
  const filesById: Record<string, AttachmentMeta[]> = {};
  const cache = new Map<string, graph.GraphAttachment[]>();

  async function attachmentsFor(id: string): Promise<graph.GraphAttachment[]> {
    if (isCrmMessageId(id)) return [];
    const hit = cache.get(id);
    if (hit) return hit;
    const loaded = await loadAttachments(mailbox, id, generation);
    cache.set(id, loaded);
    return loaded;
  }

  const hydrated = await hydrateCrmThreadMessages(messages).catch(() => messages);
  const next = await Promise.all(
    hydrated.map(async (message) => {
      try {
        const attachments = await attachmentsFor(message.id);
        const files = attachments.filter(isDisplayableFile).map(toFileMeta);
        if (files.length) filesById[message.id] = files;
        return withRewrittenBodies(message, attachments);
      } catch (err) {
        if (graph.isListFetchSuperseded(err)) throw err;
        return withRewrittenBodies(message, []);
      }
    }),
  );
  return { messages: next, files: filesById[fileMessageId] || [], filesById };
}

export function attachmentUrl(mailbox: string, messageId: string, attachmentId: string, fallback?: string) {
  if (fallback) return fallback;
  const base = listApiBases()[0] || "";
  if (!base && !usesExpressFirst()) return "";
  return apiUrl(
    `/api/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}?mailbox=${encodeURIComponent(mailbox)}`,
    base,
  );
}

export function markRead(mailbox: string, id: string, isRead = true) {
  const viaGraph = () => graph.markRead(mailbox, id, isRead).then(() => ({ ok: true, isRead }));
  if (!import.meta.env.DEV) return viaGraph();
  return graphThenExpress(viaGraph, () =>
    expressRequest<{ ok: boolean }>(`/api/messages/${encodeURIComponent(id)}/read`, mailbox, {
      method: "PATCH",
      body: JSON.stringify({ isRead }),
    }),
  );
}

export function getMessageMime(mailbox: string, id: string, name?: string) {
  return graph.getMessageMime(mailbox, id, name);
}

export function getThreadAttachment(mailbox: string, message: GraphMessage, name?: string) {
  return graph.getThreadAttachment(mailbox, message, name);
}

export function sendNewEmail(mailbox: string, payload: graph.NewEmailPayload) {
  return graph.sendNewEmail(mailbox, payload);
}

export function sendComposeEmail(mailbox: string, payload: graph.ComposeEmailPayload) {
  return graph.sendComposeEmail(mailbox, payload);
}

export function emlFileName(subject: string | undefined, index: number, used: Set<string>) {
  return graph.emlFileName(subject, index, used);
}

export function replyAll(
  mailbox: string,
  id: string,
  comment: string,
  options: graph.ReplyAllOptions = {},
) {
  const viaGraph = () => graph.replyAll(mailbox, id, comment, options).then(() => ({ ok: true }));
  if (!import.meta.env.DEV) return viaGraph();
  return graphThenExpress(viaGraph, () =>
    expressRequest<{ ok: boolean }>(`/api/messages/${encodeURIComponent(id)}/replyAll`, mailbox, {
      method: "POST",
      body: JSON.stringify({
        comment,
        toRecipients: options.toRecipients,
        ccRecipients: options.ccRecipients,
        replyTo: options.replyTo,
        signatureHtml: options.signatureHtml,
        signatureText: options.signatureText,
        attachments: options.attachments,
      }),
    }),
  );
}

export function archiveMessage(mailbox: string, id: string) {
  const viaGraph = () => graph.archiveMessage(mailbox, id).then(() => ({ ok: true }));
  if (!import.meta.env.DEV) return viaGraph();
  return graphThenExpress(viaGraph, () =>
    expressRequest<{ ok: boolean }>(`/api/messages/${encodeURIComponent(id)}/archive`, mailbox, {
      method: "POST",
    }),
  );
}

export function unarchiveMessage(mailbox: string, id: string) {
  const viaGraph = () => graph.unarchiveMessage(mailbox, id).then(() => ({ ok: true }));
  if (!import.meta.env.DEV) return viaGraph();
  return graphThenExpress(viaGraph, () =>
    expressRequest<{ ok: boolean }>(`/api/messages/${encodeURIComponent(id)}/unarchive`, mailbox, {
      method: "POST",
    }),
  );
}

export function hasOptionalApiOverride(): boolean {
  return hasExpressFallback();
}
