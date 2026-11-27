import type { GraphFolder, GraphMessage, Recipient } from "./types";
import { invokeGraph, invokeGraphRaw, type ConnectionRequest } from "./zoho";

const GRAPH = "https://graph.microsoft.com/v1.0";

/** Lean list fields only — never $select body/uniqueBody on collection GETs. */
const MESSAGE_LIST_SELECT = [
  "id",
  "subject",
  "from",
  "receivedDateTime",
  "bodyPreview",
  "isRead",
  "conversationId",
  "replyTo",
  "toRecipients",
  "ccRecipients",
  "hasAttachments",
].join(",");

const MESSAGE_DETAIL_SELECT = `${MESSAGE_LIST_SELECT},sentDateTime,sender,bccRecipients,importance,parentFolderId,flag,webLink,isDraft,categories,body,uniqueBody,internetMessageId`;
/** List/thread queries omit uniqueBody — Graph often rejects it on collection GETs. */
const MESSAGE_THREAD_SELECT = `${MESSAGE_LIST_SELECT},sentDateTime,sender,internetMessageId,isDraft`;

/** Initial try + 2 short retries. Do not retry-storm 503/429. */
const MAX_GRAPH_ATTEMPTS = 3;

type GraphError = Error & {
  status?: number;
  graph?: unknown;
  connectionMissing?: boolean;
  graphSetup?: boolean;
  functionMissing?: boolean;
  graphHopTimeout?: boolean;
};

type GraphJobScope = "list" | "detail" | "mutation" | "scan" | "meta";

type GraphJob = {
  run: () => Promise<unknown>;
  generation?: number;
  scope: GraphJobScope;
  orphaned?: boolean;
  resolve: (value: unknown) => void;
  reject: (reason: unknown) => void;
};

type GraphFetchOptions = {
  method?: string;
  body?: unknown;
  parameters?: Record<string, string>;
  generation?: number;
  scope?: GraphJobScope;
};

let listGeneration = 0;
let detailGeneration = 0;
let exclusiveBusy = false;
let exclusiveJob: GraphJob | null = null;
let scanInFlight = 0;
const runningScans = new Set<GraphJob>();
const graphJobs: GraphJob[] = [];
const SCAN_CONCURRENCY = 4;

function encodeMailbox(mailbox: string): string {
  return encodeURIComponent(mailbox);
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export function listFetchSupersededError(): Error {
  return Object.assign(new Error("List fetch superseded"), {
    name: "ListFetchSupersededError",
    superseded: true,
    code: "LIST_FETCH_SUPERSEDED",
  });
}

export function isListFetchSuperseded(err: unknown): boolean {
  if (!err || typeof err !== "object") return false;
  const rec = err as Record<string, unknown>;
  return rec.superseded === true || rec.code === "LIST_FETCH_SUPERSEDED" || (err instanceof Error && err.name === "ListFetchSupersededError");
}

function isListFamilyScope(scope: GraphJobScope): boolean {
  return scope === "list" || scope === "scan" || scope === "meta";
}

function currentGeneration(scope: GraphJobScope): number {
  return scope === "detail" ? detailGeneration : listGeneration;
}

function isGenerationStale(scope: GraphJobScope, generation?: number): boolean {
  if (generation == null || scope === "mutation") return false;
  return generation !== currentGeneration(scope);
}

function dropStaleGraphJobs(scopes: GraphJobScope | GraphJobScope[], generation: number) {
  const wanted = new Set(Array.isArray(scopes) ? scopes : [scopes]);
  const kept: GraphJob[] = [];
  for (const job of graphJobs) {
    if (wanted.has(job.scope) && job.generation != null && job.generation !== generation) {
      job.reject(listFetchSupersededError());
    } else {
      kept.push(job);
    }
  }
  graphJobs.length = 0;
  graphJobs.push(...kept);
}

function orphanJob(job: GraphJob) {
  if (job.orphaned) return;
  job.orphaned = true;
  job.reject(listFetchSupersededError());
}

/** Drop queued + in-flight sent-scan / hydrate / stale list hops so All Users is not blocked. */
function preemptStaleRunningJobs() {
  if (exclusiveJob && isListFamilyScope(exclusiveJob.scope) && isGenerationStale(exclusiveJob.scope, exclusiveJob.generation)) {
    orphanJob(exclusiveJob);
    exclusiveJob = null;
    exclusiveBusy = false;
  }
  for (const job of [...runningScans]) {
    if (isGenerationStale(job.scope, job.generation)) orphanJob(job);
  }
}

/** Cancel queued list/folder/sent-scan Graph jobs from a previous Inbox | Archived (or User) load. */
export function invalidateListFetches(): number {
  listGeneration += 1;
  dropStaleGraphJobs(["list", "scan", "meta"], listGeneration);
  preemptStaleRunningJobs();
  pumpGraphQueue();
  return listGeneration;
}

/** Cancel queued conversation/detail hops so they cannot block a new folder list GET. */
export function invalidateDetailFetches(): number {
  detailGeneration += 1;
  dropStaleGraphJobs("detail", detailGeneration);
  if (exclusiveJob?.scope === "detail" && isGenerationStale("detail", exclusiveJob.generation)) {
    orphanJob(exclusiveJob);
    exclusiveJob = null;
    exclusiveBusy = false;
  }
  pumpGraphQueue();
  return detailGeneration;
}

function jobPriority(scope: GraphJobScope): number {
  if (scope === "list") return 50;
  if (scope === "mutation") return 40;
  if (scope === "detail") return 30;
  if (scope === "meta") return 20;
  return 10;
}

function takeNextJob(predicate: (job: GraphJob) => boolean): GraphJob | undefined {
  let best = -1;
  let bestPri = -1;
  for (let i = 0; i < graphJobs.length; i += 1) {
    const job = graphJobs[i];
    if (!predicate(job)) continue;
    if (isGenerationStale(job.scope, job.generation)) {
      job.reject(listFetchSupersededError());
      graphJobs.splice(i, 1);
      i -= 1;
      continue;
    }
    const pri = jobPriority(job.scope);
    if (pri > bestPri) {
      bestPri = pri;
      best = i;
    }
  }
  if (best < 0) return undefined;
  return graphJobs.splice(best, 1)[0];
}

function settleJob(job: GraphJob, kind: "resolve" | "reject", value: unknown) {
  if (job.orphaned) return;
  if (kind === "resolve") job.resolve(value);
  else job.reject(value);
}

function runExclusive(job: GraphJob) {
  exclusiveBusy = true;
  exclusiveJob = job;
  job
    .run()
    .then(
      (value) => settleJob(job, "resolve", value),
      (err) => settleJob(job, "reject", err),
    )
    .finally(() => {
      if (exclusiveJob === job) {
        exclusiveJob = null;
        exclusiveBusy = false;
      }
      pumpGraphQueue();
    });
}

function runScan(job: GraphJob) {
  scanInFlight += 1;
  runningScans.add(job);
  job
    .run()
    .then(
      (value) => settleJob(job, "resolve", value),
      (err) => settleJob(job, "reject", err),
    )
    .finally(() => {
      runningScans.delete(job);
      scanInFlight -= 1;
      pumpGraphQueue();
    });
}

function pumpGraphQueue() {
  if (!exclusiveBusy) {
    const exclusive = takeNextJob((job) => job.scope !== "scan");
    if (exclusive) {
      runExclusive(exclusive);
      return;
    }
  }
  if (exclusiveBusy) return;
  while (scanInFlight < SCAN_CONCURRENCY) {
    const scan = takeNextJob((job) => job.scope === "scan");
    if (!scan) break;
    runScan(scan);
  }
}

function enqueueGraph<T>(task: () => Promise<T>, meta?: { generation?: number; scope?: GraphJobScope }): Promise<T> {
  const scope = meta?.scope || "mutation";
  const generation = meta?.generation;
  return new Promise<T>((resolve, reject) => {
    if (isGenerationStale(scope, generation)) {
      reject(listFetchSupersededError());
      return;
    }
    graphJobs.push({
      run: task,
      generation,
      scope,
      resolve: (value) => resolve(value as T),
      reject,
    });
    pumpGraphQueue();
  });
}

function isGraphUnavailable(err: unknown): boolean {
  if (isListFetchSuperseded(err)) return false;
  const rec = err && typeof err === "object" ? (err as Record<string, unknown>) : null;
  if (rec?.graphHopTimeout === true || rec?.graphSetup === true || rec?.functionMissing === true || rec?.connectionMissing === true || rec?.standaloneRequired === true) return true;
  const message = err instanceof Error ? err.message : "";
  return /hung \/ no response after 20s|Mail could not load from Microsoft Graph|Allow login\.microsoftonline\.com and graph\.microsoft\.com|getOrgVariable\("graph"\)/i.test(
    message,
  );
}

function shouldStopGraphWalk(err: unknown): boolean {
  return isListFetchSuperseded(err) || isGraphUnavailable(err);
}

function shouldRetryGraph(status: number | undefined, data: unknown): boolean {
  if (status === 429 || status === 503) return true;
  const record = data && typeof data === "object" ? (data as Record<string, unknown>) : null;
  const nested = record?.error && typeof record.error === "object" ? (record.error as Record<string, unknown>) : null;
  const code = String(nested?.code || record?.code || "");
  const message = String(nested?.message || record?.message || "");
  return /throttl|MailboxConcurrency|ApplicationThrottled|TooManyRequests/i.test(`${code} ${message}`);
}

function graphBusyError(status: number, cause?: GraphError): GraphError {
  const message =
    status === 429
      ? "Graph is busy (429). Microsoft Graph throttled the request. Wait a moment and press Refresh."
      : "Graph is busy (503). Microsoft Graph or zdbconnection is overloaded. Wait a moment and press Refresh.";
  return Object.assign(new Error(message), {
    status,
    graph: cause?.graph,
    graphThrottled: true,
  });
}

function retryDelayMs(attempt: number): number {
  return attempt === 0 ? 400 : 1200;
}

async function graphFetchOnce<T>(
  path: string,
  options: { method?: string; body?: unknown; parameters?: Record<string, string> } = {},
): Promise<T> {
  const method = options.method || "GET";
  const url = graphUrlWithQuery(path, options.parameters);
  let lastError: GraphError | null = null;

  for (let attempt = 0; attempt < MAX_GRAPH_ATTEMPTS; attempt += 1) {
    try {
      const request: ConnectionRequest = { url, method };
      if (options.body != null) request.body = options.body;
      const data = await invokeGraph(request);
      return data as T;
    } catch (err) {
      const error = err as GraphError;
      lastError = error;
      if (isListFetchSuperseded(error) || error.connectionMissing || error.graphSetup || error.graphHopTimeout || isGraphUnavailable(error)) throw error;
      if (shouldRetryGraph(error.status, error.graph) && attempt < MAX_GRAPH_ATTEMPTS - 1) {
        await sleep(retryDelayMs(attempt));
        continue;
      }
      if (error.status === 503 || error.status === 429) throw graphBusyError(error.status, error);
      throw error;
    }
  }

  if (lastError?.status === 503 || lastError?.status === 429) throw graphBusyError(lastError.status, lastError);
  throw lastError || new Error("Graph request failed");
}

function encodeODataKey(key: string): string {
  return encodeURIComponent(key).replace(/%24/g, "$");
}

/** Put Graph $select/$top/$filter/$search on the URL. */
function graphUrlWithQuery(path: string, extra?: Record<string, string>): string {
  const raw = path.startsWith("http") ? path : `${GRAPH}${path}`;
  if (!extra || !Object.keys(extra).length) return raw;

  const qIndex = raw.indexOf("?");
  const base = qIndex >= 0 ? raw.slice(0, qIndex) : raw;
  const merged: Record<string, string> = { ...extra };
  if (qIndex >= 0) {
    const parsed = new URLSearchParams(raw.slice(qIndex + 1));
    for (const [key, value] of parsed.entries()) {
      if (!(key in merged)) merged[key] = value;
    }
  }

  const parts: string[] = [];
  if (merged.$search) {
    parts.push(`$search=${encodeURIComponent(merged.$search)}`);
    delete merged.$search;
  }
  for (const [key, value] of Object.entries(merged)) {
    if (value == null || value === "") continue;
    parts.push(`${encodeODataKey(key)}=${encodeURIComponent(value)}`);
  }
  return parts.length ? `${base}?${parts.join("&")}` : base;
}

export async function graphFetch<T>(path: string, options: GraphFetchOptions = {}): Promise<T> {
  const scope =
    options.scope ||
    (options.method && options.method !== "GET" ? "mutation" : options.generation != null ? "list" : "mutation");
  return enqueueGraph(() => {
    if (isGenerationStale(scope, options.generation)) throw listFetchSupersededError();
    return graphFetchOnce<T>(path, options);
  }, { generation: options.generation, scope });
}

function stripHtml(content: string | undefined): string {
  return String(content || "")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/\s+/g, " ")
    .trim();
}

function hasMeaningfulContent(body?: { content?: string } | null): boolean {
  return stripHtml(body?.content).length > 0;
}

function bodyScore(message: GraphMessage | null | undefined): number {
  return (
    stripHtml(message?.body?.content).length +
    stripHtml(message?.uniqueBody?.content).length +
    String(message?.bodyPreview || "").trim().length
  );
}

function ensureBody(message: GraphMessage | null): GraphMessage | null {
  if (!message) return message;
  if (hasMeaningfulContent(message.body) || hasMeaningfulContent(message.uniqueBody)) return message;
  const preview = String(message.bodyPreview || "").trim();
  if (!preview) return message;
  return {
    ...message,
    body: { contentType: "text", content: preview },
  };
}

function mailFolderPath(folder: string): string {
  if (folder === "archive") return "/mailFolders/archive";
  if (folder && folder !== "all") return `/mailFolders/${encodeURIComponent(folder)}`;
  return "/mailFolders/inbox";
}

export async function getFolder(mailbox: string, folderId: string, generation?: number): Promise<GraphFolder> {
  const wellKnown =
    folderId === "inbox" ||
    folderId === "sentitems" ||
    folderId === "drafts" ||
    folderId === "deleteditems" ||
    folderId === "archive";
  const folderPath = wellKnown ? folderId : encodeURIComponent(folderId);
  return graphFetch<GraphFolder>(`/users/${encodeMailbox(mailbox)}/mailFolders/${folderPath}`, {
    parameters: { $select: "id,displayName,unreadItemCount,totalItemCount,wellKnownName" },
    generation,
    scope: generation != null ? "meta" : undefined,
  });
}

type MessagePage = {
  value?: GraphMessage[];
  "@odata.nextLink"?: string;
  nextLink?: string;
  searchedEmails?: string[];
  leftover?: GraphMessage[];
  hasMore?: boolean;
  searching?: boolean;
};

export type GraphListOptions = {
  folder?: string;
  search?: string;
  top?: number;
  recipient?: string;
  unread?: boolean;
  nextLink?: string;
  leftover?: GraphMessage[];
  generation?: number;
  maxFillHops?: number;
  onListUpdate?: (page: MessagePage) => void;
};

function nextLinkBelongsToFolder(nextLink: string | undefined, folder: string): boolean {
  if (!nextLink) return true;
  const archive = /mailFolders\/archive/i.test(nextLink);
  const inbox = /mailFolders\/inbox/i.test(nextLink);
  if (folder === "archive") return !inbox;
  if (folder === "inbox" || folder === "all" || !folder) return !archive;
  return true;
}

/** All Users leftover/nextLink is a folder listing — never the selected-user source. */
function isAllUsersFolderLink(nextLink: string | undefined): boolean {
  if (!nextLink) return false;
  if (!/mailFolders\/(inbox|archive)\/messages/i.test(nextLink)) return false;
  return !/conversationId/i.test(nextLink);
}

function assertListCurrent(generation?: number) {
  if (generation != null && isGenerationStale("list", generation)) throw listFetchSupersededError();
}

function parseRecipientEmails(value: string | string[] | null | undefined): string[] {
  const raw = Array.isArray(value) ? value.join(",") : String(value || "");
  const seen = new Set<string>();
  const emails: string[] = [];
  for (const part of raw.split(/[,;\s]+/)) {
    const email = part.trim().toLowerCase().replace(/"/g, "");
    if (!email.includes("@") || seen.has(email)) continue;
    seen.add(email);
    emails.push(email);
  }
  return emails;
}

/** List paging: Graph $top is the UI page size (10/20/50). One Graph page per UI page.
 * Extra nextLink hops only fill the current page after inbound/DSN (or Reply-To) filters drop rows.
 * Do not prefetch a 2000-message list buffer.
 *
 * Unread: prefer $filter=isRead eq false + $orderby=receivedDateTime desc.
 * If Graph rejects that combo, retry without $orderby, then without $filter (client unread + fill).
 *
 * Search: Graph $search cannot combine with $orderby or $filter. All Users search uses
 * $search + $top + nextLink. Unread+search filters isRead client-side and fills from nextLink.
 *
 * Selected user is a separate Graph fetch — never the All Users leftover / nextLink.
 * Primary: list Sent Items newest-first ($top=50, $orderby=sentDateTime desc) and
 * client-filter Reply-To. Graph rejects replyTo/any $filter. $search is fallback
 * only when the list scan finds zero Reply-To originals (and then replyTo must match).
 * Inbox: conversationId $filter without $orderby (filter+orderby is InefficientFilter),
 * then Thread ID $search until pageSize inbound. Do not walk the global inbox.
 * All Users never enters this path.
 */
const DEFAULT_PAGE_TOP = 20;
const MAX_FILL_HOPS = 4;
const SENT_LIST_TOP = 50;
const SENT_LIST_MAX_PAGES = 12;
const SENT_LIST_FILL_MAX_PAGES = 80;
const SENT_SEARCH_TOP = 50;
const REPLYTO_HYDRATE_MAX = 12;
const REPLYTO_HYDRATE_BATCH = 4;

function sortNewestReceived(messages: GraphMessage[]): GraphMessage[] {
  return [...messages].sort((a, b) => {
    const aTime = Date.parse(a.receivedDateTime || a.sentDateTime || "0") || 0;
    const bTime = Date.parse(b.receivedDateTime || b.sentDateTime || "0") || 0;
    return bTime - aTime;
  });
}

function isDeliveryStatus(message: GraphMessage | null | undefined): boolean {
  const subject = String(message?.subject || "");
  const from = fromAddress(message);
  return /^\s*undeliverable\b/i.test(subject) || /microsoftexchange|mailer-daemon|postmaster/i.test(from);
}

function humanReplyToAddresses(message: GraphMessage | null | undefined, mailbox: string): string[] {
  const box = mailboxAddress(mailbox);
  const seen = new Set<string>();
  const addresses: string[] = [];
  for (const recipient of message?.replyTo || []) {
    const address = String(recipient.emailAddress?.address || "").trim().toLowerCase();
    if (!address || address === box || seen.has(address)) continue;
    seen.add(address);
    addresses.push(address);
  }
  return addresses;
}

const SENT_REPLY_SELECT =
  "id,conversationId,subject,replyTo,toRecipients,ccRecipients,sentDateTime,from,receivedDateTime";
const INBOX_MATCH_SELECT = MESSAGE_LIST_SELECT;
const SENT_INDEX_BLOCKING_TIMEOUT_MS = 8_000;
const SENT_INDEX_TTL_MS = 5 * 60 * 1000;
const INBOX_CONV_FILTER_BATCH = 12;

type SentReplyIndex = {
  originals: GraphMessage[];
  items: GraphMessage[];
  convIds: string[];
  threadIds: string[];
  scanned: number;
  at: number;
  complete: boolean;
  nextLink?: string;
  servedInboundIds?: string[];
  hydratedConvIds?: string[];
  pendingConvIds?: string[];
};

const sentReplyIndexCache = new Map<string, SentReplyIndex>();
const activeSentScans = new Map<string, number>();

export function clearSentReplyIndexCache() {
  sentReplyIndexCache.clear();
  activeSentScans.clear();
}

function withTimeout<T>(promise: Promise<T>, ms: number, label: string): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timeout = new Promise<never>((_, reject) => {
    timer = setTimeout(() => {
      reject(
        Object.assign(new Error(`${label} timed out after 8s.`), {
          status: 504,
          sentItemsTimeout: true,
        }),
      );
    }, ms);
  });
  return Promise.race([promise, timeout]).finally(() => {
    if (timer !== undefined) clearTimeout(timer);
  });
}

function pageTop(top?: number): number {
  const n = Math.floor(Number(top) || DEFAULT_PAGE_TOP);
  if (n === 10 || n === 20 || n === 50) return n;
  return DEFAULT_PAGE_TOP;
}

async function fetchGraphPage(
  pathOrLink: string,
  parameters?: Record<string, string>,
  generation?: number,
  scope?: GraphJobScope,
): Promise<MessagePage> {
  assertListCurrent(generation);
  return graphFetch<MessagePage>(pathOrLink, {
    ...(parameters ? { parameters } : {}),
    generation,
    scope: scope || (generation != null ? "list" : undefined),
  });
}

/** One Graph GET. $top is the UI page size. Prefer $orderby; $search cannot mix with $orderby/$filter. */
async function requestFolderPage(
  mailbox: string,
  folder: string,
  options: {
    top: number;
    search?: string;
    unread?: boolean;
    nextLink?: string;
    select?: string;
    dateField?: "receivedDateTime" | "sentDateTime";
    generation?: number;
  },
): Promise<MessagePage> {
  const generation = options.generation;
  const nextLink = nextLinkBelongsToFolder(options.nextLink, folder) ? options.nextLink : undefined;
  if (nextLink) return fetchGraphPage(nextLink, undefined, generation);

  const path = `/users/${encodeMailbox(mailbox)}${mailFolderPath(folder)}/messages`;
  const top = String(options.top);
  const select = options.select || MESSAGE_LIST_SELECT;
  const search = kqlLiteral(options.search || "");
  if (search) {
    return fetchGraphPage(path, { $top: top, $select: select, $search: `"${search}"` }, generation);
  }

  const orderby =
    options.dateField === "sentDateTime" ? "sentDateTime desc" : "receivedDateTime desc";
  const attempts: Record<string, string>[] = [];
  if (options.unread) {
    attempts.push({ $top: top, $select: select, $orderby: orderby, $filter: "isRead eq false" });
    attempts.push({ $top: top, $select: select, $filter: "isRead eq false" });
  }
  attempts.push({ $top: top, $select: select, $orderby: orderby });
  attempts.push({ $top: top, $select: select });

  let lastError: unknown;
  for (const parameters of attempts) {
    try {
      return await fetchGraphPage(path, parameters, generation);
    } catch (err) {
      if (shouldStopGraphWalk(err)) throw err;
      lastError = err;
    }
  }
  throw lastError instanceof Error ? lastError : new Error("Graph list request failed");
}

function dedupeMessages(messages: GraphMessage[]): GraphMessage[] {
  const seen = new Set<string>();
  const out: GraphMessage[] = [];
  for (const message of messages) {
    if (!message?.id || seen.has(message.id)) continue;
    seen.add(message.id);
    out.push(message);
  }
  return out;
}

const USER_INBOX_FILL_HOPS = 30;

function keepDirectInboundForUser(
  mailbox: string,
  wanted: string[],
  unread: boolean,
  searchTerm: string,
): (message: GraphMessage) => boolean {
  const needle = String(searchTerm || "").toLowerCase();
  return (message: GraphMessage) => {
    if (!message?.id) return false;
    if (isDeliveryStatus(message)) return false;
    if (!isInbound(message, mailbox)) return false;
    if (unread && message.isRead !== false) return false;
    if (!messageInvolvesUser(message, wanted)) return false;
    if (needle) {
      const hay = `${message.subject || ""} ${message.bodyPreview || ""} ${fromAddress(message)}`.toLowerCase();
      if (!hay.includes(needle)) return false;
    }
    return true;
  };
}

async function listInboxAddressedToUser(
  mailbox: string,
  folder: string,
  wanted: string[],
  pageSize: number,
  unread: boolean,
  searchTerm: string,
  generation?: number,
  nextLink?: string,
  leftover?: GraphMessage[],
): Promise<{ value: GraphMessage[]; nextLink?: string; leftover: GraphMessage[]; hasMore: boolean; hops: number }> {
  const keep = keepDirectInboundForUser(mailbox, wanted, unread, searchTerm);
  let first: MessagePage | null = null;
  const seed = (leftover || []).filter(keep);
  if (seed.length < pageSize) {
    first = await requestFolderPage(mailbox, folder, {
      top: pageSize,
      search: searchTerm,
      unread,
      nextLink: nextLink && !isAllUsersFolderLink(nextLink) ? nextLink : undefined,
      generation,
    });
  }
  return fillVisiblePage(first, {
    pageSize,
    keep,
    leftover: seed,
    nextLink,
    generation,
    maxFillHops: USER_INBOX_FILL_HOPS,
  });
}

async function fillVisiblePage(
  first: MessagePage | null,
  {
    pageSize,
    keep,
    leftover,
    nextLink,
    generation,
    maxFillHops,
  }: {
    pageSize: number;
    keep: (message: GraphMessage) => boolean;
    leftover?: GraphMessage[];
    nextLink?: string;
    generation?: number;
    maxFillHops?: number;
  },
): Promise<{ value: GraphMessage[]; nextLink?: string; leftover: GraphMessage[]; hasMore: boolean; hops: number }> {
  const pending = dedupeMessages([...(leftover || []).filter(keep)]);
  let link = first ? first["@odata.nextLink"] : nextLink;
  let hops = first ? 1 : 0;
  if (first) pending.push(...(first.value || []).filter(keep));
  const unique = dedupeMessages(pending);
  const hopLimit = maxFillHops == null ? MAX_FILL_HOPS : Math.max(0, maxFillHops);

  while (unique.length < pageSize && link && hops < hopLimit) {
    assertListCurrent(generation);
    const page = await fetchGraphPage(link, undefined, generation);
    unique.push(...(page.value || []).filter(keep));
    const merged = dedupeMessages(unique);
    unique.length = 0;
    unique.push(...merged);
    link = page["@odata.nextLink"];
    hops += 1;
  }

  const value = unique.slice(0, pageSize);
  const rest = unique.slice(pageSize);
  return {
    value,
    nextLink: link,
    leftover: rest,
    hasMore: rest.length > 0 || Boolean(link),
    hops,
  };
}

function originalReplyToMatchesUser(outbound: GraphMessage | null | undefined, emails: string[], mailbox: string): boolean {
  const box = mailboxAddress(mailbox);
  const wanted = new Set(parseRecipientEmails(emails));
  wanted.delete(box);
  if (!wanted.size) return false;
  return humanReplyToAddresses(outbound, mailbox).some((address) => wanted.has(address));
}

function isOriginalMailboxOutbound(message: GraphMessage | null | undefined, mailbox: string): boolean {
  return fromAddress(message) === mailboxAddress(mailbox);
}

function outboundAssignedUserAddresses(outbound: GraphMessage | null | undefined, mailbox: string): string[] {
  const box = mailboxAddress(mailbox);
  const seen = new Set<string>();
  const addresses: string[] = [];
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

/**
 * correspondence@ outbound assigned to this user: explicit Reply-To, or To/Cc/Bcc when Reply-To
 * names no other analyst (only blank / shared mailbox).
 */
function userOwnsOriginalOutbound(outbound: GraphMessage | null | undefined, emails: string[], mailbox: string): boolean {
  if (!isOriginalMailboxOutbound(outbound, mailbox)) return false;
  if (originalReplyToMatchesUser(outbound, emails, mailbox)) return true;
  const replyHumans = humanReplyToAddresses(outbound, mailbox);
  if (replyHumans.length) return false;
  const box = mailboxAddress(mailbox);
  const wanted = new Set(parseRecipientEmails(emails));
  wanted.delete(box);
  return outboundAssignedUserAddresses(outbound, mailbox).some((address) => wanted.has(address));
}

/** correspondence@ outbound whose Reply-To is this user. Blank replyTo is not a match. */
function isCandidateOriginalForUser(outbound: GraphMessage | null | undefined, emails: string[], mailbox: string): boolean {
  return userOwnsOriginalOutbound(outbound, emails, mailbox);
}

function replyToSearchKql(emails: string[], extraSearch = ""): string {
  const terms = emails.map((email) => email.replace(/"/g, "")).filter(Boolean);
  let kql = terms.length > 1 ? `(${terms.join(" OR ")})` : terms[0] || "";
  const extra = extraSearch.replace(/"/g, "").trim();
  if (extra) kql = kql ? `${kql} AND ${extra}` : extra;
  return kql;
}

function sentIndexKey(mailbox: string, emails: string[]): string {
  return `${mailboxAddress(mailbox)}|${[...emails].map((email) => email.toLowerCase()).sort().join(",")}`;
}

function countReplyToMatches(messages: GraphMessage[], mailbox: string, emails: string[]): number {
  return messages.filter((message) => isCandidateOriginalForUser(message, emails, mailbox)).length;
}

async function fetchMessagesReplyTo(
  mailbox: string,
  ids: string[],
  generation?: number,
  scope: GraphJobScope = "scan",
): Promise<Map<string, GraphMessage>> {
  const map = new Map<string, GraphMessage>();
  const unique = [...new Set(ids)].filter(Boolean).slice(0, REPLYTO_HYDRATE_MAX);
  if (!unique.length) return map;

  for (let i = 0; i < unique.length; i += REPLYTO_HYDRATE_BATCH) {
    assertListCurrent(generation);
    const chunk = unique.slice(i, i + REPLYTO_HYDRATE_BATCH);
    const results = await Promise.all(
      chunk.map(async (id) => {
        try {
          return await graphFetch<GraphMessage>(`/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(id)}`, {
            parameters: { $select: SENT_REPLY_SELECT },
            generation,
            scope,
          });
        } catch (err) {
          if (shouldStopGraphWalk(err)) throw err;
          return null;
        }
      }),
    );
    for (const message of results) {
      if (message?.id) map.set(message.id, message);
    }
  }
  return map;
}

function needsReplyToHydration(message: GraphMessage, mailbox: string): boolean {
  if (!message?.id || message.replyTo?.length) return false;
  if (message.from || message.sender) return isOriginalMailboxOutbound(message, mailbox);
  return true;
}

function mergeHydratedReplyTo(messages: GraphMessage[], details: Map<string, GraphMessage>): GraphMessage[] {
  if (!details.size) return messages;
  return messages.map((message) => {
    const extra = details.get(message.id);
    if (!extra) return message;
    return {
      ...message,
      replyTo: extra.replyTo?.length ? extra.replyTo : message.replyTo,
      conversationId: message.conversationId || extra.conversationId,
      subject: message.subject || extra.subject,
      from: message.from || extra.from,
      sentDateTime: message.sentDateTime || extra.sentDateTime,
    };
  });
}

async function hydrateMissingReplyTo(
  mailbox: string,
  messages: GraphMessage[],
  generation?: number,
  scope: GraphJobScope = "scan",
  emails?: string[],
): Promise<GraphMessage[]> {
  const candidates = messages.filter((message) => needsReplyToHydration(message, mailbox));
  if (!candidates.length) return messages;
  let merged = messages;
  for (let i = 0; i < candidates.length && i < REPLYTO_HYDRATE_MAX; i += REPLYTO_HYDRATE_BATCH) {
    const details = await fetchMessagesReplyTo(
      mailbox,
      candidates.slice(i, i + REPLYTO_HYDRATE_BATCH).map((message) => message.id),
      generation,
      scope,
    );
    merged = mergeHydratedReplyTo(merged, details);
  }
  return merged;
}

function indexFromScanned(scanned: GraphMessage[], mailbox: string, emails: string[], extra?: Partial<SentReplyIndex>): SentReplyIndex {
  const originals = scanned.filter((message) => isCandidateOriginalForUser(message, emails, mailbox));
  const convIds = new Set<string>();
  const threadIds = new Set<string>();
  for (const outbound of originals) rememberOriginal(outbound, convIds, threadIds);
  return {
    originals,
    items: scanned,
    convIds: [...convIds],
    threadIds: [...threadIds],
    scanned: scanned.length,
    at: Date.now(),
    complete: Boolean(extra?.complete),
    nextLink: extra?.nextLink,
    hydratedConvIds: extra?.hydratedConvIds,
    pendingConvIds: extra?.pendingConvIds,
    servedInboundIds: extra?.servedInboundIds,
  };
}

async function fetchSentListPage(
  mailbox: string,
  nextLink: string | undefined,
  generation?: number,
  scope: GraphJobScope = "scan",
): Promise<MessagePage> {
  if (nextLink) return fetchGraphPage(nextLink, undefined, generation, scope);
  const path = `/users/${encodeMailbox(mailbox)}/mailFolders/sentitems/messages`;
  try {
    return await fetchGraphPage(
      path,
      { $top: String(SENT_LIST_TOP), $select: SENT_REPLY_SELECT, $orderby: "sentDateTime desc" },
      generation,
      scope,
    );
  } catch (err) {
    if (shouldStopGraphWalk(err)) throw err;
    return fetchGraphPage(path, { $top: String(SENT_LIST_TOP), $select: SENT_REPLY_SELECT }, generation, scope);
  }
}

/** $search fallback only when the newest-first list finds zero Reply-To originals. */
async function searchSentItemsReplyToFallback(
  mailbox: string,
  emails: string[],
  generation?: number,
): Promise<GraphMessage[]> {
  const query = kqlLiteral(replyToSearchKql(emails));
  if (!query) return [];
  try {
    const page = await withTimeout(
      graphFetch<MessagePage>(`/users/${encodeMailbox(mailbox)}/mailFolders/sentitems/messages`, {
        parameters: {
          $top: String(SENT_SEARCH_TOP),
          $select: SENT_REPLY_SELECT,
          $search: `"${query}"`,
        },
        generation,
        scope: generation != null ? "list" : "scan",
      }),
      SENT_INDEX_BLOCKING_TIMEOUT_MS,
      "Sent Items Reply-To search",
    );
    const hydrated = await hydrateMissingReplyTo(mailbox, page.value || [], generation, "scan", emails);
    return hydrated.filter((message) => isCandidateOriginalForUser(message, emails, mailbox));
  } catch (err) {
    if (shouldStopGraphWalk(err)) throw err;
    console.warn("[graph] sent $search fallback failed", err);
    return [];
  }
}

/** Newest-first Sent list + client replyTo. Bounded pages; $search only if still zero matches. */
async function listSentItemsByReplyTo(
  mailbox: string,
  emails: string[],
  generation?: number,
  seed: GraphMessage[] = [],
  nextLink?: string,
  maxPages = SENT_LIST_MAX_PAGES,
  stopOriginals = 40,
  onProgress?: (items: GraphMessage[]) => Promise<void> | void,
): Promise<{ items: GraphMessage[]; nextLink?: string; pages: number }> {
  const started = Date.now();
  let items = dedupeMessages(seed);
  let link = nextLink;
  let pages = items.length ? Math.max(1, Math.ceil(items.length / SENT_LIST_TOP)) : 0;
  const scope: GraphJobScope = generation != null && pages === 0 ? "list" : "scan";
  items = await hydrateMissingReplyTo(mailbox, items, generation, scope, emails);
  let matches = countReplyToMatches(items, mailbox, emails);

  if (!items.length) {
    const first = await withTimeout(
      fetchSentListPage(mailbox, undefined, generation, scope),
      SENT_INDEX_BLOCKING_TIMEOUT_MS,
      "Sent Items Reply-To list",
    );
    items = first.value || [];
    link = first["@odata.nextLink"];
    pages = 1;
    items = await hydrateMissingReplyTo(mailbox, items, generation, scope, emails);
    matches = countReplyToMatches(items, mailbox, emails);
    if (matches > 0) await onProgress?.(items);
  }

  while (link && matches < stopOriginals && pages < maxPages) {
    assertListCurrent(generation);
    try {
      const page = await withTimeout(
        fetchSentListPage(mailbox, link, generation, "scan"),
        SENT_INDEX_BLOCKING_TIMEOUT_MS,
        "Sent Items Reply-To list",
      );
      items = dedupeMessages([...items, ...(page.value || [])]);
      link = page["@odata.nextLink"];
      pages += 1;
      items = await hydrateMissingReplyTo(mailbox, items, generation, "scan", emails);
      matches = countReplyToMatches(items, mailbox, emails);
      if (matches > 0) await onProgress?.(items);
    } catch (err) {
      if (shouldStopGraphWalk(err)) throw err;
      if (items.length) {
        console.warn("Sent Items Reply-To list", "stopped after partial pages", err);
        break;
      }
      throw err;
    }
  }

  if (matches === 0) {
    const found = await searchSentItemsReplyToFallback(mailbox, emails, generation);
    if (found.length) {
      items = dedupeMessages([...found, ...items]);
      matches = countReplyToMatches(items, mailbox, emails);
    }
  }

  console.log(
    `[graph] sent list + client replyTo ${emails.join(", ")} pages=${pages} scanned=${items.length} matches=${matches} ms=${Date.now() - started}`,
  );
  return { items, nextLink: link, pages };
}

async function getSentReplyIndexFirstPaint(
  mailbox: string,
  emails: string[],
  generation?: number,
): Promise<SentReplyIndex> {
  const key = sentIndexKey(mailbox, emails);
  const cached = sentReplyIndexCache.get(key);
  if (cached && Date.now() - cached.at < SENT_INDEX_TTL_MS && cached.complete && !cached.nextLink) {
    console.log("[graph] sent Reply-To index cache hit", key, cached.originals.length);
    return cached;
  }
  if (cached && Date.now() - cached.at < SENT_INDEX_TTL_MS && cached.nextLink && (cached.items?.length || cached.scanned)) {
    const resumed = await listSentItemsByReplyTo(
      mailbox,
      emails,
      generation,
      cached.items || [],
      cached.nextLink,
    );
    const matches = countReplyToMatches(resumed.items, mailbox, emails);
    const index = indexFromScanned(resumed.items, mailbox, emails, {
      complete: !resumed.nextLink,
      nextLink: resumed.nextLink,
    });
    sentReplyIndexCache.set(key, index);
    console.log(
      `[graph] sent Reply-To index resumed scanned=${index.scanned} originals=${index.originals.length} threads=${index.convIds.length} matches=${matches}`,
    );
    return index;
  }
  const started = Date.now();
  const first = await listSentItemsByReplyTo(mailbox, emails, generation);
  const matches = countReplyToMatches(first.items, mailbox, emails);
  const index = indexFromScanned(first.items, mailbox, emails, {
    complete: !first.nextLink,
    nextLink: first.nextLink,
  });
  sentReplyIndexCache.set(key, index);
  console.log(
    `[graph] sent Reply-To index built scanned=${index.scanned} originals=${index.originals.length} threads=${index.convIds.length} ms=${Date.now() - started}`,
  );
  return index;
}

function storeSentReplyIndex(mailbox: string, emails: string[], index: SentReplyIndex) {
  sentReplyIndexCache.set(sentIndexKey(mailbox, emails), index);
}

async function fetchInboxMatchingConversations(
  mailbox: string,
  folder: string,
  convIds: string[],
  pageSize: number,
  unread?: boolean,
  generation?: number,
  options?: { maxBatches?: number; scope?: GraphJobScope; keep?: (message: GraphMessage) => boolean; hydrated?: Set<string> },
): Promise<GraphMessage[]> {
  const ids = convIds.filter((id) => id && id !== "-" && !options?.hydrated?.has(id));
  if (!ids.length) return [];
  const found: GraphMessage[] = [];
  const seen = new Set<string>();
  const path = `/users/${encodeMailbox(mailbox)}${mailFolderPath(folder)}/messages`;
  const requested = options?.maxBatches;
  const allBatches = Math.ceil(ids.length / INBOX_CONV_FILTER_BATCH);
  const maxBatches = requested == null ? allBatches : Math.min(requested, allBatches);
  const scope = options?.scope;
  const keep = options?.keep;
  const batches = Math.max(0, maxBatches);
  const started = Date.now();
  const inboundCount = () => (keep ? found.filter(keep).length : found.length);

  for (let batchIndex = 0; batchIndex < batches && inboundCount() < pageSize; batchIndex += 1) {
    assertListCurrent(generation);
    const batch = ids.slice(batchIndex * INBOX_CONV_FILTER_BATCH, (batchIndex + 1) * INBOX_CONV_FILTER_BATCH);
    const filter = batch.map((id) => `conversationId eq '${id.replace(/'/g, "''")}'`).join(" or ");
    const top = String(Math.min(50, Math.max(pageSize, batch.length)));
    const filterWithUnread = unread ? `(${filter}) and isRead eq false` : filter;
    let page: MessagePage | null = null;
    const attempts: Record<string, string>[] = [
      { $top: top, $select: INBOX_MATCH_SELECT, $filter: filterWithUnread },
    ];
    if (unread) attempts.push({ $top: top, $select: INBOX_MATCH_SELECT, $filter: filter });
    for (const parameters of attempts) {
      try {
        page = await fetchGraphPage(path, parameters, generation, scope);
        console.log("[graph] inbox conversation filter without $orderby (InefficientFilter fallback)");
        break;
      } catch (err) {
        if (shouldStopGraphWalk(err)) throw err;
        page = null;
      }
    }
    if (!page) {
      try {
        page = await fetchGraphPage(path, {
          $top: top,
          $select: INBOX_MATCH_SELECT,
          $search: `"${batch.map((id) => id.replace(/"/g, "")).join(" OR ")}"`,
        }, generation, scope);
      } catch (searchErr) {
        if (shouldStopGraphWalk(searchErr)) throw searchErr;
      }
    }
    for (const message of page?.value || []) {
      if (!message?.id || seen.has(message.id)) continue;
      seen.add(message.id);
      found.push(message);
    }
    if (options?.hydrated) {
      for (const id of batch) options.hydrated.add(id);
    }
  }

  console.log(
    `[graph] inbox conversation match batches=${batches} found=${found.length} ms=${Date.now() - started}`,
  );
  return found;
}

export function isCarrierEmailResults(message: GraphMessage | null | undefined): boolean {
  return /^\s*carrier email results\b/i.test(String(message?.subject || ""));
}

function otherClaimMentions(hay: string, claim: string): string[] {
  const found = new Set<string>();
  for (const match of String(hay || "").matchAll(/\b10\d{5,6}\b/g)) {
    if (match[0] !== claim) found.add(match[0]);
  }
  for (const match of String(hay || "").matchAll(/\bclaims?(?:\(s\))?(?:\s*(?:numbers?|no\.?|#|:))?\s*(\d{5,8})\b/gi)) {
    if (match[1] && match[1] !== claim) found.add(match[1]);
  }
  return [...found];
}

export function messageMatchesClaim(message: GraphMessage | null | undefined, claimNumber: string, threadIds: string[] = []): boolean {
  if (!message?.id || isCarrierEmailResults(message)) return false;
  const claim = String(claimNumber || "").trim();
  const hay = `${message.subject || ""} ${message.bodyPreview || ""}`;
  if (claim && new RegExp(`\\b${claim}\\b`).test(hay)) return true;
  if (claim && otherClaimMentions(hay, claim).length) return false;
  const wanted = new Set(threadIds.map((id) => String(id || "").trim()).filter(Boolean));
  const crmThread = String(message.conversationId || "").match(/^crm-thread:(.+)$/);
  const ids = [...extractThreadIds(message.subject, message.bodyPreview), ...(crmThread ? [crmThread[1]] : [])];
  return ids.some((id) => wanted.has(id));
}

function listThreadGroupKey(message: GraphMessage, wanted: Set<string>): string {
  const extracted = extractThreadId(message.subject, message.bodyPreview);
  if (extracted) return `t:${extracted}`;
  const subject = String(message.subject || "");
  for (const id of wanted) {
    if (id && new RegExp(`\\b${id}\\b`).test(subject)) return `t:${id}`;
  }
  const conversationId = String(message.conversationId || "").trim();
  const crmThread = conversationId.match(/^crm-thread:(.+)$/);
  if (crmThread) return `t:${crmThread[1]}`;
  if (conversationId && conversationId !== "-") return `c:${conversationId}`;
  return `m:${message.id}`;
}

export async function listMessagesForThreadIds(
  mailbox: string,
  threadIds: string[],
  options: {
    folder?: string;
    unread?: boolean;
    top?: number;
    leftover?: GraphMessage[];
    generation?: number;
    claimNumber?: string;
  } = {},
): Promise<MessagePage> {
  const ids = [...new Set(threadIds.map((id) => String(id || "").trim()).filter(Boolean))];
  const pageSize = pageTop(options.top);
  const claimNumber = String(options.claimNumber || "").trim();
  if (!ids.length && !claimNumber) return { value: [], leftover: [], hasMore: false, searchedEmails: [] };
  if (options.leftover?.length) {
    return pageFromMatches(options.leftover, pageSize, []);
  }

  const folders =
    options.folder === "archive"
      ? ["archive"]
      : options.folder === "inbox"
        ? ["inbox", "sentitems"]
        : ["inbox", "archive", "sentitems"];
  const found: GraphMessage[] = [];
  const seen = new Set<string>();
  const add = (messages: GraphMessage[]) => {
    for (const message of messages) {
      if (!message?.id || seen.has(message.id) || isDeliveryStatus(message)) continue;
      seen.add(message.id);
      found.push(message);
    }
  };
  if (ids.length) {
    for (const folder of folders) {
      add(await fetchFolderMatchingThreadIds(mailbox, folder, ids, pageSize, undefined, options.generation));
      const foundIds = new Set(found.flatMap((message) => extractThreadIds(message.subject)));
      const missing = ids.filter((id) => !foundIds.has(id));
      if (missing.length) add(await fetchThreadIdsBySubject(mailbox, folder, missing, options.generation));
    }
    for (const id of ids) {
      const extras = await searchAllMessagesMatching(
        mailbox,
        [`"Thread ID: ${id}"`, `"Thread ID:${id}"`, id],
        (subject) => extractThreadIds(subject).includes(id),
        false,
        options.generation,
      );
      add(extras.value || []);
    }
  }
  if (claimNumber) {
    const sentForClaim = await searchMessagesMatching(
      mailbox,
      [`"Claim # ${claimNumber}"`, `"Claim #${claimNumber}"`, `"Claim ${claimNumber}"`],
      (subject) => new RegExp(`\\b${claimNumber}\\b`).test(subject),
      true,
      options.generation,
    );
    add(sentForClaim.value || []);
  }

  const rows = relatedListRows(
    found.filter((message) => messageMatchesClaim(message, claimNumber, ids)),
    ids,
    options.unread,
  );
  console.log(
    `[graph] claim Thread ID list all threads outbound without responses wanted=${ids.length} rows=${rows.length} found=${found.length}`,
  );
  return pageFromMatches(rows, pageSize, []);
}

export function relatedListRows(messages: GraphMessage[], threadIds: string[] = [], unread?: boolean): GraphMessage[] {
  const wanted = new Set(threadIds.map((id) => String(id || "").trim()).filter(Boolean));
  const groups = new Map<string, GraphMessage[]>();
  for (const message of messages || []) {
    if (!message?.id || isDeliveryStatus(message)) continue;
    const key = listThreadGroupKey(message, wanted);
    const bucket = groups.get(key) || [];
    bucket.push(message);
    groups.set(key, bucket);
  }
  const rows: GraphMessage[] = [];
  const used = new Set<string>();
  const take = (key: string) => {
    const bucket = groups.get(key);
    if (!bucket?.length || used.has(key)) return;
    const pool = unread ? bucket.filter((message) => message.isRead === false) : bucket;
    if (!pool.length) return;
    rows.push(sortNewestReceived(pool)[0]);
    used.add(key);
  };
  for (const id of wanted) take(`t:${id}`);
  for (const key of groups.keys()) take(key);
  return sortNewestReceived(rows);
}

export async function searchClaimFolder(mailbox: string, folder: string, claimNumber: string, generation?: number): Promise<GraphMessage[]> {
  const claim = String(claimNumber || "").trim();
  if (!claim) return [];
  try {
    const page = await searchFolderMessages(mailbox, folder, claim, generation, 50);
    return (page.value || []).filter(
      (message) =>
        message?.id &&
        !isDeliveryStatus(message) &&
        !isCarrierEmailResults(message) &&
        messageMatchesClaim(message, claim),
    );
  } catch (err) {
    if (isListFetchSuperseded(err)) throw err;
    console.warn(`[graph] claim folder search failed folder=${folder}`, err);
    return [];
  }
}

async function fetchThreadIdsBySubject(
  mailbox: string,
  folder: string,
  threadIds: string[],
  generation?: number,
): Promise<GraphMessage[]> {
  const found: GraphMessage[] = [];
  const seen = new Set<string>();
  for (const id of threadIds) {
    const page = await filterMessagesBySubjectContains(mailbox, folder, `Thread ID: ${id}`, generation);
    for (const message of page.value || []) {
      if (!message?.id || seen.has(message.id)) continue;
      if (!extractThreadIds(message.subject).includes(id)) continue;
      seen.add(message.id);
      found.push(message);
    }
  }
  return found;
}

async function fetchFolderMatchingThreadIds(
  mailbox: string,
  folder: string,
  threadIds: string[],
  pageSize: number,
  unread?: boolean,
  generation?: number,
  scope?: GraphJobScope,
): Promise<GraphMessage[]> {
  const ids = [...new Set(threadIds.filter(Boolean))];
  const found: GraphMessage[] = [];
  const seen = new Set<string>();
  for (let index = 0; index < ids.length; index += 8) {
    const batch = ids.slice(index, index + 8);
    const page = await fetchInboxMatchingThreadIds(mailbox, folder, batch, Math.max(pageSize, batch.length), unread, generation, scope);
    for (const message of page) {
      if (!message?.id || seen.has(message.id)) continue;
      seen.add(message.id);
      found.push(message);
    }
  }
  return found;
}

async function fetchInboxMatchingThreadIds(
  mailbox: string,
  folder: string,
  threadIds: string[],
  pageSize: number,
  unread?: boolean,
  generation?: number,
  scope?: GraphJobScope,
): Promise<GraphMessage[]> {
  const ids = [...new Set(threadIds.filter(Boolean))].slice(0, 8);
  if (!ids.length) return [];
  const path = `/users/${encodeMailbox(mailbox)}${mailFolderPath(folder)}/messages`;
  const kql = ids.map((id) => `Thread ID: ${id}`).join(" OR ");
  const started = Date.now();
  try {
    const page = await fetchGraphPage(
      path,
      {
        $top: String(Math.min(50, Math.max(pageSize, ids.length))),
        $select: INBOX_MATCH_SELECT,
        $search: `"${kql.replace(/"/g, "")}"`,
      },
      generation,
      scope,
    );
    let found = page.value || [];
    if (unread) found = found.filter((message) => message.isRead === false);
    console.log(
      `[graph] inbox Thread ID $search ids=${ids.length} found=${found.length} ms=${Date.now() - started}`,
    );
    return found;
  } catch (err) {
    if (shouldStopGraphWalk(err)) throw err;
    console.warn("[graph] inbox Thread ID $search failed", err);
    return [];
  }
}

function listKeepPredicate(
  mailbox: string,
  {
    unread,
    searchTerm,
    matchingConvIds,
    matchingThreadIds,
  }: {
    unread?: boolean;
    searchTerm?: string;
    matchingConvIds?: Set<string>;
    matchingThreadIds?: Set<string>;
  },
): (message: GraphMessage) => boolean {
  const needle = String(searchTerm || "").toLowerCase();
  const matchThreads = Boolean(matchingConvIds || matchingThreadIds);
  return (message: GraphMessage) => {
    if (!message?.id) return false;
    if (isDeliveryStatus(message)) return false;
    if (!isInbound(message, mailbox)) return false;
    if (unread && message.isRead !== false) return false;
    if (matchThreads) {
      const conversationId = String(message.conversationId || "").trim();
      const threadId = extractThreadId(message.subject);
      const hit =
        Boolean(conversationId && matchingConvIds?.has(conversationId)) ||
        Boolean(threadId && matchingThreadIds?.has(threadId));
      if (!hit) return false;
    }
    if (needle) {
      const hay = `${message.subject || ""} ${message.bodyPreview || ""} ${fromAddress(message)}`.toLowerCase();
      if (!hay.includes(needle)) return false;
    }
    return true;
  };
}

function rememberOriginal(
  outbound: GraphMessage,
  matchingConvIds: Set<string>,
  matchingThreadIds: Set<string>,
): void {
  const conversationId = String(outbound.conversationId || "").trim();
  if (conversationId && conversationId !== "-") matchingConvIds.add(conversationId);
  const threadId = extractThreadId(outbound.subject);
  if (threadId) matchingThreadIds.add(threadId);
}

function pageFromMatches(
  matches: GraphMessage[],
  pageSize: number,
  searchedEmails: string[],
  extras?: { searching?: boolean; hasMore?: boolean },
): MessagePage {
  const sorted = sortNewestReceived(matches);
  const value = sorted.slice(0, pageSize);
  const rest = sorted.slice(pageSize);
  return {
    value,
    leftover: rest,
    hasMore: extras?.hasMore ?? rest.length > 0,
    searchedEmails,
    searching: extras?.searching,
  };
}

async function inboxMatchesForIndex(
  mailbox: string,
  folder: string,
  index: SentReplyIndex,
  pageSize: number,
  unread: boolean,
  keep: (message: GraphMessage) => boolean,
  generation?: number,
  options?: { maxBatches?: number; scope?: GraphJobScope; includeThreadSearch?: boolean; hydrated?: Set<string> },
): Promise<GraphMessage[]> {
  let seed: GraphMessage[] = [];
  if (index.convIds.length) {
    const targeted = await fetchInboxMatchingConversations(
      mailbox,
      folder,
      index.convIds,
      pageSize,
      unread,
      generation,
      { maxBatches: options?.maxBatches, scope: options?.scope, keep, hydrated: options?.hydrated },
    );
    seed = targeted.filter(keep);
  }
  if ((options?.includeThreadSearch ?? true) && seed.length < pageSize && index.threadIds.length) {
    const byThread = await fetchInboxMatchingThreadIds(
      mailbox,
      folder,
      index.threadIds,
      pageSize,
      unread,
      generation,
      options?.scope,
    );
    seed = dedupeMessages([...seed, ...byThread.filter(keep)]);
  }
  return seed;
}

function rememberServedInbound(mailbox: string, emails: string[], ids: string[]) {
  const key = sentIndexKey(mailbox, emails);
  const index = sentReplyIndexCache.get(key);
  if (!index) return;
  const served = new Set([...(index.servedInboundIds || []), ...ids.filter(Boolean)]);
  sentReplyIndexCache.set(key, { ...index, servedInboundIds: [...served] });
}

function continueRecipientScan(
  mailbox: string,
  {
    inboxFolder,
    wanted,
    pageSize,
    unread,
    searchTerm,
    seedItems,
    nextLink,
    generation,
    onListUpdate,
    baseInbound = [],
  }: {
    inboxFolder: string;
    wanted: string[];
    pageSize: number;
    unread: boolean;
    searchTerm: string;
    seedItems: GraphMessage[];
    nextLink?: string;
    generation?: number;
    onListUpdate?: (page: MessagePage) => void;
    baseInbound?: GraphMessage[];
  },
) {
  const key = sentIndexKey(mailbox, wanted);
  if (generation != null && activeSentScans.get(key) === generation) return;
  if (generation != null) activeSentScans.set(key, generation);

  const publish = async (scanned: GraphMessage[], done: boolean, scanNextLink?: string) => {
    assertListCurrent(generation);
    const index = indexFromScanned(scanned, mailbox, wanted, {
      complete: done && !scanNextLink,
      nextLink: done && !scanNextLink ? undefined : scanNextLink,
    });
    storeSentReplyIndex(mailbox, wanted, index);
    if (!index.originals.length && !done) return;
    const keep = listKeepPredicate(mailbox, {
      unread,
      searchTerm,
      matchingConvIds: new Set(index.convIds),
      matchingThreadIds: new Set(index.threadIds),
    });
    const matches = await inboxMatchesForIndex(mailbox, inboxFolder, index, pageSize, unread, keep, generation, {
      scope: "scan",
      includeThreadSearch: true,
    });
    assertListCurrent(generation);
    const merged = dedupeMessages([...baseInbound, ...matches]);
    if (!merged.length) {
      if (done) {
        onListUpdate?.({
          value: [],
          leftover: [],
          hasMore: false,
          searchedEmails: wanted,
          searching: false,
        });
      }
      return;
    }
    const page = pageFromMatches(merged, pageSize, wanted, { searching: false });
    console.log(
      `[graph] original outbound Reply-To ${wanted.join(", ")} sent=${index.scanned} inbox=${matches.length} threads=${index.convIds.length} kept=${page.value?.length || 0} list $top=${pageSize} $select=${INBOX_MATCH_SELECT} (no body/uniqueBody) hops=background ms=0 (do not open every inbox thread)`,
    );
    onListUpdate?.(page);
  };

  void (async () => {
    assertListCurrent(generation);
    const listed = await listSentItemsByReplyTo(
      mailbox,
      wanted,
      generation,
      seedItems,
      nextLink,
      SENT_LIST_FILL_MAX_PAGES,
      500,
      async (partial) => {
        await publish(partial, false, nextLink);
      },
    );
    await publish(listed.items, !listed.nextLink, listed.nextLink);
  })()
    .catch((err) => {
      if (isListFetchSuperseded(err)) return;
      console.warn("[graph] background Sent Items Reply-To scan failed", err);
    })
    .finally(() => {
      if (generation != null && activeSentScans.get(key) === generation) activeSentScans.delete(key);
    });
}

async function listMessagesMatchingRecipients(
  mailbox: string,
  {
    folder = "inbox",
    searchTerm = "",
    top = DEFAULT_PAGE_TOP,
    emails,
    unread = false,
    nextLink,
    leftover,
    generation,
    onListUpdate,
  }: {
    folder?: string;
    searchTerm?: string;
    top?: number;
    emails: string[];
    unread?: boolean;
    nextLink?: string;
    leftover?: GraphMessage[];
    generation?: number;
    maxFillHops?: number;
    onListUpdate?: (page: MessagePage) => void;
  },
): Promise<MessagePage> {
  assertListCurrent(generation);
  const inboxFolder = folder && folder !== "all" ? folder : "inbox";
  const box = mailboxAddress(mailbox);
  const wanted = parseRecipientEmails(emails).filter((email) => email !== box);
  const pageSize = pageTop(top);
  if (!wanted.length) return { value: [], searchedEmails: [], leftover: [], hasMore: false, searching: false };

  /* Never start from an All Users inbox|archive page of 20 and client-filter it. */
  if (isAllUsersFolderLink(nextLink)) {
    nextLink = undefined;
    leftover = undefined;
  }

  const key = sentIndexKey(mailbox, wanted);
  const paging = leftover != null || Boolean(nextLink);
  if (!paging) {
    const cached = sentReplyIndexCache.get(key);
    if (cached) storeSentReplyIndex(mailbox, wanted, { ...cached, servedInboundIds: [] });
  }

  const started = Date.now();
  const logUserPage = (index: SentReplyIndex, inboxCount: number, kept: number, extra = "") => {
    console.log(
      `[graph] original outbound Reply-To ${wanted.join(", ")} sent=${index.scanned} inbox=${inboxCount} threads=${index.convIds.length} kept=${kept} list $top=${pageSize} $select=${INBOX_MATCH_SELECT} (no body/uniqueBody) hops=targeted ms=${Date.now() - started} (not All Users page) (list + client replyTo) (do not open every inbox thread)${extra}`,
    );
  };

  if (inboxFolder === "sentitems") {
    const index = await getSentReplyIndexFirstPaint(mailbox, wanted, generation);
    const pending = (leftover?.length ? leftover : index.originals).filter((message) =>
      isCandidateOriginalForUser(message, wanted, mailbox),
    );
    const filtered = searchTerm
      ? pending.filter((message) => {
          const hay = `${message.subject || ""} ${message.bodyPreview || ""} ${fromAddress(message)}`.toLowerCase();
          return hay.includes(searchTerm.toLowerCase()) && (!unread || message.isRead === false);
        })
      : pending.filter((message) => !unread || message.isRead === false);
    const sorted = leftover?.length ? filtered : sortNewestReceived(filtered);
    const value = sorted.slice(0, pageSize);
    const rest = sorted.slice(pageSize);
    const scanIncomplete = !index.complete && !leftover?.length;
    const needSentSearch = scanIncomplete && !value.length;
    if (needSentSearch) {
      continueRecipientScan(mailbox, {
        inboxFolder,
        wanted,
        pageSize,
        unread,
        searchTerm,
        seedItems: index.items,
        nextLink: index.nextLink,
        generation,
        onListUpdate,
      });
    }
    logUserPage(index, 0, value.length);
    return {
      value,
      leftover: rest,
      hasMore: rest.length > 0 || scanIncomplete,
      searchedEmails: wanted,
      searching: needSentSearch,
    };
  }

  const cachedStart = sentReplyIndexCache.get(key);
  const served = new Set<string>(paging ? cachedStart?.servedInboundIds || [] : []);
  let inbound = dedupeMessages((leftover || []).filter((message) => message?.id && !served.has(message.id)));
  const scanHasMore = (item?: SentReplyIndex, extraInbound = inbound) =>
    extraInbound.length > pageSize || Boolean(item?.nextLink) || Boolean(item?.pendingConvIds?.length);

  if (inbound.length >= pageSize) {
    const cached = cachedStart || indexFromScanned([], mailbox, wanted, { complete: !nextLink, nextLink });
    const page = pageFromMatches(inbound, pageSize, wanted, { searching: false, hasMore: scanHasMore(cached) });
    rememberServedInbound(mailbox, wanted, (page.value || []).map((message) => message.id));
    logUserPage(cached, inbound.length, page.value?.length || 0);
    return page;
  }

  const keepFor = (index: SentReplyIndex) => {
    const matchingConvIds = new Set(index.convIds);
    const matchingThreadIds = new Set(index.threadIds);
    const base = listKeepPredicate(mailbox, {
      unread,
      searchTerm,
      matchingConvIds: matchingConvIds.size || matchingThreadIds.size ? matchingConvIds : undefined,
      matchingThreadIds: matchingConvIds.size || matchingThreadIds.size ? matchingThreadIds : undefined,
    });
    return (message: GraphMessage) => base(message) && !served.has(message.id);
  };

  const fetchedConvIds = new Set<string>(cachedStart?.hydratedConvIds || []);
  const pullInbox = async (index: SentReplyIndex, includeThreadSearch = false): Promise<void> => {
    const pending = [...(index.pendingConvIds || []), ...index.convIds.filter((id) => !fetchedConvIds.has(id))];
    const fresh = {
      ...index,
      convIds: [...new Set(pending)],
    };
    if (!fresh.convIds.length && !includeThreadSearch) return;
    const keep = keepFor(index);
    const matches = await inboxMatchesForIndex(
      mailbox,
      inboxFolder,
      includeThreadSearch ? index : fresh,
      pageSize + 1,
      unread,
      keep,
      generation,
      { includeThreadSearch, hydrated: fetchedConvIds },
    );
    inbound = dedupeMessages([...inbound, ...matches.filter((message) => message?.id && !served.has(message.id))]);
  };

  const publishPartial = (index: SentReplyIndex, searching: boolean) => {
    if (!inbound.length) return;
    const page = pageFromMatches(inbound, pageSize, wanted, { searching, hasMore: inbound.length > pageSize || searching || scanHasMore(index) });
    onListUpdate?.(page);
  };

  let index = sentReplyIndexCache.get(key);
  const cacheFresh = Boolean(index && Date.now() - index.at < SENT_INDEX_TTL_MS && (index.complete || index.originals.length || index.nextLink));

  if (!paging) {
    const directPromise = listInboxAddressedToUser(
      mailbox,
      inboxFolder,
      wanted,
      pageSize,
      unread,
      searchTerm,
      generation,
    );
    if (!cacheFresh || !index) {
      index = await getSentReplyIndexFirstPaint(mailbox, wanted, generation);
    } else {
      console.log("[graph] sent Reply-To index cache hit", key, index.originals.length);
    }
    const direct = await directPromise;
    await pullInbox(index, true);
    inbound = dedupeMessages([...direct.value, ...inbound]);
    const pendingConvIds = (index.convIds || []).filter((id) => !fetchedConvIds.has(id));
    const scanIncomplete = !index.complete || Boolean(index.nextLink) || pendingConvIds.length > 0;
    const filled = {
      ...index,
      complete: !scanIncomplete,
      pendingConvIds,
      hydratedConvIds: [...fetchedConvIds],
    };
    storeSentReplyIndex(mailbox, wanted, filled);
    const mergedSorted = sortNewestReceived(inbound);
    const kept = pageFromMatches(mergedSorted, pageSize, wanted, {
      searching: false,
      hasMore: mergedSorted.length > pageSize || direct.hasMore || scanIncomplete,
    });
    const needSentSearch = scanIncomplete && !(kept.value?.length);
    if (needSentSearch) {
      kept.searching = true;
    }
    rememberServedInbound(mailbox, wanted, (kept.value || []).map((message) => message.id));
    logUserPage(
      filled,
      inbound.length,
      kept.value?.length || 0,
      ` direct=${direct.value.length} hops=${direct.hops}${needSentSearch ? " sent-search" : ""}`,
    );
    if (needSentSearch) {
      continueRecipientScan(mailbox, {
        inboxFolder,
        wanted,
        pageSize,
        unread,
        searchTerm,
        seedItems: index.items || [],
        nextLink: index.nextLink,
        generation,
        onListUpdate,
        baseInbound: dedupeMessages([...direct.value, ...direct.leftover, ...inbound]),
      });
    }
    return kept;
  }

  if (cacheFresh && index) {
    console.log("[graph] sent Reply-To index cache hit", key, index.originals.length);
    await pullInbox(index);
    if (inbound.length >= pageSize) {
      const pendingConvIds = index.convIds.filter((id) => !fetchedConvIds.has(id));
      const filled = {
        ...index,
        complete: !index.nextLink && !pendingConvIds.length,
        pendingConvIds,
        hydratedConvIds: [...fetchedConvIds],
      };
      storeSentReplyIndex(mailbox, wanted, filled);
      const page = pageFromMatches(inbound, pageSize, wanted, {
        searching: false,
        hasMore: scanHasMore(filled),
      });
      rememberServedInbound(mailbox, wanted, (page.value || []).map((message) => message.id));
      logUserPage(filled, inbound.length, page.value?.length || 0);
      return page;
    }
  }

  if (!cacheFresh) {
    index = indexFromScanned([], mailbox, wanted, { complete: false });
  }

  index = index || indexFromScanned([], mailbox, wanted, { complete: true });
  let pages = Math.max(0, Math.ceil((index.items?.length || 0) / SENT_LIST_TOP));
  let sentLink = nextLink || (cacheFresh ? index.nextLink : undefined);
  let scanned = index.items || [];

  while (inbound.length < pageSize && pages < SENT_LIST_MAX_PAGES && (pages === 0 || sentLink)) {
    assertListCurrent(generation);
    try {
      const more = await withTimeout(
        fetchSentListPage(mailbox, sentLink, generation, pages === 0 ? "list" : "scan"),
        SENT_INDEX_BLOCKING_TIMEOUT_MS,
        "Sent Items Reply-To list",
      );
      scanned = dedupeMessages([...scanned, ...(more.value || [])]);
      sentLink = more["@odata.nextLink"];
      pages += 1;
      const pendingConvIds = (index.convIds || []).filter((id) => !fetchedConvIds.has(id));
      index = indexFromScanned(scanned, mailbox, wanted, {
        complete: !sentLink,
        nextLink: sentLink,
        hydratedConvIds: [...fetchedConvIds],
        pendingConvIds,
      });
      storeSentReplyIndex(mailbox, wanted, index);
      if (index.originals.length) {
        await pullInbox(index, inbound.length === 0 && pages >= 3);
        publishPartial(index, inbound.length < pageSize && Boolean(sentLink));
      }
    } catch (err) {
      if (shouldStopGraphWalk(err)) throw err;
      console.warn("[graph] selected-user sent list stopped after partial pages", err);
      break;
    }
    if (!sentLink) break;
  }

  if (inbound.length < pageSize && !(index.originals.length)) {
    const found = await searchSentItemsReplyToFallback(mailbox, wanted, generation);
    if (found.length) {
      scanned = dedupeMessages([...found, ...scanned]);
      index = indexFromScanned(scanned, mailbox, wanted, { complete: !sentLink, nextLink: sentLink });
      storeSentReplyIndex(mailbox, wanted, index);
      await pullInbox(index, true);
    }
  } else if (inbound.length < pageSize && index.threadIds.length) {
    await pullInbox(index, true);
  }

  const pendingConvIds = [...new Set([...(index.pendingConvIds || []), ...index.convIds.filter((id) => !fetchedConvIds.has(id))])];
  const scanIncomplete = Boolean(sentLink) || pendingConvIds.length > 0;
  const doneIndex = {
    ...index,
    complete: !scanIncomplete,
    nextLink: sentLink,
    pendingConvIds,
    hydratedConvIds: [...fetchedConvIds],
    at: Date.now(),
  };
  storeSentReplyIndex(mailbox, wanted, doneIndex);

  const page = pageFromMatches(inbound, pageSize, wanted, {
    searching: false,
    hasMore: inbound.length > pageSize || scanIncomplete,
  });
  rememberServedInbound(mailbox, wanted, (page.value || []).map((message) => message.id));
  logUserPage(doneIndex, inbound.length, page.value?.length || 0, ` pages=${pages}`);
  return page;
}

export async function listMessages(
  mailbox: string,
  { folder = "inbox", search = "", top = DEFAULT_PAGE_TOP, recipient = "", unread = false, nextLink, leftover, generation, maxFillHops, onListUpdate }: GraphListOptions = {},
): Promise<MessagePage> {
  assertListCurrent(generation);
  const emails = parseRecipientEmails(recipient);
  const searchTerm = String(search || "").trim().replace(/"/g, "");
  const pageSize = pageTop(top);
  if (!nextLinkBelongsToFolder(nextLink, folder)) {
    nextLink = undefined;
    leftover = undefined;
  }
  if (emails.length) {
    const allUsersLink = isAllUsersFolderLink(nextLink);
    return listMessagesMatchingRecipients(mailbox, {
      folder,
      searchTerm,
      top: pageSize,
      emails,
      unread,
      nextLink: allUsersLink ? undefined : nextLink,
      leftover: allUsersLink ? undefined : leftover,
      generation,
      maxFillHops,
      onListUpdate,
    });
  }

  /* All Users: one lean mailFolders/{inbox|archive}/messages GET. Never Sent Items / replyTo hydrate. */

  const usedSearch = Boolean(searchTerm) && !nextLink;
  const keep = listKeepPredicate(mailbox, {
    unread,
    searchTerm: usedSearch ? "" : searchTerm,
  });

  let first: MessagePage | null = null;
  if ((leftover?.length || 0) < pageSize) {
    first = await requestFolderPage(mailbox, folder, {
      top: pageSize,
      search: usedSearch ? searchTerm : "",
      unread,
      nextLink,
      select: folder === "sentitems" ? SENT_REPLY_SELECT : MESSAGE_LIST_SELECT,
      dateField: folder === "sentitems" ? "sentDateTime" : "receivedDateTime",
      generation,
    });
  }

  const filled = await fillVisiblePage(first, { pageSize, keep, leftover, nextLink, generation, maxFillHops });
  console.log(
    `[graph] list $top=${pageSize} $select=${folder === "sentitems" ? SENT_REPLY_SELECT : MESSAGE_LIST_SELECT} (no body/uniqueBody) kept=${filled.value.length} hops=${filled.hops} hasMore=${filled.hasMore}`,
  );
  return { ...filled, searchedEmails: emails };
}

export function recipientAddresses(message: GraphMessage | null | undefined): string[] {
  const lists = [message?.toRecipients, message?.ccRecipients, message?.bccRecipients];
  const addresses: string[] = [];
  for (const list of lists) {
    for (const recipient of list || []) {
      const address = (recipient.emailAddress?.address || "").trim().toLowerCase();
      if (address) addresses.push(address);
    }
  }
  return addresses;
}

export function involvedAddresses(message: GraphMessage | null | undefined): string[] {
  const addresses: string[] = [];
  const seen = new Set<string>();
  const add = (value: string) => {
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

export function messageInvolvesUser(message: GraphMessage | null | undefined, emails: string | string[]): boolean {
  const wanted = new Set(parseRecipientEmails(emails));
  if (!wanted.size) return false;
  return involvedAddresses(message).some((address) => wanted.has(address));
}

export function isRecipient(message: GraphMessage | null | undefined, email: string): boolean {
  return messageInvolvesUser(message, email);
}

export async function getMessage(mailbox: string, messageId: string, generation?: number): Promise<GraphMessage> {
  const selected = await graphFetch<GraphMessage>(
    `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}`,
    { parameters: { $select: MESSAGE_DETAIL_SELECT }, generation, scope: generation != null ? "detail" : undefined },
  );
  if (hasMeaningfulContent(selected?.body) || hasMeaningfulContent(selected?.uniqueBody) || String(selected?.bodyPreview || "").trim()) {
    return ensureBody(selected) as GraphMessage;
  }
  try {
    const full = await graphFetch<GraphMessage>(
      `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}`,
      { generation, scope: generation != null ? "detail" : undefined },
    );
    return ensureBody({ ...selected, ...full }) as GraphMessage;
  } catch (err) {
    if (isListFetchSuperseded(err)) throw err;
    return ensureBody(selected) as GraphMessage;
  }
}

function conversationQuery(conversationId: string, orderby?: string): Record<string, string> {
  const escaped = conversationId.replace(/'/g, "''");
  const parameters: Record<string, string> = {
    $select: MESSAGE_THREAD_SELECT,
    $filter: `conversationId eq '${escaped}'`,
    $top: "50",
  };
  if (orderby) parameters.$orderby = orderby;
  return parameters;
}

async function fetchConversationMessages(mailbox: string, conversationId: string, folder = "", generation?: number): Promise<MessagePage> {
  if (!conversationId || conversationId === "-") return { value: [] };
  const mailboxPath = `/users/${encodeMailbox(mailbox)}`;
  const folderPath = folder ? `/mailFolders/${folder}` : "";
  const base = `${mailboxPath}${folderPath}/messages`;
  const scope = generation != null ? "detail" as const : undefined;
  try {
    return await graphFetch<MessagePage>(base, {
      parameters: conversationQuery(conversationId, "receivedDateTime asc"),
      generation,
      scope,
    });
  } catch (err) {
    if (isListFetchSuperseded(err)) throw err;
    try {
      return await graphFetch<MessagePage>(base, { parameters: conversationQuery(conversationId), generation, scope });
    } catch (retryErr) {
      if (isListFetchSuperseded(retryErr)) throw retryErr;
      return { value: [] };
    }
  }
}

function sortOldestFirst(messages: GraphMessage[]): GraphMessage[] {
  return [...messages].sort((a, b) => {
    const aTime = Date.parse(a.receivedDateTime || a.sentDateTime || "0") || 0;
    const bTime = Date.parse(b.receivedDateTime || b.sentDateTime || "0") || 0;
    return aTime - bTime;
  });
}

function mergeConversationMessages(...pages: Array<MessagePage | { value?: GraphMessage[] }>): GraphMessage[] {
  const byId = new Map<string, GraphMessage>();
  for (const page of pages) {
    for (const message of page?.value || []) {
      if (!message?.id) continue;
      const existing = byId.get(message.id);
      if (!existing || bodyScore(message) > bodyScore(existing)) byId.set(message.id, message);
    }
  }

  const seenInternet = new Map<string, GraphMessage>();
  const merged: GraphMessage[] = [];
  for (const message of byId.values()) {
    const internetId = String(message.internetMessageId || "")
      .trim()
      .toLowerCase();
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

function isClaimShapedThreadToken(value: string): boolean {
  return /^10\d{5,6}$/.test(String(value || "").trim());
}

function extractThreadIds(...subjects: Array<string | undefined>): string[] {
  const ids: string[] = [];
  const seen = new Set<string>();
  for (const subject of subjects) {
    const text = String(subject || "");
    for (const match of text.matchAll(/Thread\s*ID\s*[:#-]?\s*(\d+(?:\s*,\s*\d+)*)/gi)) {
      for (const part of String(match[1] || "").split(/\s*,\s*/)) {
        const id = part.trim();
        if (!id || seen.has(id) || isClaimShapedThreadToken(id)) continue;
        seen.add(id);
        ids.push(id);
      }
    }
    for (const match of text.matchAll(/delivered-(\d{4,10})-/gi)) {
      const id = String(match[1] || "").trim();
      if (!id || seen.has(id) || isClaimShapedThreadToken(id)) continue;
      seen.add(id);
      ids.push(id);
    }
  }
  return ids;
}

function extractThreadId(...subjects: Array<string | undefined>): string {
  return extractThreadIds(...subjects)[0] || "";
}

function extractReferenceNumbers(...subjects: Array<string | undefined>): string[] {
  const text = subjects.filter(Boolean).join(" ");
  const numbers: string[] = [];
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

function mailboxAddress(mailbox: string): string {
  return String(mailbox || "").trim().toLowerCase();
}

function fromAddress(message: GraphMessage | null | undefined): string {
  return String(message?.from?.emailAddress?.address || message?.sender?.emailAddress?.address || "")
    .trim()
    .toLowerCase();
}

export function hasOutboundFromMailbox(messages: GraphMessage[], mailbox: string): boolean {
  const box = mailboxAddress(mailbox);
  if (!box) return false;
  return (messages || []).some((message) => fromAddress(message) === box);
}

function kqlLiteral(value: string): string {
  return String(value || "").replace(/"/g, "").trim();
}

async function searchFolderMessages(mailbox: string, folder: string, kql: string, generation?: number, top = 25): Promise<MessagePage> {
  const query = kqlLiteral(kql);
  if (!query) return { value: [] };
  const mailboxPath = `/users/${encodeMailbox(mailbox)}`;
  const folderPath = folder ? `/mailFolders/${folder}` : "";
  const data = await graphFetch<MessagePage>(`${mailboxPath}${folderPath}/messages`, {
    parameters: {
      $select: MESSAGE_THREAD_SELECT,
      $search: `"${query}"`,
      $top: String(Math.min(50, Math.max(1, top))),
    },
    generation,
    scope: generation != null ? "detail" : undefined,
  });
  return { value: data?.value || [] };
}

async function filterMessagesBySubjectContains(mailbox: string, folder: string, needle: string, generation?: number): Promise<MessagePage> {
  const escaped = String(needle || "").replace(/'/g, "''").trim();
  if (!escaped) return { value: [] };
  const mailboxPath = `/users/${encodeMailbox(mailbox)}`;
  const folderPath = folder ? `/mailFolders/${folder}` : "";
  try {
    const data = await graphFetch<MessagePage>(`${mailboxPath}${folderPath}/messages`, {
      parameters: {
        $select: MESSAGE_THREAD_SELECT,
        $filter: `contains(subject,'${escaped}')`,
        $top: "25",
      },
      generation,
      scope: generation != null ? "detail" : undefined,
    });
    return { value: data?.value || [] };
  } catch (err) {
    if (isListFetchSuperseded(err)) throw err;
    return { value: [] };
  }
}

async function searchMessagesMatching(
  mailbox: string,
  queries: string[],
  subjectTest: (subject: string) => boolean,
  outboundOnly: boolean,
  generation?: number,
): Promise<MessagePage> {
  const box = mailboxAddress(mailbox);
  const folders = ["sentitems", ""];
  for (const query of queries) {
    for (const folder of folders) {
      try {
        const page = await searchFolderMessages(mailbox, folder, query, generation);
        let matched = (page.value || []).filter((message) => subjectTest(message.subject || ""));
        if (outboundOnly) {
          matched = matched.filter((message) => fromAddress(message) === box);
        }
        if (matched.length) return { value: matched };
      } catch (err) {
        if (isListFetchSuperseded(err)) throw err;
        // Try the next folder or query variant.
      }
    }
  }
  return { value: [] };
}

/** Inbox + Archive + Sent + whole mailbox. Collect every hit so archived replies are not dropped. */
async function searchAllMessagesMatching(
  mailbox: string,
  queries: string[],
  subjectTest: (subject: string) => boolean,
  outboundOnly: boolean,
  generation?: number,
): Promise<MessagePage> {
  const box = mailboxAddress(mailbox);
  const folders = ["", "inbox", "archive", "sentitems"];
  const found: GraphMessage[] = [];
  const seen = new Set<string>();
  for (const query of queries) {
    for (const folder of folders) {
      try {
        const page = await searchFolderMessages(mailbox, folder, query, generation);
        for (const message of page.value || []) {
          if (!message?.id || seen.has(message.id) || isDeliveryStatus(message)) continue;
          if (!subjectTest(message.subject || "")) continue;
          if (outboundOnly && fromAddress(message) !== box) continue;
          seen.add(message.id);
          found.push(message);
        }
      } catch (err) {
        if (isListFetchSuperseded(err)) throw err;
      }
    }
    if (found.length) break;
  }
  return { value: found };
}

async function findOriginalOutbound(mailbox: string, subjects: Array<string | undefined>, generation?: number): Promise<MessagePage> {
  const threadId = extractThreadId(...subjects);
  const box = mailboxAddress(mailbox);
  if (threadId) {
    const threadRe = new RegExp(`Thread ID:\\s*${threadId}\\b`, "i");
    const extras = await searchMessagesMatching(
      mailbox,
      [`subject:${threadId}`, threadId, `Thread ID ${threadId}`],
      (subject) => threadRe.test(subject),
      true,
      generation,
    );
    if (extras.value?.length) return extras;
    for (const folder of ["sentitems", ""]) {
      const page = await filterMessagesBySubjectContains(mailbox, folder, `Thread ID: ${threadId}`, generation);
      const matched = (page.value || []).filter(
        (message) => threadRe.test(message.subject || "") && fromAddress(message) === box,
      );
      if (matched.length) return { value: matched };
    }
  }

  for (const number of extractReferenceNumbers(...subjects)) {
    const extras = await searchMessagesMatching(
      mailbox,
      [`subject:${number}`, number],
      (subject) => subject.includes(number),
      true,
      generation,
    );
    if (extras.value?.length) return extras;
  }

  return { value: [] };
}

async function hydrateConversationBodies(mailbox: string, messages: GraphMessage[], generation?: number): Promise<GraphMessage[]> {
  const box = mailboxAddress(mailbox);
  return Promise.all(
    messages.map(async (message) => {
      const outbound = fromAddress(message) === box;
      const hasBody = hasMeaningfulContent(message.body) || hasMeaningfulContent(message.uniqueBody);
      if (hasBody && !outbound) return ensureBody(message) as GraphMessage;
      try {
        return await getMessage(mailbox, message.id, generation);
      } catch (err) {
        if (isListFetchSuperseded(err)) throw err;
        return ensureBody(message) as GraphMessage;
      }
    }),
  );
}

export async function getConversation(mailbox: string, conversationId: string, hintSubject = "", generation?: number): Promise<MessagePage> {
  const conversationKey = conversationId && conversationId !== "-" ? conversationId : "";
  const empty = { value: [] as GraphMessage[] };
  const [allFolders, sentItems, archiveItems] = await Promise.all([
    conversationKey ? fetchConversationMessages(mailbox, conversationKey, "", generation).catch((err) => {
      if (isListFetchSuperseded(err)) throw err;
      return empty;
    }) : Promise.resolve(empty),
    conversationKey
      ? fetchConversationMessages(mailbox, conversationKey, "sentitems", generation).catch((err) => {
        if (isListFetchSuperseded(err)) throw err;
        return empty;
      })
      : Promise.resolve(empty),
    conversationKey
      ? fetchConversationMessages(mailbox, conversationKey, "archive", generation).catch((err) => {
        if (isListFetchSuperseded(err)) throw err;
        return empty;
      })
      : Promise.resolve(empty),
  ]);
  let value = mergeConversationMessages(allFolders, sentItems, archiveItems);

  const threadId = extractThreadId(hintSubject, ...value.map((message) => message.subject));
  if (threadId) {
    const byThread = await searchAllMessagesMatching(
      mailbox,
      [`"Thread ID: ${threadId}"`, `"Thread ID:${threadId}"`, threadId],
      (subject) => extractThreadIds(subject).includes(threadId),
      false,
      generation,
    );
    value = mergeConversationMessages({ value }, byThread);
  }

  if (!hasOutboundFromMailbox(value, mailbox)) {
    const extras = await findOriginalOutbound(mailbox, [hintSubject, ...value.map((message) => message.subject)], generation);
    value = mergeConversationMessages({ value }, extras);
  }

  const outboundRelatedIds = new Set(
    value
      .filter((message) => fromAddress(message) === mailboxAddress(mailbox))
      .map((message) => message.conversationId)
      .filter((id): id is string => Boolean(id && id !== conversationKey)),
  );
  const relatedPages = await Promise.all(
    [...outboundRelatedIds].flatMap((relatedId) =>
      ["", "archive", "sentitems"].map((folder) =>
        fetchConversationMessages(mailbox, relatedId, folder, generation).catch((err) => {
          if (isListFetchSuperseded(err)) throw err;
          return empty;
        }),
      ),
    ),
  );
  value = mergeConversationMessages({ value }, ...relatedPages);

  value = await hydrateConversationBodies(mailbox, value, generation);
  console.log(
    "[graph] conversation",
    `messages=${value.length}`,
    `outbound=${value.filter((message) => fromAddress(message) === mailboxAddress(mailbox)).length}`,
    `threadId=${extractThreadId(hintSubject, ...value.map((message) => message.subject)) || "-"}`,
    "include archived conversation",
  );
  return { value };
}

export async function markRead(mailbox: string, messageId: string, isRead = true): Promise<unknown> {
  return graphFetch(`/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}`, {
    method: "PATCH",
    body: { isRead },
  });
}

export type ReplyAttachment = {
  name: string;
  contentType?: string;
  size: number;
  contentBytes: string;
};

export type ReplyAllOptions = {
  toRecipients?: Recipient[];
  ccRecipients?: Recipient[];
  replyTo?: Recipient[];
  signatureHtml?: string;
  signatureText?: string;
  originalMessageId?: string;
  conversationId?: string;
  attachments?: ReplyAttachment[];
};

const SIMPLE_ATTACHMENT_MAX = 3 * 1024 * 1024;
const UPLOAD_CHUNK = 327680;

function escapeReplyHtml(value: string): string {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function buildReplyBodyHtml(comment: string, signatureHtml: string): string {
  const textHtml = `<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt">${escapeReplyHtml(comment).replace(/\n/g, "<br>")}</div>`;
  const signature = String(signatureHtml || "").trim();
  const sigHtml = signature
    ? `<div class="cr-reply-signature" style="margin-top:18px">${signature}</div>`
    : "";
  return `<html><body>${textHtml}${sigHtml}</body></html>`;
}

async function replyToFromOriginal(mailbox: string, originalId: string): Promise<Recipient[]> {
  const original = await getMessage(mailbox, originalId);
  return replyToPayload(original.replyTo);
}

function replyToPayload(recipients?: Recipient[]): Recipient[] {
  return (recipients || [])
    .map((recipient) => ({
      emailAddress: {
        name: recipient?.emailAddress?.name || "",
        address: String(recipient?.emailAddress?.address || "").trim(),
      },
    }))
    .filter((recipient) => recipient.emailAddress.address);
}

function base64ToBytes(value: string): Uint8Array {
  const binary = atob(String(value || "").replace(/\s+/g, ""));
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

async function putAttachmentChunk(uploadUrl: string, bytes: Uint8Array, start: number, end: number, total: number) {
  const res = await fetch(uploadUrl, {
    method: "PUT",
    headers: {
      "Content-Type": "application/octet-stream",
      "Content-Range": `bytes ${start}-${end - 1}/${total}`,
    },
    body: bytes.subarray(start, end),
  });
  if (!res.ok && res.status !== 200 && res.status !== 201 && res.status !== 202) {
    throw new Error(`Attachment upload failed (${res.status}).`);
  }
}

function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

export function emlFileName(subject: string | undefined, index: number, used: Set<string>): string {
  const base =
    String(subject || "email")
      .replace(/[\\/:*?"<>|]+/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 80) || "email";
  let name = index === 0 ? `${base}.eml` : `${base} (${index + 1}).eml`;
  let extra = 2;
  while (used.has(name.toLowerCase())) {
    name = `${base} (${extra}).eml`;
    extra += 1;
  }
  used.add(name.toLowerCase());
  return name;
}

export async function getMessageMime(
  mailbox: string,
  messageId: string,
  name = "email.eml",
): Promise<ReplyAttachment> {
  return enqueueGraph(async () => {
    const url = `${GRAPH}/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}/$value`;
    const bytes = await invokeGraphRaw(url);
    if (!bytes.length) throw new Error(`Empty .eml for ${name}.`);
    return {
      name,
      contentType: "message/rfc822",
      size: bytes.length,
      contentBytes: bytesToBase64(bytes),
    };
  }, { scope: "detail" });
}

function utf8Bytes(text: string): Uint8Array {
  return new TextEncoder().encode(text);
}

function mimeHeader(name: string, value: string): string {
  return `${name}: ${String(value || "").replace(/[\r\n]+/g, " ").trim()}\r\n`;
}

function threadMessageHtml(message: GraphMessage, index: number): string {
  const raw = message.body?.content || message.uniqueBody?.content || message.bodyPreview || "";
  const html = /html/i.test(String(message.body?.contentType || message.uniqueBody?.contentType || ""))
    ? raw
    : escapeReplyHtml(raw).replace(/\n/g, "<br>");
  const from = message.from?.emailAddress || message.sender?.emailAddress;
  const fromText = [from?.name, from?.address].filter(Boolean).join(" ");
  const to = (message.toRecipients || [])
    .map((recipient) => [recipient.emailAddress?.name, recipient.emailAddress?.address].filter(Boolean).join(" "))
    .filter(Boolean)
    .join("; ");
  const rule = index === 0 ? "margin:0;padding:0;" : "border-top:1px solid #ccc;margin:18px 0 0;padding-top:12px;";
  return (
    `<div style="${rule}font-family:Calibri,Arial,sans-serif;font-size:11pt">` +
    `<p style="margin:0 0 10px;color:#555"><b>From:</b> ${escapeReplyHtml(fromText)}<br>` +
    `<b>Sent:</b> ${escapeReplyHtml(message.sentDateTime || message.receivedDateTime || "")}<br>` +
    `<b>To:</b> ${escapeReplyHtml(to)}<br>` +
    `<b>Subject:</b> ${escapeReplyHtml(message.subject || "")}</p>` +
    `<div>${html}</div></div>`
  );
}

/** One .eml per thread. Single HTML body so Gmail does not explode nested message/rfc822 parts. */
function buildThreadEml(messages: GraphMessage[]): Uint8Array {
  const newestFirst = [...messages].reverse();
  const latest = newestFirst[0] || {};
  const fromAddr = latest.from?.emailAddress?.address || latest.sender?.emailAddress?.address || "";
  const fromName = latest.from?.emailAddress?.name || latest.sender?.emailAddress?.name || "";
  const to = (latest.toRecipients || [])
    .map((recipient) => recipient.emailAddress?.address)
    .filter(Boolean)
    .join(", ") || fromAddr;
  const transcript =
    `<html><body>${newestFirst.map((message, index) => threadMessageHtml(message, index)).join("")}</body></html>`;
  const rfc822 =
    mimeHeader("From", fromName && fromAddr ? `"${fromName.replace(/"/g, "")}" <${fromAddr}>` : fromAddr) +
    mimeHeader("To", to) +
    mimeHeader("Subject", latest.subject || "Email thread") +
    mimeHeader("Date", latest.sentDateTime || latest.receivedDateTime || new Date().toUTCString()) +
    mimeHeader("MIME-Version", "1.0") +
    mimeHeader("Content-Type", `text/html; charset="utf-8"`) +
    mimeHeader("Content-Transfer-Encoding", "8bit") +
    "\r\n" +
    transcript.replace(/\r?\n/g, "\r\n");
  return utf8Bytes(rfc822);
}

export async function getThreadAttachment(
  mailbox: string,
  message: GraphMessage,
  name = "email-thread.eml",
): Promise<{ messages: GraphMessage[]; file: ReplyAttachment }> {
  const conversation = await getConversation(mailbox, message.conversationId || "-", message.subject || "");
  const byId = new Map<string, GraphMessage>();
  for (const row of conversation.value || []) {
    if (row?.id) byId.set(row.id, row);
  }
  if (message.id && !byId.has(message.id)) byId.set(message.id, message);
  const rows = sortOldestFirst([...byId.values()]);
  const thread = rows.length ? rows : [message];
  const bytes = buildThreadEml(thread);
  return {
    messages: thread,
    file: {
      name,
      contentType: "message/rfc822",
      size: bytes.length,
      contentBytes: bytesToBase64(bytes),
    },
  };
}

export type NewEmailPayload = {
  to: string[];
  cc?: string[];
  subject: string;
  comment: string;
  signatureHtml?: string;
  attachments: ReplyAttachment[];
  replyTo?: Recipient[];
};

function recipientList(addresses: string[] | undefined) {
  return (addresses || [])
    .map((value) => String(value || "").trim())
    .filter(Boolean)
    .map((address) => ({ emailAddress: { address } }));
}

async function findJustSent(mailbox: string, subject: string, draftId?: string): Promise<GraphMessage | undefined> {
  if (draftId) {
    try {
      return await getMessage(mailbox, draftId);
    } catch (err) {
      if (isListFetchSuperseded(err)) throw err;
    }
  }
  try {
    const data = await graphFetch<{ value?: GraphMessage[] }>(
      `/users/${encodeMailbox(mailbox)}/mailFolders/sentitems/messages`,
      {
        parameters: {
          $select: "id,subject,conversationId,from,toRecipients,ccRecipients,replyTo,sentDateTime,receivedDateTime,bodyPreview,isRead,hasAttachments",
          $top: "8",
          $orderby: "sentDateTime desc",
        },
        scope: "mutation",
      },
    );
    const wanted = String(subject || "").trim().toLowerCase();
    const rows = data?.value || [];
    return rows.find((row) => String(row.subject || "").trim().toLowerCase() === wanted) || rows[0];
  } catch (err) {
    if (isListFetchSuperseded(err)) throw err;
    return undefined;
  }
}

export type ComposeEmailPayload = {
  to: string[];
  cc?: string[];
  subject: string;
  bodyHtml: string;
  replyTo?: Recipient[];
  attachments?: ReplyAttachment[];
};

/** Send a new HTML message without requiring .eml attachments (Send Email wizard). */
export async function sendComposeEmail(
  mailbox: string,
  payload: ComposeEmailPayload,
): Promise<{ ok: true; message?: GraphMessage }> {
  const from = String(mailbox || "").trim();
  if (!from.includes("@")) throw new Error("Correspondence mailbox is missing.");
  const to = (payload.to || []).map((value) => String(value || "").trim()).filter(Boolean);
  if (!to.length) throw new Error("Add at least one recipient.");
  const replyTo = replyToPayload(payload.replyTo);
  const subject = String(payload.subject || "").trim();
  const html = String(payload.bodyHtml || "").trim();
  if (!html) throw new Error("Add a message body.");
  const draftBody: Record<string, unknown> = {
    subject,
    body: { contentType: "html", content: html.startsWith("<") ? html : buildReplyBodyHtml(html, "") },
    toRecipients: recipientList(to),
    ccRecipients: recipientList(payload.cc),
  };
  if (replyTo.length) draftBody.replyTo = replyTo;
  const draft = await graphFetch<GraphMessage>(`/users/${encodeMailbox(from)}/messages`, {
    method: "POST",
    body: draftBody,
    scope: "mutation",
  });
  if (!draft?.id) throw new Error("Could not create the new email draft.");
  if (replyTo.length) {
    try {
      const check = await getMessage(from, draft.id);
      if (!replyToPayload(check.replyTo).length) {
        await graphFetch(`/users/${encodeMailbox(from)}/messages/${encodeURIComponent(draft.id)}`, {
          method: "PATCH",
          body: { replyTo },
          scope: "mutation",
        });
      }
    } catch (err) {
      if (isListFetchSuperseded(err)) throw err;
    }
  }
  const attachments = (payload.attachments || []).filter((file) => file?.contentBytes && file.name);
  for (const file of attachments) {
    await addDraftAttachment(from, draft.id, file);
  }
  await graphFetch(`/users/${encodeMailbox(from)}/messages/${encodeURIComponent(draft.id)}/send`, {
    method: "POST",
    scope: "mutation",
  });
  const sent = await findJustSent(from, subject, draft.id);
  return { ok: true, message: sent ? { ...sent, mailbox: from } : undefined };
}

export async function sendNewEmail(
  mailbox: string,
  payload: NewEmailPayload,
): Promise<{ ok: true; message?: GraphMessage }> {
  const from = String(mailbox || "").trim();
  if (!from.includes("@")) throw new Error("Correspondence mailbox is missing.");
  const to = (payload.to || []).map((value) => String(value || "").trim()).filter(Boolean);
  if (!to.length) throw new Error("Add at least one recipient.");
  const attachments = (payload.attachments || []).filter((file) => file?.contentBytes && file.name);
  if (!attachments.length) throw new Error("No .eml attachments to send.");
  const replyTo = replyToPayload(payload.replyTo);
  const subject = String(payload.subject || "").trim();
  const draftBody: Record<string, unknown> = {
    subject,
    body: { contentType: "html", content: buildReplyBodyHtml(payload.comment, payload.signatureHtml || "") },
    toRecipients: recipientList(to),
    ccRecipients: recipientList(payload.cc),
  };
  if (replyTo.length) draftBody.replyTo = replyTo;
  const draft = await graphFetch<GraphMessage>(`/users/${encodeMailbox(from)}/messages`, {
    method: "POST",
    body: draftBody,
    scope: "mutation",
  });
  if (!draft?.id) throw new Error("Could not create the new email draft.");
  if (replyTo.length) {
    try {
      const check = await getMessage(from, draft.id);
      if (!replyToPayload(check.replyTo).length) {
        await graphFetch(`/users/${encodeMailbox(from)}/messages/${encodeURIComponent(draft.id)}`, {
          method: "PATCH",
          body: { replyTo },
          scope: "mutation",
        });
      }
    } catch (err) {
      if (isListFetchSuperseded(err)) throw err;
    }
  }
  for (const file of attachments) {
    await addDraftAttachment(from, draft.id, file);
  }
  await graphFetch(`/users/${encodeMailbox(from)}/messages/${encodeURIComponent(draft.id)}/send`, {
    method: "POST",
    scope: "mutation",
  });
  const sent = await findJustSent(from, subject, draft.id);
  return { ok: true, message: sent ? { ...sent, mailbox: from } : undefined };
}

async function addDraftAttachment(mailbox: string, draftId: string, file: ReplyAttachment): Promise<void> {
  const name = String(file.name || "attachment").trim() || "attachment";
  const contentType = String(file.contentType || "application/octet-stream");
  const size = Number(file.size) || 0;
  const path = `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(draftId)}`;
  if (size <= SIMPLE_ATTACHMENT_MAX) {
    await graphFetch(`${path}/attachments`, {
      method: "POST",
      body: {
        "@odata.type": "#microsoft.graph.fileAttachment",
        name,
        contentType,
        contentBytes: file.contentBytes,
      },
      scope: "mutation",
    });
    return;
  }
  const session = await graphFetch<{ uploadUrl?: string }>(`${path}/attachments/createUploadSession`, {
    method: "POST",
    body: {
      AttachmentItem: {
        attachmentType: "file",
        name,
        size,
      },
    },
    scope: "mutation",
  });
  const uploadUrl = String(session?.uploadUrl || "");
  if (!uploadUrl) throw new Error(`Could not start upload for ${name}.`);
  const bytes = base64ToBytes(file.contentBytes);
  for (let start = 0; start < bytes.length; start += UPLOAD_CHUNK) {
    const end = Math.min(start + UPLOAD_CHUNK, bytes.length);
    await putAttachmentChunk(uploadUrl, bytes, start, end, bytes.length);
  }
}

async function findLatestDraft(mailbox: string, conversationId?: string): Promise<GraphMessage | null> {
  try {
    const data = await graphFetch<{ value?: GraphMessage[] }>(
      `/users/${encodeMailbox(mailbox)}/mailFolders/drafts/messages`,
      {
        parameters: {
          $select: "id,subject,conversationId,lastModifiedDateTime,replyTo",
          $top: "8",
          $orderby: "lastModifiedDateTime desc",
        },
        scope: "mutation",
      },
    );
    const rows = data?.value || [];
    if (conversationId) {
      const match = rows.find((row) => row.conversationId === conversationId);
      if (match) return match;
    }
    return rows[0] || null;
  } catch (err) {
    if (isListFetchSuperseded(err)) throw err;
    return null;
  }
}

/** Reply All from a draft so Reply-To and the original signature survive send. */
export async function replyAll(
  mailbox: string,
  messageId: string,
  comment: string,
  options: ReplyAllOptions = {},
): Promise<unknown> {
  const text = String(comment || "").trim();
  if (!text) throw new Error("Write a reply before sending.");
  let replyTo = replyToPayload(options.replyTo);
  let signatureHtml = String(options.signatureHtml || "").trim();
  let signatureText = String(options.signatureText || "").trim();

  if (!replyTo.length && options.originalMessageId) {
    try {
      replyTo = await replyToFromOriginal(mailbox, options.originalMessageId);
    } catch (err) {
      if (isListFetchSuperseded(err)) throw err;
    }
  }

  const signatureBlock =
    signatureHtml ||
    (signatureText ? `<div>${escapeReplyHtml(signatureText).replace(/\n/g, "<br>")}</div>` : "");
  const path = `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}`;

  let draft: GraphMessage | null = null;
  try {
    draft = await graphFetch<GraphMessage>(`${path}/createReplyAll`, {
      method: "POST",
      body: { comment: text },
      scope: "mutation",
    });
  } catch (err) {
    if (isListFetchSuperseded(err)) throw err;
    console.warn("createReplyAll failed; looking for draft", err);
  }
  if (!draft?.id) {
    await sleep(500);
    draft = await findLatestDraft(mailbox, options.conversationId);
  }
  if (!draft?.id) throw new Error("Could not create the reply draft.");

  const toRecipients = replyToPayload(options.toRecipients);
  const ccRecipients = options.ccRecipients !== undefined ? replyToPayload(options.ccRecipients) : undefined;
  if (options.toRecipients !== undefined && !toRecipients.length) {
    throw new Error("Add at least one recipient.");
  }

  const patch: Record<string, unknown> = {
    body: { contentType: "html", content: buildReplyBodyHtml(text, signatureBlock) },
  };
  if (toRecipients.length) patch.toRecipients = toRecipients;
  if (ccRecipients) patch.ccRecipients = ccRecipients;
  if (replyTo.length) patch.replyTo = replyTo;

  await graphFetch(`/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(draft.id)}`, {
    method: "PATCH",
    body: patch,
    scope: "mutation",
  });

  if (replyTo.length) {
    try {
      const check = await getMessage(mailbox, draft.id);
      if (!replyToPayload(check.replyTo).length) {
        await graphFetch(`/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(draft.id)}`, {
          method: "PATCH",
          body: { replyTo },
          scope: "mutation",
        });
      }
    } catch (err) {
      if (isListFetchSuperseded(err)) throw err;
    }
  }

  for (const file of options.attachments || []) {
    if (!file?.contentBytes || !file.name) continue;
    await addDraftAttachment(mailbox, draft.id, file);
  }

  await graphFetch(`/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(draft.id)}/send`, {
    method: "POST",
    scope: "mutation",
  });
  return { ok: true };
}

/** Move to the mailbox Archive folder. Does not PATCH isRead. */
export async function archiveMessage(mailbox: string, messageId: string): Promise<unknown> {
  return moveMessage(mailbox, messageId, "archive");
}

/** Move to the mailbox Inbox folder. Does not PATCH isRead. */
export async function unarchiveMessage(mailbox: string, messageId: string): Promise<unknown> {
  return moveMessage(mailbox, messageId, "inbox");
}

async function moveMessage(
  mailbox: string,
  messageId: string,
  destinationId: "archive" | "inbox",
): Promise<unknown> {
  const path = `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}/move`;
  try {
    return await graphFetch(path, {
      method: "POST",
      body: { destinationId },
    });
  } catch (err) {
    const status = (err as GraphError).status;
    if (status !== 400 && status !== 404) throw err;
    const folder = await getFolder(mailbox, destinationId);
    return graphFetch(path, {
      method: "POST",
      body: { destinationId: folder.id },
    });
  }
}

export type GraphAttachment = {
  id: string;
  name?: string;
  contentType?: string;
  size?: number;
  isInline?: boolean;
  contentId?: string;
  contentBytes?: string;
};

const ATTACHMENT_SELECT = "id,name,contentType,size,isInline,contentId,contentBytes";

export async function listAttachments(mailbox: string, messageId: string, generation?: number): Promise<{ value: GraphAttachment[] }> {
  const path = `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}/attachments`;
  const scope = generation != null ? "detail" as const : undefined;
  try {
    return await graphFetch(path, { parameters: { $select: ATTACHMENT_SELECT }, generation, scope });
  } catch (err) {
    if (isListFetchSuperseded(err)) throw err;
    const status = (err as GraphError).status;
    if (status === 400) return graphFetch(path, { generation, scope });
    throw err;
  }
}

export async function getAttachment(mailbox: string, messageId: string, attachmentId: string, generation?: number): Promise<GraphAttachment> {
  return graphFetch(
    `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`,
    { generation, scope: generation != null ? "detail" : undefined },
  );
}

export function isInbound(message: GraphMessage, mailbox: string): boolean {
  if (message.isDraft) return false;
  const from = fromAddress(message);
  const box = mailboxAddress(mailbox);
  if (from && box && from === box) return false;
  return true;
}

export function attachmentToBlobUrl(attachment: GraphAttachment): string | undefined {
  if (!attachment.contentBytes) return undefined;
  try {
    const binary = atob(attachment.contentBytes);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
    const blob = new Blob([bytes], { type: attachment.contentType || "application/octet-stream" });
    return URL.createObjectURL(blob);
  } catch {
    return undefined;
  }
}
