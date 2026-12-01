import type { CrmDirectoryUser } from "./activeUsers";
import { looksLikeEml, parseEmlMessage } from "./eml";
import type { GraphMessage, Recipient } from "./types";
import {
  AZURE_ACCOUNT_ORG_VARIABLE,
  AZURE_BLOB_API_VERSION,
  AZURE_CONTAINER_ORG_VARIABLE,
  AZURE_HELPER_UPLOAD_URL,
  AZURE_SAS_ORG_VARIABLE,
  DEFAULT_AZURE_ACCOUNT,
  DEFAULT_AZURE_CONTAINER,
  GETAPPCONFIG_FUNCTION_NAME,
  GETAPPCONFIG_FUNCTION_URL,
  GETAPPCONFIG_VARIABLE_NAME,
  GETAPPCONFIG_ZAPIKEY,
  GET_CLAIM_PDF_FILES_FUNCTION_NAME,
  GET_CLAIM_PDF_FILES_FUNCTION_URL,
  GRAPH_ORG_VARIABLE,
  ZOHO_CLIENT_ID_ORG_VARIABLE,
  ZOHO_CLIENT_ID_ORG_VARIABLE_ALIASES,
  ZOHO_CLIENT_SECRET_ORG_VARIABLE,
  ZOHO_CLIENT_SECRET_ORG_VARIABLE_ALIASES,
  ZOHO_OAUTH_ORG_VARIABLE,
  ZOHO_REFRESH_TOKEN_ORG_VARIABLE,
  ZOHO_REFRESH_TOKEN_ORG_VARIABLE_ALIASES,
  carrierResponsesTabUrl,
  extractClaimNumber,
  forgetClaimDeepLink,
  handoffClaimToWebTab,
  isRelatedListWidget,
  readClaimDeepLink,
  readClaimFromHref,
  readClaimFromParamMap,
  readDealIdFromHref,
  readWidgetUserId,
  rememberClaimDeepLink,
  takeHandoffClaim,
  EXTERNAL_GRAPH_SETUP_BANNER,
  graphInboxSetupBanner,
  graphProxyFunctionName,
  pagesApiBase,
  skipZdbConnection,
  quietOAuthLogs,
  readPagesZohoOauthBootstrap,
  readPagesCrmUsersBootstrap,
  readPagesGraphOauthBootstrap,
  pagesPublishedGraphReady,
  zohoApiBase,
  workdriveConnectionName,
  zohoConnectionName,
} from "./config";
import type { ReplyAttachment } from "./graph";
import { todayIsoDate } from "./claimStage";

export type ZohoCrmUser = {
  id: string;
  name: string;
  email: string;
};

export type CpasUserProfile = {
  id: string;
  pid: string;
  ownerName: string;
  email: string;
};

let lastCrmUser: ZohoCrmUser | null = null;
const cpasUserByOwner = new Map<string, CpasUserProfile | null>();

export type ConnectionRequest = {
  url: string;
  method?: string;
  parameters?: Record<string, unknown> | string;
  body?: unknown;
  headers?: Record<string, string>;
  /** Zoho CONNECTION: 1 = form/query params, 2 = JSON payload body. */
  param_type?: number;
  /** CRM write body. Sent as parameters without stripping `data`. */
  jsonBody?: Record<string, unknown>;
  /**
   * Raw HTTP body. Sent as `body`, never merged into `parameters`.
   */
  rawBody?: string;
  /**
   * Deluge `files:getFile` — the picker File itself (not `{url,filename}`,
   * not a `content` key first). Stock SDK.invoke may drop this; CRM_EVENT keeps it.
   */
  files?: unknown;
  /** Older Zoho SDK alias for `method` (required on some CONNECTION file posts). */
  type?: string;
  /** Deluge invokeurl `detailed:true` — full HTTP wrapper when the SDK accepts it. */
  detailed?: boolean;
  /** WorkDrive file download — return raw bytes wrapper, not EML text extraction. */
  binaryResponse?: boolean;
  /**
   * Ask the connection not to inject Zoho Authorization (Azure SAS PUT).
   * Ignored if the SDK always adds Bearer.
   */
  include_authorization?: boolean;
  /** CONNECTION.invoke timeout. Graph hops default to 20s; Azure Blob PUT uses 30s. */
  timeoutMs?: number;
  /**
   * Force the connection owner's token (zohoadmin), not the signed-in user.
   * Requires zdbconnection "Use credentials of login user" = Off.
   */
  userAccess?: boolean;
};

type GraphOauthConfig = {
  tenant_id: string;
  client_id: string;
  client_secret: string;
  scope: string;
  grant_type: string;
  access_token?: string;
  access_token_expires_at?: number;
};

type ZohoOauthConfig = {
  client_id: string;
  client_secret: string;
  refresh_token: string;
  accounts_url: string;
  api_url: string;
  access_token?: string;
  access_token_expires_at?: number;
};

/** zdbconnection blocked Microsoft hosts. Never tell the user to create a CRM function. */
export const GRAPH_HOST_ALLOW_BANNER =
  "Mail could not load from Microsoft Graph. Allow login.microsoftonline.com and graph.microsoft.com on connection zdbconnection (or their HTTP connector).";

/** Short inbox panel. Prefer graphInboxSetupBanner() at runtime (Pages vs zip). */
export const GRAPH_SETUP_BANNER = GRAPH_HOST_ALLOW_BANNER;

/** @deprecated Use GRAPH_SETUP_BANNER. Kept so older UI copies still match. */
export const MSGRAPH_SETUP_BANNER = GRAPH_SETUP_BANNER;

type ZohoSdk = {
  embeddedApp?: {
    on: (event: string, handler: (data?: unknown) => void) => void;
    init: () => Promise<unknown>;
  };
  CRM?: {
    CONFIG?: {
      getCurrentUser?: () => Promise<unknown>;
    };
    API?: {
      getAllUsers?: (options: { Type: string }) => Promise<unknown>;
      getUser?: (options: Record<string, string>) => Promise<unknown>;
      getOrgVariable?: (name: string | { apiKeys: string[] }) => Promise<unknown>;
      searchRecord?: (options: {
        Entity: string;
        Type: string;
        Query: string;
      }) => Promise<unknown>;
      getRecord?: (options: {
        Entity: string;
        RecordID: string;
      }) => Promise<unknown>;
      getRelatedRecords?: (options: {
        Entity: string;
        RecordID: string;
        RelatedList: string;
        page?: number;
        per_page?: number;
      }) => Promise<unknown>;
      updateRecord?: (options: {
        Entity: string;
        RecordID?: string;
        APIData: Record<string, unknown>;
        Trigger?: string[];
      }) => Promise<unknown>;
      insertRecord?: (options: {
        Entity: string;
        APIData: Record<string, unknown> | Record<string, unknown>[];
        Trigger?: string[];
      }) => Promise<unknown>;
      attachFile?: (options: {
        Entity: string;
        RecordID: string;
        File: { Name: string; Content: Blob | File };
      }) => Promise<unknown>;
    };
    CONNECTION?: {
      invoke?: (name: string, payload: unknown) => Promise<unknown>;
    };
    FUNCTIONS?: {
      execute?: (name: string, data?: unknown) => Promise<unknown>;
    };
    /** Official widget file POST. FILE.fileParam is the multipart field name. */
    HTTP?: {
      get?: (data: Record<string, unknown>) => Promise<unknown>;
      post?: (data: Record<string, unknown>) => Promise<unknown>;
      put?: (data: Record<string, unknown>) => Promise<unknown>;
    };
    UI?: {
      Resize?: (data: { width: number; height: number }) => Promise<unknown>;
      Widget?: { open?: (data: Record<string, unknown>) => Promise<unknown> };
      WebTab?: { open?: (data: Record<string, unknown>) => Promise<unknown> };
      Popup?: { close?: () => Promise<unknown>; closeReload?: () => Promise<unknown> };
    };
  };
};

type ZsdkTrigger = (name: string, data: unknown, wait?: boolean) => Promise<unknown>;

let initPromise: Promise<ZohoCrmUser | null> | null = null;
let crmUsersBootstrapDone = false;
const crmUsersBootstrapWaiters: Array<() => void> = [];

/** External hosting: Graph (carrier_graph_proxy) runs only after Zoho CRM users lookup finishes. */
export function markCrmUsersBootstrapDone(): void {
  if (crmUsersBootstrapDone) return;
  crmUsersBootstrapDone = true;
  for (const wake of crmUsersBootstrapWaiters) wake();
  crmUsersBootstrapWaiters.length = 0;
}

function pagesCrmUsersPrimed(): boolean {
  if (!skipZdbConnection()) return false;
  const rows = readPagesCrmUsersBootstrap();
  return rows.length > 0 && rows.some((row) => String(row.role || "").trim().length > 0);
}

export async function waitForCrmUsersBootstrap(): Promise<void> {
  if (crmUsersBootstrapDone || pagesCrmUsersPrimed() || pagesPublishedGraphReady()) return;
  if (isRelatedListWidget()) return;
  await new Promise<void>((resolve) => {
    crmUsersBootstrapWaiters.push(resolve);
  });
}

/** GitHub Pages: embedded CRM users at publish — unlock Graph immediately. */
export function primePagesCrmUsersBootstrap(): CrmDirectoryUser[] {
  const users = fetchCrmUsersFromPagesBootstrap();
  if (users.length && crmUsersIncludeRoles(users)) markCrmUsersBootstrapDone();
  return users;
}
let zohoPageLoadSeen = false;
let zohoEmbeddedInitDone = false;
const ZOHO_INIT_TIMEOUT_MS = 25_000;
const ZOHO_PAGES_INIT_TIMEOUT_MS = 6_000;
/** External web tabs (e.g. Widget Testing) may never fire PageLoad; allow CONNECTION after init. */
const ZOHO_CONNECTION_PAGELOAD_GRACE_MS = 2_500;

function inCrmWidgetFrame(): boolean {
  if (typeof window === "undefined") return false;
  try {
    return window.self !== window.top;
  } catch {
    return true;
  }
}

async function waitForZohoConnectionReady(): Promise<void> {
  if (!inCrmWidgetFrame()) return;
  if (skipZdbConnection()) {
    await initZohoWidget();
    return;
  }
  await initZohoWidget();
  const deadline = Date.now() + 45_000;
  let invokeReadyAt = 0;
  while (Date.now() < deadline) {
    const invoke = getSdk()?.CRM?.CONNECTION?.invoke;
    if (zohoEmbeddedInitDone && typeof invoke === "function") {
      if (zohoPageLoadSeen) return;
      if (!invokeReadyAt) invokeReadyAt = Date.now();
      if (Date.now() - invokeReadyAt >= ZOHO_CONNECTION_PAGELOAD_GRACE_MS) {
        console.warn("Zoho CONNECTION ready after embeddedApp.init (PageLoad not seen yet).");
        return;
      }
    }
    await sleep(150);
  }
  throw new Error("Zoho CRM widget connection is not ready (wait for PageLoad and embeddedApp.init).");
}

function getSdk(): ZohoSdk | undefined {
  return window.ZOHO;
}

function getCrmEventTrigger(): ZsdkTrigger | undefined {
  const trigger = window._zdksdk?.getContext?.()?.Event?.Trigger;
  return typeof trigger === "function" ? trigger : undefined;
}

function cloneInvokeFile(value: unknown): unknown {
  if (value instanceof File) return new File([value], value.name, { type: value.type });
  return value;
}

/** Keep File objects intact for structured clone. JSON.stringify would drop the bytes. */
function cloneInvokeFiles(files: unknown): unknown {
  if (files instanceof File) return cloneInvokeFile(files);
  if (Array.isArray(files)) {
    return files.map((item) => {
      const rec = asRecord(item);
      if (!rec) return cloneInvokeFile(item);
      const out: Record<string, unknown> = { ...rec };
      if ("file" in out) out.file = cloneInvokeFile(out.file);
      if ("getFile" in out) out.getFile = cloneInvokeFile(out.getFile);
      if (out.content instanceof File) out.content = cloneInvokeFile(out.content);
      return out;
    });
  }
  const rec = asRecord(files);
  if (!rec) return files;
  const out: Record<string, unknown> = {};
  for (const [key, val] of Object.entries(rec)) {
    out[key] = cloneInvokeFile(val);
  }
  return out;
}

/**
 * Stock CONNECTION.invoke only copies url / method / param_type / parameters / headers
 * (and JSON.stringifies parameters). `files` never reaches the parent invokeurl hop.
 * Send the same CRM_CONNECTION event with `files` attached (Deluge: files:getFile).
 */
function dispatchConnectionInvoke(
  name: string,
  payload: Record<string, unknown>,
  stockInvoke?: (name: string, payload: unknown) => Promise<unknown>,
): Promise<unknown> {
  const trigger = getCrmEventTrigger();
  if (payload.files && trigger) {
    const inner: Record<string, unknown> = {
      url: payload.url,
      method: payload.method,
      type: payload.type || payload.method,
      files: cloneInvokeFiles(payload.files),
    };
    if (payload.param_type != null) inner.param_type = payload.param_type;
    if (payload.detailed != null) inner.detailed = payload.detailed;
    if (payload.parameters != null) {
      inner.parameters =
        typeof payload.parameters === "string" ? payload.parameters : JSON.stringify(payload.parameters);
    }
    if (payload.body != null && payload.body !== "") inner.body = payload.body;
    if (payload.headers != null) {
      inner.headers = typeof payload.headers === "string" ? payload.headers : JSON.stringify(payload.headers);
    }
    if (payload.include_authorization === false) inner.include_authorization = false;
    if (payload.user_access === false || payload.userAccess === false) {
      inner.user_access = false;
      inner.userAccess = false;
    }
    console.log("CONNECTION.invoke CRM_EVENT files", name, redactInvokePayload(inner));
    return trigger(
      "CRM_EVENT",
      {
        sdkVersion: "1",
        category: "CRM_CONNECTION",
        connectionName: name,
        data: { data: inner },
      },
      true,
    );
  }
  if (!stockInvoke) {
    return Promise.reject(new Error(`Zoho CONNECTION API is not available.`));
  }
  return stockInvoke(name, payload);
}

function asRecord(value: unknown): Record<string, unknown> | null {
  return value && typeof value === "object" ? (value as Record<string, unknown>) : null;
}

function pickUser(data: unknown): ZohoCrmUser | null {
  const root = asRecord(data);
  if (!root) return null;
  const nestedList = Array.isArray(root.users) ? root.users : Array.isArray(root.data) ? root.data : null;
  const nested = nestedList?.[0] ?? root.user;
  const raw = asRecord(nested) || root;
  const id = String(raw.id || raw.zuid || "");
  const email = String(raw.email || raw.email_id || "");
  const first = raw.first_name ? String(raw.first_name) : "";
  const last = raw.last_name ? String(raw.last_name) : "";
  const name = String(
    raw.full_name ||
      raw.fullName ||
      `${first} ${last}`.trim() ||
      raw.name ||
      "",
  );
  if (!id && !name && !email) return null;
  return { id, name: name || email || id, email };
}

async function fetchCurrentUser(): Promise<ZohoCrmUser | null> {
  const crm = getSdk()?.CRM;
  if (!crm) {
    const id = readWidgetUserId();
    return id ? { id, name: id, email: "" } : null;
  }

  const attempts: Array<() => Promise<unknown> | unknown> = [
    () => crm.CONFIG?.getCurrentUser?.(),
    () => crm.API?.getAllUsers?.({ Type: "CurrentUser" }),
    () => crm.API?.getUser?.({ Type: "CurrentUser" }),
  ];

  for (const attempt of attempts) {
    try {
      const result = await attempt();
      const user = pickUser(result);
      if (user) return user;
    } catch (error) {
      console.warn("Zoho current-user lookup failed", error);
    }
  }
  return null;
}

type WidgetPageContext = {
  entity: string;
  entityId: string;
  claim: string;
  buttonPosition: string;
};

let widgetPageContext: WidgetPageContext | null = null;
const claimListeners = new Set<(claim: string) => void>();
let lockedClaim = "";

function explicitClaim(value: unknown): string {
  if (typeof value === "string" || typeof value === "number") {
    const text = String(value).trim();
    if (/^10\d{5,6}$/.test(text)) return text;
    return readClaimDeepLink("", text) || readClaimDeepLink(text, "");
  }
  const rec = asRecord(value);
  if (!rec) return "";
  const nested = asRecord(rec.data) || asRecord(rec.Data) || asRecord(rec.Message) || asRecord(rec.message);
  return (
    readClaimFromParamMap(rec) ||
    readClaimFromParamMap(nested) ||
    extractClaimNumber(
      rec.claim ||
        rec.claimNumber ||
        rec.Claim ||
        rec.claim_number ||
        nested?.claim ||
        nested?.claimNumber ||
        nested?.Claim ||
        nested?.Deal_Name ||
        rec.Deal_Name ||
        "",
    )
  );
}

function publishClaim(claim: string, lock = false): string {
  const value = extractClaimNumber(claim);
  if (!value) return "";
  if (lockedClaim && lockedClaim !== value) return lockedClaim;
  rememberClaimDeepLink(value);
  if (lock) lockedClaim = value;
  widgetPageContext = {
    entity: widgetPageContext?.entity || "",
    entityId: widgetPageContext?.entityId || "",
    claim: value,
    buttonPosition: widgetPageContext?.buttonPosition || "",
  };
  for (const listener of claimListeners) listener(value);
  return value;
}

export function subscribeClaimDeepLink(listener: (claim: string) => void): () => void {
  claimListeners.add(listener);
  const current = extractClaimNumber(lockedClaim || widgetPageContext?.claim || "");
  if (current) listener(current);
  return () => {
    claimListeners.delete(listener);
  };
}

function capturePageData(data?: unknown) {
  const parsed = parseWidgetPageContext(data);
  if (parsed) {
    widgetPageContext = {
      entity: parsed.entity || widgetPageContext?.entity || "",
      entityId: parsed.entityId || widgetPageContext?.entityId || "",
      claim: parsed.claim || widgetPageContext?.claim || "",
      buttonPosition: parsed.buttonPosition || widgetPageContext?.buttonPosition || "",
    };
  }
  const claim = explicitClaim(data) || extractClaimNumber(parsed?.claim || "");
  if (claim) publishClaim(claim, true);
}

function firstRecordId(value: unknown): string {
  if (Array.isArray(value)) return firstRecordId(value[0]);
  const rec = asRecord(value);
  if (rec) {
    return String(rec.id || rec.ID || rec.EntityId || rec.entityId || rec.RecordID || "").trim();
  }
  return String(value || "").trim();
}

function parseWidgetPageContext(data: unknown): WidgetPageContext | null {
  const rec = asRecord(data);
  if (!rec) return null;
  const nested = asRecord(rec.data) || asRecord(rec.Data);
  const message = asRecord(rec.Message) || asRecord(rec.message) || asRecord(nested?.Message);
  const query =
    asRecord(rec.QueryParams) ||
    asRecord(rec.queryParams) ||
    asRecord(rec.params) ||
    asRecord(rec.Request) ||
    asRecord(sourceQuery(rec, nested));
  const source = nested || rec;
  const entity = String(source.Entity || source.entity || source.module || source.Module || "").trim();
  const entityId = firstRecordId(
    source.EntityId ||
      source.entityId ||
      source.recordId ||
      source.RecordID ||
      message?.dealId ||
      message?.EntityId,
  );
  const claim = extractClaimNumber(
    message?.claim ||
      message?.claimNumber ||
      message?.Deal_Name ||
      query?.claim ||
      query?.claimNumber ||
      query?.Deal_Name ||
      source.claim ||
      source.claimNumber ||
      source.Deal_Name ||
      "",
  );
  const buttonPosition = String(
    source.ButtonPosition || source.buttonPosition || rec.ButtonPosition || rec.buttonPosition || "",
  ).trim();
  if (!entity && !entityId && !claim && !buttonPosition) return null;
  return { entity, entityId, claim, buttonPosition };
}

function sourceQuery(rec: Record<string, unknown>, nested: Record<string, unknown> | null) {
  return asRecord(nested?.QueryParams) || asRecord(nested?.queryParams) || asRecord(rec.Parameters);
}

async function bootZoho(): Promise<ZohoCrmUser | null> {
  const sdk = getSdk();
  if (!sdk?.embeddedApp) {
    console.warn("Zoho SDK not available, continuing in standalone mode");
    return null;
  }

  sdk.embeddedApp.on("PageLoad", (data?: unknown) => {
    zohoPageLoadSeen = true;
    capturePageData(data);
  });
  sdk.embeddedApp.on("HistoryPopState", (data?: unknown) => {
    capturePageData(data);
  });
  sdk.embeddedApp.on("Notify", (data?: unknown) => {
    capturePageData(data);
  });
  try {
    window.addEventListener("message", (event) => {
      const origin = String(event.origin || "");
      if (!/zoho\.com|zwidgets\.com/i.test(origin)) return;
      const claim = explicitClaim(event.data);
      if (claim) publishClaim(claim, true);
    });
    window.addEventListener("hashchange", () => {
      const claim = readClaimFromBrowser();
      if (claim) publishClaim(claim, true);
    });
  } catch {
    /* ignore */
  }
  const initBudgetMs =
    skipZdbConnection() && !inCrmWidgetFrame() ? ZOHO_PAGES_INIT_TIMEOUT_MS : ZOHO_INIT_TIMEOUT_MS;
  try {
    await Promise.race([
      sdk.embeddedApp.init(),
      sleep(initBudgetMs).then(() => {
        throw new Error(`Zoho embeddedApp.init timed out after ${initBudgetMs}ms`);
      }),
    ]);
    zohoEmbeddedInitDone = true;
    if (!quietOAuthLogs()) console.log("Zoho SDK initialized successfully");
  } catch (error) {
    console.error("Failed to initialize Zoho SDK:", error);
    if (getSdk()?.CRM?.CONNECTION?.invoke) {
      zohoEmbeddedInitDone = true;
    }
  }
  return fetchCurrentUser();
}

function readClaimFromBrowser(): string {
  if (typeof window === "undefined") return "";
  const hrefs = [window.location.href, window.location.hash, window.name || "", document.referrer || ""];
  try {
    hrefs.push(window.parent.location.href, window.parent.location.hash);
  } catch {
    /* cross-origin CRM chrome */
  }
  try {
    hrefs.push(window.top?.location.href || "", window.top?.location.hash || "");
  } catch {
    /* cross-origin CRM chrome */
  }
  try {
    const params = window._zdksdk?.getContext?.()?.QueryParams;
    const fromSdk = readClaimFromParamMap(params as Record<string, unknown> | undefined);
    if (fromSdk) return fromSdk;
    if (params) {
      for (const value of Object.values(params)) {
        const href = String(value || "");
        if (!/^https?:/i.test(href) && !href.includes("claim=")) continue;
        const found = readClaimFromHref(href) || readClaimDeepLink("", href);
        if (found) return found;
      }
    }
  } catch {
    /* ignore */
  }
  for (const href of hrefs) {
    const found = readClaimFromHref(href) || readClaimDeepLink("", href);
    if (found) return found;
  }
  return readClaimDeepLink(window.location.search, window.location.hash);
}

function readDealIdFromBrowser(): string {
  if (typeof window === "undefined") return "";
  const hrefs = [document.referrer || "", window.name || "", window.location.href];
  try {
    hrefs.push(window.parent.location.href);
  } catch {
    /* cross-origin */
  }
  try {
    hrefs.push(window.top?.location.href || "");
  } catch {
    /* cross-origin */
  }
  try {
    const params = window._zdksdk?.getContext?.()?.QueryParams;
    if (params) {
      for (const value of Object.values(params)) {
        const text = String(value || "");
        if (/^https?:/i.test(text) || /Potentials\//i.test(text)) hrefs.push(text);
      }
    }
  } catch {
    /* ignore */
  }
  for (const href of hrefs) {
    const id = readDealIdFromHref(href);
    if (id) return id;
  }
  return "";
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, ms));
}

function claimFromDealRecord(record: Record<string, unknown> | null | undefined): string {
  if (!record) return "";
  for (const key of ["Deal_Name", "deal_name", "Name", "Claim_Number", "claim_number", "ClaimNumber", "Claim"]) {
    const found = extractClaimNumber(record[key]);
    if (found) return found;
  }
  return "";
}

async function claimFromDealId(dealId: string): Promise<string> {
  const record = await getDeal(dealId);
  const claim = claimFromDealRecord(record);
  if (claim) publishClaim(claim, true);
  return claim;
}

/** Claim from iframe claim=/Deal_Name=, PageLoad, or the Deal that opened this tab. */
export async function resolveClaimFromWidgetContext(): Promise<string> {
  const take = (value: string) => {
    const claim = extractClaimNumber(value);
    if (claim) publishClaim(claim, true);
    return claim;
  };

  if (isRelatedListWidget()) {
    return resolveClaimFromRelatedList(take);
  }

  const fromHandoff = take(takeHandoffClaim());
  if (fromHandoff) return fromHandoff;

  const fromBrowser = take(readClaimFromBrowser());
  if (fromBrowser) return fromBrowser;
  forgetClaimDeepLink();

  await initZohoWidget();
  const fromPage = take(widgetPageContext?.claim || "");
  if (fromPage) return fromPage;

  const entityId =
    widgetPageContext?.entityId ||
    readDealIdFromBrowser();
  if (entityId && (!widgetPageContext?.entity || /deals|potentials/i.test(widgetPageContext.entity) || !widgetPageContext.entity)) {
    const match = await claimFromDealId(entityId);
    if (match) return match;
  }

  const deadline = Date.now() + 2500;
  while (Date.now() < deadline) {
    await sleep(200);
    const late = take(readClaimFromBrowser()) || take(widgetPageContext?.claim || "");
    if (late) return late;
    const lateDeal = readDealIdFromBrowser();
    if (lateDeal) {
      const match = await claimFromDealId(lateDeal);
      if (match) return match;
    }
  }
  return lockedClaim;
}

let relatedListDealId = "";

export function getRelatedListDealId(): string {
  return relatedListDealId || widgetPageContext?.entityId || "";
}

function rememberRelatedListDeal(dealId: string) {
  const id = String(dealId || "").trim();
  if (id) relatedListDealId = id;
}

/** Related list: PageLoad Entity/EntityId → Deal_Name. No URL, no web-tab handoff. */
async function resolveClaimFromRelatedList(take: (value: string) => string): Promise<string> {
  await initZohoWidget();
  rememberRelatedListDeal(widgetPageContext?.entityId || "");
  const fromPage = take(widgetPageContext?.claim || "");
  if (fromPage) return fromPage;

  const entityId = widgetPageContext?.entityId || "";
  rememberRelatedListDeal(entityId);
  if (entityId && (!widgetPageContext?.entity || /deals|potentials/i.test(widgetPageContext.entity) || !widgetPageContext.entity)) {
    const match = await claimFromDealId(entityId);
    if (match) return match;
  }

  const deadline = Date.now() + 2500;
  while (Date.now() < deadline) {
    await sleep(200);
    const late = take(widgetPageContext?.claim || "");
    if (late) return late;
    const lateDeal = widgetPageContext?.entityId || "";
    if (lateDeal) {
      const match = await claimFromDealId(lateDeal);
      if (match) return match;
    }
  }
  return lockedClaim;
}

export function initZohoWidget(): Promise<ZohoCrmUser | null> {
  if (!initPromise) {
    initPromise = bootZoho().then((user) => {
      lastCrmUser = user;
      return user;
    });
  }
  return initPromise;
}

export function isDealButtonPopup(): boolean {
  return Boolean(widgetPageContext?.buttonPosition);
}

let lastRelatedListHeight = 0;

export function resetRelatedListHeight(): void {
  lastRelatedListHeight = 0;
}

function measureRelatedListHeight(): number {
  const screenH = Number(window.screen?.availHeight || window.screen?.height || 1080);
  const room = Math.round(screenH - 240);
  return Math.min(900, Math.max(560, room));
}

/** Grow the Deal related-list iframe to the app. Locked list pane is not scrollable. */
export async function resizeRelatedList(): Promise<void> {
  if (!isRelatedListWidget()) return;
  const mode = "Zoho page scroll only";
  const screenW = Number(window.screen?.availWidth || window.screen?.width || 1440);
  const width = Math.max(960, Math.round(screenW - 24));
  const height = measureRelatedListHeight();
  if (Math.abs(height - lastRelatedListHeight) < 4) return;
  lastRelatedListHeight = height;
  const resize = getSdk()?.CRM?.UI?.Resize;
  const apply = async () => {
    if (typeof resize === "function") {
      await resize({ width, height });
      return;
    }
    const trigger = getCrmEventTrigger();
    if (trigger) {
      await trigger("CRM_EVENT", { category: "UI", action: "RESIZE", data: { width, height } }, true);
    }
  };
  try {
    await apply();
    window.setTimeout(() => {
      void apply().catch(() => undefined);
    }, 400);
  } catch (error) {
    console.warn("Related list resize failed", error, mode);
  }
}

/** Expand the Deal-button widget popup if a new tab cannot be opened. */
export async function resizeWidgetToFullPage(): Promise<void> {
  if (!widgetPageContext?.buttonPosition) return;
  const width = Math.max(1100, Math.round((window.screen?.availWidth || 1440) - 16));
  const height = Math.max(720, Math.round((window.screen?.availHeight || 900) - 24));
  const resize = getSdk()?.CRM?.UI?.Resize;
  try {
    if (typeof resize === "function") {
      await resize({ width, height });
      return;
    }
    const trigger = getCrmEventTrigger();
    if (trigger) {
      await trigger("CRM_EVENT", { category: "UI", action: "RESIZE", data: { width, height } }, true);
    }
  } catch (error) {
    console.warn("Widget full-page resize failed", error);
  }
}

/** Open https://crm.zoho.com/.../tab/WebTab29 in a new tab. No ?widgetparams= (Invalid URL). */
export async function openCarrierResponsesWebTab(claim: string): Promise<boolean> {
  const value = extractClaimNumber(claim);
  if (!value) return false;
  handoffClaimToWebTab(value);
  const url = carrierResponsesTabUrl();
  if (!/\/tab\/WebTab29\/?$/i.test(url)) {
    console.warn("Refusing to open a CRM tab that is not WebTab29", url);
    return false;
  }
  try {
    const opened = window.top?.open(url, "_blank") || window.open(url, "_blank");
    return Boolean(opened);
  } catch (error) {
    console.warn("Could not open WebTab29 in a new tab", error);
    return false;
  }
}

export async function closeZohoPopup(): Promise<void> {
  const close = getSdk()?.CRM?.UI?.Popup?.close;
  if (typeof close !== "function") return;
  try {
    await close();
  } catch (error) {
    console.warn("Zoho popup close failed", error);
  }
}

function connectionMissingBanner(name: string): string {
  if (/zworkdrive/i.test(name)) {
    return "Create Zoho Connection with link name exactly zworkdrive (WorkDrive scopes), then Refresh.";
  }
  if (/zdbconnection/i.test(name)) {
    return "Create Zoho Connection with link name exactly zdbconnection, then Refresh.";
  }
  return GRAPH_SETUP_BANNER;
}

export const GRAPH_HOP_TIMEOUT_MS = 20_000;
/** Payment-queue helper only — 4s, non-blocking. Azure uploads use AZURE_UPLOAD_TIMEOUT_MS. */
export const HELPER_TIMEOUT_MS = 4000;
/** zdbconnection PUT to the Azure SAS URL (Zoho servers, same as CRM invokeurl). */
export const AZURE_UPLOAD_TIMEOUT_MS = 30_000;
/** Per-hop cap for `getclaimpdffiles` (Deluge download + base64). */
export const CLAIM_PDF_FUNCTION_TIMEOUT_MS = 40_000;
export const CLAIM_PDF_BATCH_TIMEOUT_MS = 90_000;
export const AZURE_PUT_AUTH_ERROR = "Azure rejected the PUT (auth).";
/** Skip only absurdly huge attachments. Normal correspondence files must go to Azure. */
export const MAX_AZURE_FILE_BYTES = 15 * 1024 * 1024;
export const AZURE_ORG_VARS_MISSING =
  "cannot upload — org variables myAzureAccount / myAzureContainer / sasToken not found";
const CRM_SDK_TIMEOUT_MS = 12_000;

type StageSubmitSession = {
  helperFailed: boolean;
};

let stageSubmitSession: StageSubmitSession = {
  helperFailed: false,
};

/** Reset payment-queue skip flags at the start of Change Claim(s) Stage submit. */
export function beginStageSubmitSession() {
  stageSubmitSession = { helperFailed: false };
}

function markHelperFailed() {
  stageSubmitSession.helperFailed = true;
}

export function claimFileAzureName(file: File): string {
  const raw = String(file?.name || "attachment").replace(/[/\\]/g, "_");
  const cleaned = raw.replace(/[\u0000-\u001f\u007f]/g, "").replace(/[?#]/g, "_").trim();
  return cleaned || "attachment";
}

function encodeBlobPathSegment(segment: string): string {
  return encodeURIComponent(segment);
}

export function claimFileAzurePath(_claimNumber: string, fileName: string): string {
  return `multiple/other_files/${fileName}`;
}

export function claimFileAzureAddress(
  account: string,
  container: string,
  _claimNumber: string,
  fileName: string,
): string {
  return `https://${account}.blob.core.windows.net/${container}/multiple/other_files/${encodeBlobPathSegment(fileName)}`;
}

function withWriteTimeout<T>(promise: Promise<T>, label: string): Promise<T> {
  return withSdkTimeout(promise, label, CRM_SDK_TIMEOUT_MS);
}

function withSdkTimeout<T>(promise: Promise<T>, label: string, ms: number): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timeout = new Promise<never>((_, reject) => {
    timer = setTimeout(
      () => reject(new Error(`${label} timed out after ${ms / 1000}s.`)),
      ms,
    );
  });
  return Promise.race([promise, timeout]).finally(() => {
    if (timer !== undefined) clearTimeout(timer);
  });
}

/** Browser fetch for payment-queue only. 4s abort; first timeout/CORS skips later queue checks. */
async function fetchHelper(url: string, init: RequestInit = {}): Promise<Response | null> {
  if (stageSubmitSession.helperFailed) {
    console.warn("zoho-helper skipped (already failed this submit)");
    return null;
  }
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), HELPER_TIMEOUT_MS);
  try {
    const response = await fetch(url, { ...init, signal: controller.signal });
    if (!response.ok) {
      markHelperFailed();
      return null;
    }
    return response;
  } catch (error) {
    markHelperFailed();
    console.warn("zoho-helper skipped (timeout, CORS, or network)", error);
    return null;
  } finally {
    clearTimeout(timer);
  }
}

export function isGraphHopTimeout(err: unknown): boolean {
  if (!err) return false;
  const rec = asRecord(err);
  if (rec?.graphHopTimeout === true) return true;
  const message =
    err instanceof Error ? err.message : typeof err === "string" ? err : compactJson(err);
  return /hung \/ no response after 20s/i.test(message);
}

function graphHopTimeoutError(label: string): Error {
  return Object.assign(
    new Error(
      `${label} hung / no response after 20s. Check that zdbconnection can reach login.microsoftonline.com and graph.microsoft.com.`,
    ),
    { graphHopTimeout: true, status: 504, code: "GRAPH_HOP_TIMEOUT" },
  );
}

function withGraphHopTimeout<T>(promise: Promise<T>, label: string): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timeout = new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(graphHopTimeoutError(label)), GRAPH_HOP_TIMEOUT_MS);
  });
  return Promise.race([promise, timeout]).finally(() => {
    if (timer !== undefined) clearTimeout(timer);
  });
}

function withInvokeTimeout<T>(promise: Promise<T>, label: string, timeoutMs: number): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timeout = new Promise<never>((_, reject) => {
    timer = setTimeout(
      () => reject(new Error(`${label} timed out after ${Math.round(timeoutMs / 1000)}s.`)),
      timeoutMs,
    );
  });
  return Promise.race([promise, timeout]).finally(() => {
    if (timer !== undefined) clearTimeout(timer);
  });
}

export function isStandaloneRequiredError(_err: unknown): boolean {
  return false;
}

export function isConnectionMissingError(err: unknown): boolean {
  if (!err) return false;
  if (skipZdbConnection()) return false;
  if (isGraphHopTimeout(err) || isStandaloneRequiredError(err)) return false;
  const rec = asRecord(err);
  if (rec?.graphSetup === true) return true;
  if (rec?.microsoftHostBlocked === true || isMicrosoftHostBlocked(err)) return true;
  const connection = String(rec?.connection || "");
  if (connection && /zdbconnection/i.test(connection) && !rec?.graphSetup) return false;
  if (rec?.connectionMissing === true) {
    return !connection || /msgraph/i.test(connection);
  }
  const message =
    err instanceof Error
      ? err.message
      : typeof err === "string"
        ? err
        : compactJson(err);
  return (
    /Mail could not load from Microsoft Graph/i.test(message) ||
    /Allow login\.microsoftonline\.com and graph\.microsoft\.com/i.test(message) ||
    /GRAPH_VAR_MISSING|GRAPH_VARIABLES_MISSING/i.test(message) ||
    /organization variable named graph/i.test(message) ||
    /confirm organization variable graph/i.test(message) ||
    /getOrgVariable\("graph"\)/i.test(message) ||
    /connection missing:\s*yes/i.test(message) ||
    /INVALID_CONNECTION|CONNECTION_NOT_FOUND/i.test(message)
  );
}

function friendlyCrmWriteError(text: string): string | null {
  const blob = String(text || "");
  if (isRecordUpdatedMessage(blob) || /CRM write did not confirm SUCCESS/i.test(blob)) {
    return null;
  }
  if (/AUTHENTICATION_FAILURE|Authentication failed/i.test(blob)) {
    return "Could not update this Deal with the Zoho bearer token.";
  }
  if (/\{/.test(blob) && /"code"\s*:/.test(blob)) {
    const message = blob.match(/"message"\s*:\s*"((?:\\.|[^"\\])*)"/i);
    if (message?.[1]) return message[1].replace(/\\"/g, '"');
    return "Zoho CRM could not update this claim.";
  }
  return null;
}

export function formatUnknownError(err: unknown): string {
  const record = asRecord(err);
  let text = "";
  if (isGraphHopTimeout(err) || (asRecord(err)?.sentItemsTimeout === true)) {
    text = err instanceof Error && err.message ? err.message : graphHopTimeoutError("Graph hop").message;
  } else if (record?.microsoftHostBlocked === true || isMicrosoftHostBlocked(err)) {
    return graphInboxSetupBanner();
  } else if (record?.graphSetup === true) {
  text =
    err instanceof Error && err.message
      ? err.message
      : skipZdbConnection()
        ? EXTERNAL_GRAPH_SETUP_BANNER
        : GRAPH_SETUP_BANNER;
  } else if (isConnectionMissingError(err)) {
    return skipZdbConnection() ? EXTERNAL_GRAPH_SETUP_BANNER : GRAPH_SETUP_BANNER;
  } else if (err instanceof Error && err.message && /Zoho code:|getOrgVariable|CONNECTION\.invoke/i.test(err.message)) {
    if (isMicrosoftHostBlocked(err)) return graphInboxSetupBanner();
    text = err.message;
  } else if (isBareInvalidData(err) || isBareInvalidData(record?.zoho ?? record?.graph ?? err)) {
    text = formatZohoCallError("Zoho CRM", record?.zoho ?? record?.graph ?? err, err);
  } else if (err instanceof Error && err.message) {
    text = err.message;
    if (/Parentwindow reference not found/i.test(text)) {
      text =
        "Zoho CRM bridge is not ready. Close this tab and reopen Widget Testing (needs serviceOrigin and frameorigin on the widget URL), then Refresh.";
    }
  } else if (record?.message) {
    const message = String(record.message);
    text = /^invalid data$/i.test(message.trim()) ? formatZohoCallError("Zoho CRM", record, err) : message;
  } else if (typeof err === "string" && err.trim()) {
    text = /^invalid data$/i.test(err.trim()) ? formatZohoCallError("Zoho CRM", err, err) : err;
  } else {
    text = compactJson(err) || "Unknown error";
  }
  const friendly = friendlyCrmWriteError(text);
  return String(redactSecrets(friendly || text));
}

/** Expandable technical dump. Secrets are redacted. Not shown unless the user opens details. */
export function formatErrorDetails(err: unknown): string {
  const record = asRecord(err);
  const lines: string[] = [];
  if (record?.corsBlocked === true) lines.push("Browser Graph: request blocked (CORS or network).");
  if (record?.microsoftHostBlocked === true || isMicrosoftHostBlocked(err)) {
    lines.push(
      skipZdbConnection()
        ? "External hosting does not use zdbconnection for Graph. Use carrier_graph_proxy in CRM."
        : "zdbconnection could not reach login.microsoftonline.com and graph.microsoft.com. Allow those hosts on connection zdbconnection (or their HTTP connector).",
    );
  }
  if (err instanceof Error && err.message && err.message !== GRAPH_SETUP_BANNER && err.message !== GRAPH_HOST_ALLOW_BANNER) {
    lines.push(String(redactSecrets(err.message)));
  }
  if (record?.zoho != null && record.zoho !== err) lines.push(compactJson(record.zoho));
  else if (record?.graph != null) lines.push(compactJson(record.graph));
  const joined = lines.filter(Boolean).join("\n\n");
  return String(redactSecrets(joined || compactJson(err)));
}

const SECRET_KEY = /client_secret|client_id|access_token|refresh_token|id_token|password|^authorization$|^credentials$|sas|sig$|fileBase64|file_base64|^file$|^content$/i;

function looksLikeSasToken(text: string): boolean {
  return /(?:^|[?&])sv=\d{4}-\d{2}-\d{2}/i.test(text) && /(?:^|[?&])sig=/i.test(text);
}

function redactSecrets(value: unknown, depth = 0): unknown {
  if (depth > 8) return "[…]";
  if (typeof value === "string") {
    if (looksLikeSasToken(value)) return "[redacted]";
    return value
      .replace(/"client_secret"\s*:\s*"[^"]*"/gi, '"client_secret":"[redacted]"')
      .replace(/"client_id"\s*:\s*"[^"]*"/gi, '"client_id":"[redacted]"')
      .replace(/client_secret=[^&\s"']+/gi, "client_secret=[redacted]")
      .replace(/client_id=[^&\s"']+/gi, "client_id=[redacted]")
      .replace(/access_token=[^&\s"']+/gi, "access_token=[redacted]")
      .replace(/refresh_token=[^&\s"']+/gi, "refresh_token=[redacted]")
      .replace(/zapikey=[^&\s"']+/gi, "zapikey=[redacted]")
      .replace(/Bearer\s+[A-Za-z0-9._\-+/=]+/gi, "Bearer [redacted]")
      .replace(/Zoho-oauthtoken\s+\S+/gi, "Zoho-oauthtoken [redacted]")
      .replace(/(oauth2\/v2\.0\/token)\?[^ \n"'<>]+/gi, "$1")
      .replace(/(https:\/\/[^\s"'<>]+?\.blob\.core\.windows\.net\/[^\s?"'<>]+)(\?[^\s"'<>]+)/gi, "$1?[redacted]")
      .replace(/([?&](?:sig|se|sp|sv|spr|srt|ss|st|ske|skoid|sktid|skt|sko|sks|skv)=)[^&\s"']+/gi, "$1[redacted]");
  }
  if (Array.isArray(value)) return value.map((item) => redactSecrets(item, depth + 1));
  const rec = asRecord(value);
  if (!rec) return value;
  const out: Record<string, unknown> = {};
  for (const [key, val] of Object.entries(rec)) {
    out[key] = SECRET_KEY.test(key) ? "[redacted]" : redactSecrets(val, depth + 1);
  }
  return out;
}

function truncateInvokeLog(value: unknown, depth = 0): unknown {
  if (depth > 8) return "[…]";
  if (typeof File !== "undefined" && value instanceof File) {
    return { File: value.name, size: value.size, type: value.type };
  }
  if (typeof value === "string") {
    if (value.length <= 160) return value;
    return `${value.slice(0, 48)}…(${value.length} chars)`;
  }
  if (Array.isArray(value)) return value.map((item) => truncateInvokeLog(item, depth + 1));
  const rec = asRecord(value);
  if (!rec) return value;
  const out: Record<string, unknown> = {};
  for (const [key, val] of Object.entries(rec)) {
    out[key] = truncateInvokeLog(val, depth + 1);
  }
  return out;
}

function redactInvokePayload(payload: Record<string, unknown>): Record<string, unknown> {
  return truncateInvokeLog(redactSecrets(payload)) as Record<string, unknown>;
}

function compactJson(value: unknown, max = 4000): string {
  if (value == null) return "";
  const safe = redactSecrets(value);
  if (typeof safe === "string") return safe.length > max ? `${safe.slice(0, max)}\n…(truncated)` : safe;
  try {
    const text = JSON.stringify(safe, null, 2);
    if (!text) return "";
    return text.length > max ? `${text.slice(0, max)}\n…(truncated)` : text;
  } catch {
    return String(value);
  }
}

function zohoCodeOf(value: unknown): string {
  const rec = asRecord(value);
  if (!rec) return "";
  const details = asRecord(rec.details) || asRecord(rec.Details);
  return String(rec.code || rec.Code || details?.code || details?.CODE || rec.CODE || "");
}

function zohoMessageOf(value: unknown): string {
  const rec = asRecord(value);
  if (!rec) return typeof value === "string" ? value : "";
  const details = asRecord(rec.details) || asRecord(rec.Details);
  return String(rec.message || rec.Message || rec.error || details?.message || details?.Message || "");
}

function zohoDetailsOf(value: unknown): Record<string, unknown> | null {
  const rec = asRecord(value);
  if (!rec) return null;
  return asRecord(rec.details) || asRecord(rec.Details);
}

function isBareInvalidData(value: unknown): boolean {
  if (typeof value === "string") return /^invalid data$/i.test(value.trim());
  const rec = asRecord(value);
  if (!rec) return false;
  const message = zohoMessageOf(rec);
  const code = zohoCodeOf(rec);
  return /INVALID_DATA/i.test(code) || /^invalid data$/i.test(message.trim());
}

function formatZohoCallError(call: string, response: unknown, thrown?: unknown): string {
  const root = asRecord(response) || asRecord(thrown) || {};
  const details = zohoDetailsOf(root) || zohoDetailsOf(thrown);
  const code = zohoCodeOf(root) || zohoCodeOf(thrown);
  const message = zohoMessageOf(root) || zohoMessageOf(thrown) || (thrown instanceof Error ? thrown.message : "");
  const status = root.status ?? root.Status ?? asRecord(thrown)?.status;
  const lines = [
    `${call} failed`,
    message ? `Zoho message: ${message}` : "",
    code ? `Zoho code: ${code}` : "",
    status != null && status !== "" ? `Zoho status: ${String(status)}` : "",
    details ? `Zoho details: ${compactJson(details)}` : "Zoho details: (none)",
    response != null ? `Zoho response: ${compactJson(response)}` : "",
    thrown != null && thrown !== response ? `Thrown: ${compactJson(thrown)}` : "",
  ].filter(Boolean);
  return lines.join("\n");
}

function parseMaybeJson(value: unknown): unknown {
  if (typeof value !== "string") return value;
  const trimmed = value.trim();
  if (!trimmed) return "";
  try {
    return JSON.parse(trimmed);
  } catch {
    return value;
  }
}

/** Batch Pro Lookup reads the upstream body from details.statusMessage, then statusInfo. */
function invokeBody(response: Record<string, unknown>): unknown {
  const details = asRecord(response.details) || asRecord(response.Details) || {};
  const raw = details.statusMessage ?? details.statusInfo ?? details.body ?? details.data ?? details.statusMessage;
  return parseMaybeJson(raw);
}

/** Helper `error` only. CONNECTION can be SUCCESS while details.statusMessage.status is error. */
function pickAzureHelperError(value: unknown, depth = 0): string | null {
  if (value == null || depth > 8) return null;
  if (typeof value === "string") {
    const parsed = parseMaybeJson(value);
    return parsed === value ? null : pickAzureHelperError(parsed, depth + 1);
  }
  if (Array.isArray(value)) {
    for (const item of value) {
      const found = pickAzureHelperError(item, depth + 1);
      if (found) return found;
    }
    return null;
  }
  const rec = asRecord(value);
  if (!rec) return null;
  const status = String(rec.status ?? "").toLowerCase();
  const errText = typeof rec.error === "string" ? rec.error.trim() : "";
  const helperBlob = `${errText} ${typeof rec.message === "string" ? rec.message : ""}`;
  const looksLikeHelper =
    /file upload \(['"](?:content|file|getFile)['"]\)|file upload|url.+filename must be provided|Azure Blob Storage|Only http and https URLs are supported/i.test(
      helperBlob,
    );
  if (/Only http and https URLs are supported/i.test(helperBlob)) {
    return errText || "Only http and https URLs are supported";
  }
  if (errText && (status === "error" || looksLikeHelper)) return errText;
  if (status === "error") {
    const message = typeof rec.message === "string" ? rec.message.trim() : "";
    if (message && /fail|azure|upload/i.test(message)) return message;
  }
  for (const key of ["statusMessage", "details", "Details", "body", "data", "zoho"]) {
    if (rec[key] == null) continue;
    const found = pickAzureHelperError(rec[key], depth + 1);
    if (found) return found;
  }
  return null;
}

/** Short upload error for the Claim Stage modal. Never dump SAS or CONNECTION JSON. */
export function formatAzureHelperError(err: unknown): string {
  const rec = asRecord(err);
  const raw =
    (rec?.azureOrgVarsMissing === true && AZURE_ORG_VARS_MISSING) ||
    (rec?.azureHelper === true && err instanceof Error && err.message.trim()) ||
    pickAzureHelperError(err) ||
    pickAzureHelperError(rec?.zoho) ||
    pickAzureHelperError(rec?.graph) ||
    "";
  const text = String(raw || (err instanceof Error ? err.message : typeof err === "string" ? err : ""));
  const safe = String(redactSecrets(text));
  if (/cannot upload — org variables/i.test(safe)) return AZURE_ORG_VARS_MISSING;
  if (rec?.azureAuthFailed === true && rec?.azureBlobPut === true) {
    return AZURE_PUT_AUTH_ERROR;
  }
  const line = safe.match(/Either a file upload[^\n]+/i);
  if (line) return line[0].trim();
  const httpOnly = safe.match(/Only http and https URLs are supported/i);
  if (httpOnly) return httpOnly[0];
  const failed = safe.match(/Failed to upload file to Azure Blob Storage/i);
  if (failed) return failed[0];
  const azureStatus = safe.match(/Azure upload failed \(\d+\)/i);
  if (azureStatus) return azureStatus[0];
  const cleaned = safe.replace(/^[\s\S]*?was not uploaded to Azure\.\s*/i, "").trim();
  if (/failed to fetch/i.test(safe) || /failed to fetch/i.test(cleaned)) {
    return "Failed to upload file to Azure Blob Storage";
  }
  if (cleaned && !/[{[]/.test(cleaned) && cleaned.length < 240) return cleaned;
  return "Failed to upload file to Azure Blob Storage";
}

function detectConnectionMissing(
  name: string,
  root: Record<string, unknown>,
  details: Record<string, unknown> | null,
  zohoMessage: string,
  httpCode: number,
): boolean {
  const blob = `${zohoMessage} ${compactJson(root)}`.toLowerCase();
  if (
    /invalid_connection|connection not found|unknown connection|no such connection|connection does not exist|invalid connection/.test(
      blob,
    )
  ) {
    return true;
  }
  const code = String(root.code || root.Code || details?.CODE || details?.code || "");
  if (/INVALID_CONNECTION|CONNECTION_NOT_FOUND|INVALID_NAME/i.test(code)) return true;
  const hasUpstream = Boolean(details?.statusMessage || details?.statusInfo);
  if (/invoke action failed/i.test(zohoMessage) && !hasUpstream && !httpCode) return true;
  if (name && /msgraph/i.test(name) && /invoke action failed/i.test(zohoMessage) && !hasUpstream) return true;
  return false;
}

function invokeFailure(name: string, request: ConnectionRequest, response: unknown, thrown?: unknown): Error {
  const root = asRecord(response) || asRecord(thrown) || {};
  const details = asRecord(root.details) || asRecord(root.Details);
  const thrownMessage =
    thrown instanceof Error
      ? thrown.message
      : asRecord(thrown)?.message
        ? String(asRecord(thrown)?.message)
        : thrown != null && thrown !== response
          ? String(thrown)
          : "";
  const zohoStatus = root.status ?? root.Status ?? asRecord(thrown)?.status;
  const zohoCode = root.code ?? root.Code ?? details?.CODE ?? details?.code;
  const httpCode = Number(details?.CODE ?? details?.code ?? details?.statusCode ?? 0);
  const zohoMessage = String(
    root.message || root.error || thrownMessage || "Invoke action failed",
  );
  const connectionMissing = detectConnectionMissing(name, root, details, zohoMessage, httpCode);
  if (connectionMissing) {
    return Object.assign(new Error(connectionMissingBanner(name)), {
      status: httpCode || 502,
      zoho: response ?? thrown,
      connection: name,
      connectionMissing: true,
    });
  }
  const dump = formatZohoCallError(`CONNECTION.invoke("${name}")`, response ?? thrown, thrown);
  const lines = [
    dump,
    `CONNECTION_NAME: ${name}`,
    `Connection missing: no`,
    `Request: ${request.method || "GET"} ${safeRequestUrl(request.url)}`,
    zohoStatus != null && zohoStatus !== "" ? `Zoho status: ${String(zohoStatus)}` : "",
    zohoCode != null && zohoCode !== "" ? `Zoho code: ${String(zohoCode)}` : "",
    httpCode ? `HTTP: ${httpCode}` : "",
  ].filter(Boolean);
  return Object.assign(new Error(lines.join("\n")), {
    status: httpCode || 502,
    zoho: response ?? thrown,
    connection: name,
    connectionMissing: false,
  });
}

function pagesProxyEligible(request: ConnectionRequest, microsoftUrl: boolean): boolean {
  if (microsoftUrl || request.files || !/zohoapis\./i.test(request.url)) return false;
  if (!pagesApiBase()) return false;
  /** Browser fetch to zoho-helper from a Zoho iframe is blocked (CORS / Private Network). */
  if (inCrmWidgetFrame()) return false;
  if (skipZdbConnection()) return true;
  if (!inCrmWidgetFrame()) return true;
  const invoke = getSdk()?.CRM?.CONNECTION?.invoke;
  return typeof invoke !== "function" && !getCrmEventTrigger();
}

/** Zoho CRM external widget: CRM APIs via ZOHO.CRM.HTTP (Zoho servers), not iframe fetch to helper. */
function isParentWindowBridgeError(err: unknown): boolean {
  const msg = err instanceof Error ? err.message : String(err || "");
  return /Parentwindow reference not found/i.test(msg);
}

async function invokeCrmViaSdkHttp(request: ConnectionRequest): Promise<unknown> {
  if (inCrmWidgetFrame()) {
    await waitForZohoConnectionReady();
  } else {
    await initZohoWidget();
  }
  const method = String(request.method || "GET").toUpperCase();
  const http = getSdk()?.CRM?.HTTP;
  if (!http) {
    throw Object.assign(new Error("ZOHO.CRM.HTTP is not available. Open this app in a Zoho CRM web tab."), {
      status: 502,
    });
  }
  const url = request.url;
  const payload =
    pagesProxyJson(request) ??
    (typeof request.parameters === "object" && request.parameters && !Array.isArray(request.parameters)
      ? (request.parameters as Record<string, unknown>)
      : undefined);
  const headers = request.headers && Object.keys(request.headers).length ? request.headers : undefined;
  const body =
    request.jsonBody ??
    (request.rawBody != null && request.rawBody !== "" ? request.rawBody : undefined);
  const call = async (fn: unknown, label: string) => {
    if (typeof fn !== "function") throw new Error(`ZOHO.CRM.HTTP.${label} is not available.`);
    const data: Record<string, unknown> = { url };
    if (headers) data.headers = headers;
    if (method === "GET" || method === "HEAD" || method === "DELETE") {
      if (payload && !url.includes("?")) data.params = payload;
    } else if (body != null) {
      data.body = body;
    } else if (payload) {
      data.body = payload;
      data.params = payload;
    }
    return await (fn as (data: Record<string, unknown>) => Promise<unknown>)(data);
  };
  try {
    if (method === "GET") return await call(http.get, "get");
    if (method === "POST") return await call(http.post, "post");
    if (method === "PUT") return await call(http.put, "put");
    if (method === "PATCH") return await call(http.patch, "patch");
    throw new Error(`ZOHO.CRM.HTTP does not support ${method}.`);
  } catch (err) {
    if (isGraphHopTimeout(err)) throw err;
  if (isParentWindowBridgeError(err)) {
    throw Object.assign(
      new Error(
        "Zoho CRM bridge is not ready. Close Widget Testing and reopen the web tab, then Refresh.",
      ),
      { status: 502, connection: "crm-http", graphSetup: false },
    );
  }
    throw Object.assign(err instanceof Error ? err : new Error(String(err)), {
      status: asRecord(err)?.status || 502,
      connection: "crm-http",
    });
  }
}

function pagesProxyJson(request: ConnectionRequest): Record<string, unknown> | undefined {
  if (request.jsonBody != null) {
    if (typeof request.jsonBody === "string") {
      try {
        return JSON.parse(request.jsonBody) as Record<string, unknown>;
      } catch {
        return undefined;
      }
    }
    if (typeof request.jsonBody === "object" && request.jsonBody) {
      return request.jsonBody as Record<string, unknown>;
    }
  }
  if (request.parameters != null) {
    if (typeof request.parameters === "string") {
      try {
        return JSON.parse(request.parameters) as Record<string, unknown>;
      } catch {
        return undefined;
      }
    }
    if (typeof request.parameters === "object") return request.parameters as Record<string, unknown>;
  }
  if (request.body != null && typeof request.body === "object" && !Array.isArray(request.body)) {
    return request.body as Record<string, unknown>;
  }
  return undefined;
}

function connectionEnvelope(ok: boolean, httpCode: number, data: unknown): Record<string, unknown> {
  const raw = typeof data === "string" ? data : data == null ? "" : JSON.stringify(data);
  return {
    status: ok ? "success" : "error",
    code: ok ? "SUCCESS" : "ERROR",
    details: {
      statusCode: httpCode,
      CODE: String(httpCode),
      statusMessage: raw,
      body: raw,
    },
  };
}

async function invokeViaPagesProxy(name: string, request: ConnectionRequest): Promise<unknown> {
  const base = pagesApiBase().replace(/\/+$/, "");
  const json = pagesProxyJson(request);
  const body: Record<string, unknown> = {
    url: request.url,
    method: request.method || "GET",
  };
  if (request.headers && Object.keys(request.headers).length) body.headers = request.headers;
  if (json) body.json = json;
  else if (request.rawBody != null && request.rawBody !== "") body.rawBody = request.rawBody;
  console.log("Pages CRM proxy", name, redactInvokePayload(body));
  const res = await fetch(`${base}/crm`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  const envelope = (await res.json().catch(() => ({}))) as {
    ok?: boolean;
    status?: number;
    data?: unknown;
    error?: string;
  };
  if (!res.ok) {
    throw Object.assign(new Error(envelope.error || `Pages CRM proxy failed (${res.status})`), {
      status: res.status,
      connection: name,
    });
  }
  return connectionEnvelope(Boolean(envelope.ok), Number(envelope.status || res.status || 200), envelope.data);
}

function zohoRestPartsFromRequest(request: ConnectionRequest): {
  path: string;
  method: string;
  query?: Record<string, string>;
  jsonBody?: Record<string, unknown>;
} | null {
  let parsed: URL;
  try {
    parsed = new URL(request.url);
  } catch {
    return null;
  }
  if (!/zohoapis\.com$/i.test(parsed.hostname)) return null;
  const method = String(request.method || request.type || "GET").toUpperCase();
  const query: Record<string, string> = {};
  parsed.searchParams.forEach((value, key) => {
    query[key] = value;
  });
  let jsonBody: Record<string, unknown> | undefined;
  if (request.jsonBody && typeof request.jsonBody === "object") {
    jsonBody = request.jsonBody;
  } else if (typeof request.jsonBody === "string" && request.jsonBody.trim()) {
    try {
      const parsedBody = JSON.parse(request.jsonBody) as unknown;
      if (parsedBody && typeof parsedBody === "object" && !Array.isArray(parsedBody)) {
        jsonBody = parsedBody as Record<string, unknown>;
      }
    } catch {
      /* query/body below */
    }
  }
  const params =
    request.parameters && typeof request.parameters === "object" && !Array.isArray(request.parameters)
      ? (request.parameters as Record<string, unknown>)
      : null;
  if (params) {
    const asQuery = method === "GET" || method === "HEAD" || method === "DELETE";
    if (asQuery) {
      for (const [key, value] of Object.entries(params)) {
        if (value == null || value === "") continue;
        query[key] = typeof value === "string" ? value : String(value);
      }
    } else if (!jsonBody) {
      jsonBody = { ...params };
    }
  }
  if (
    !jsonBody &&
    request.body &&
    typeof request.body === "object" &&
    !Array.isArray(request.body) &&
    method !== "GET" &&
    method !== "HEAD"
  ) {
    jsonBody = request.body as Record<string, unknown>;
  }
  return {
    path: parsed.pathname,
    method,
    query: Object.keys(query).length ? query : undefined,
    jsonBody,
  };
}

export async function invokeConnection(name: string, request: ConnectionRequest): Promise<unknown> {
  const microsoftUrl = /graph\.microsoft\.com|login\.microsoftonline\.com/i.test(request.url);
  if (microsoftUrl && skipZdbConnection()) {
    throw Object.assign(
      new Error(
        graphProxyFunctionName()
          ? `Microsoft Graph must use CRM function ${graphProxyFunctionName()}, not zdbconnection.`
          : EXTERNAL_GRAPH_SETUP_BANNER,
      ),
      { graphSetup: true },
    );
  }
  if (!microsoftUrl && /zohoapis\./i.test(request.url) && /msgraph/i.test(name)) {
    throw new Error('Do not use msgraph for Zoho CRM data. Deals search uses CONNECTION.invoke("zdbconnection").');
  }

  const helperEndpoint = request.url;
  const httpMethod = request.method || "GET";
  const payload: Record<string, unknown> = {
    url: helperEndpoint,
    method: httpMethod,
  };
  if (request.type) payload.type = request.type;
  if (request.param_type != null) payload.param_type = request.param_type;
  if (request.detailed != null) payload.detailed = request.detailed;
  if (request.headers && Object.keys(request.headers).length) payload.headers = request.headers;
  if (request.jsonBody) {
    payload.parameters = request.jsonBody;
  } else if (typeof request.parameters === "string") {
    payload.parameters = request.parameters;
  } else {
    const mergedParams: Record<string, unknown> = { ...(request.parameters || {}) };
    if (request.body != null && typeof request.body === "object" && request.body && !Array.isArray(request.body)) {
      Object.assign(mergedParams, request.body as Record<string, unknown>);
    }
    if (httpMethod === "GET") delete mergedParams.data;
    if (Object.keys(mergedParams).length) payload.parameters = mergedParams;
  }
  if (request.rawBody != null && request.rawBody !== "") {
    payload.body = request.rawBody;
  }
  if (request.files) {
    payload.files = request.files;
  }
  if (request.include_authorization === false) {
    payload.include_authorization = false;
  }
  if (request.userAccess === false) {
    payload.user_access = false;
    payload.userAccess = false;
  }

  const hopLabel = `CONNECTION.invoke("${name}") ${payload.method} ${safeRequestUrl(String(payload.url))}`;
  const timeoutMs = request.timeoutMs && request.timeoutMs > 0 ? request.timeoutMs : GRAPH_HOP_TIMEOUT_MS;

  let response: unknown;
  const pagesBearer = skipZdbConnection() && /zohoapis\./i.test(request.url) && !microsoftUrl && !request.files
    ? zohoRestPartsFromRequest(request)
    : null;
  if (pagesBearer) {
    if (!quietOAuthLogs()) {
      console.log("[zoho] CRM via published Zoho access token", pagesBearer.method, pagesBearer.path);
    }
    return zohoRestWithBearer(pagesBearer.path, {
      method: pagesBearer.method,
      query: pagesBearer.query,
      jsonBody: pagesBearer.jsonBody,
    });
  }
  if (pagesProxyEligible(request, microsoftUrl)) {
    response = await invokeViaPagesProxy(name, request);
  } else if (skipZdbConnection() && inCrmWidgetFrame() && /(?:zohoapis\.|accounts\.zoho\.)/i.test(request.url)) {
    response = await invokeCrmViaSdkHttp(request);
  } else if (skipZdbConnection()) {
    throw new Error(
      [
        "External hosting cannot use CONNECTION.invoke(zdbconnection).",
        `Open this widget in a Zoho CRM web tab so ZOHO.CRM.HTTP can run (GitHub Pages does not use zoho-helper).`,
        `Request: ${request.method || "GET"} ${safeRequestUrl(request.url)}`,
      ].join("\n"),
    );
  } else {
    if (inCrmWidgetFrame()) {
      await waitForZohoConnectionReady();
    }
    await initZohoWidget();
    const invoke = getSdk()?.CRM?.CONNECTION?.invoke;
    const canSendFiles = Boolean(request.files && getCrmEventTrigger());
    if (!invoke && !canSendFiles) {
      throw new Error(
        [
          `Zoho CONNECTION API is not available.`,
          `CONNECTION_NAME: ${name}`,
          `Request: ${request.method || "GET"} ${safeRequestUrl(request.url)}`,
          `Open this app in a Zoho CRM external widget web tab (SDK bridge — no zoho-helper).`,
          /msgraph/i.test(name)
            ? graphInboxSetupBanner()
            : `Create connection link name exactly ${name}.`,
        ].join("\n"),
      );
    }

    console.log("CONNECTION.invoke", name, redactInvokePayload(payload));

    try {
      const invokePromise = Promise.resolve(dispatchConnectionInvoke(name, payload, invoke));
      response = microsoftUrl
        ? await withGraphHopTimeout(invokePromise, hopLabel)
        : await withInvokeTimeout(invokePromise, hopLabel, timeoutMs);
    } catch (thrown) {
      if (isGraphHopTimeout(thrown)) throw thrown;
      const failure = invokeFailure(name, request, asRecord(thrown), thrown);
      if (microsoftUrl && isMicrosoftHostBlocked(failure)) throw hostAllowError(failure);
      throw failure;
    }
  }

  const root = asRecord(response) || {};
  const statusText = String(root.status ?? "").toLowerCase();
  if (root.status === "error" || root.error || root.status === false || statusText === "false") {
    const errorDetails = asRecord(root.details) || asRecord(root.Details) || {};
    const errorHttp = Number(errorDetails.CODE ?? errorDetails.code ?? errorDetails.statusCode ?? 0);
    if (/blob\.core\.windows\.net/i.test(request.url) && (errorHttp === 201 || errorHttp === 200)) {
      return invokeBody(root) ?? errorDetails ?? response;
    }
    const emptySearch =
      !microsoftUrl &&
      (errorHttp === 204 || /NO_CONTENT|no data|no records|204/i.test(`${zohoCodeOf(root)} ${zohoMessageOf(root)}`));
    if (emptySearch) return { data: [] };
    if (/blob\.core\.windows\.net/i.test(request.url) && (errorHttp === 403 || azureAuthFailedFromBody(errorHttp, compactJson(response)))) {
      throw Object.assign(new Error(AZURE_PUT_AUTH_ERROR), {
        status: errorHttp || 403,
        azureHelper: true,
        azureAuthFailed: true,
        azureBlobPut: true,
        zoho: response,
        connection: name,
      });
    }
    const failure = invokeFailure(name, request, response);
    if (microsoftUrl && isMicrosoftHostBlocked(failure)) throw hostAllowError(failure);
    throw failure;
  }

  const details = asRecord(root.details) || asRecord(root.Details) || {};
  const httpCode = Number(details.CODE ?? details.code ?? details.statusCode ?? 0);
  const body = invokeBody(root);
  const azureUrl = /blob\.core\.windows\.net/i.test(request.url);
  const crmFilesGet = /\/crm\/v3\/files/i.test(request.url);
  const workdriveBinaryHop =
    /workdrive\/api\/v1\/download/i.test(request.url) ||
    /download-accl\.zoho\.com/i.test(request.url) ||
    /files-accl\.zohoexternal\.com/i.test(request.url);
  const workdriveDownload = workdriveBinaryHop;
  const workdriveApi = /workdrive\/api\/v1\//i.test(request.url);
  const crmFunctionExecute = /\/crm\/v\d+\/functions\/[^/]+\/actions\/execute/i.test(request.url);
  const crmUrl =
    /zohoapis\./i.test(request.url) && !microsoftUrl && !crmFilesGet && !workdriveApi && !crmFunctionExecute;

  if (crmFunctionExecute) {
    const fnBody = asRecord(body);
    if (fnBody?.details || fnBody?.code) return fnBody;
    const fnRoot = asRecord(root);
    if (fnRoot?.details || fnRoot?.code) return fnRoot;
    return body ?? details ?? response;
  }

  if (azureUrl && (httpCode === 403 || azureAuthFailedFromBody(httpCode, compactJson(body ?? root)))) {
    throw Object.assign(new Error(AZURE_PUT_AUTH_ERROR), {
      status: httpCode || 403,
      azureHelper: true,
      azureAuthFailed: true,
      azureBlobPut: true,
      zoho: response,
      connection: name,
    });
  }

  if (azureUrl && (httpCode === 201 || httpCode === 200)) return body ?? details ?? response;
  if (workdriveDownload) {
    if (request.binaryResponse) return response;
    const eml = extractEmlPayload(body) || extractEmlPayload(details) || extractEmlPayload(response);
    if (eml) return eml;
    return typeof body === "string" ? body : details ?? response;
  }
  if (httpCode === 204) return crmUrl ? { data: [] } : null;
  if (httpCode >= 400) {
    if (azureUrl && (httpCode === 403 || azureAuthFailedFromBody(httpCode, compactJson(body ?? response)))) {
      throw Object.assign(new Error(AZURE_PUT_AUTH_ERROR), {
        status: httpCode,
        azureHelper: true,
        azureAuthFailed: true,
        azureBlobPut: true,
        zoho: response,
        connection: name,
      });
    }
    const err = asRecord(asRecord(body)?.error) || asRecord(body);
    const message = String(err?.message || err?.error_description || `Request failed (${httpCode})`);
    throw Object.assign(new Error(
      [
        message,
        `CONNECTION_NAME: ${name}`,
        `Connection missing: no`,
        `Request: ${payload.method} ${safeRequestUrl(String(payload.url))}`,
        `HTTP: ${httpCode}`,
        `Zoho response: ${compactJson(response)}`,
      ].join("\n"),
    ), { status: httpCode, graph: err || body, zoho: response, connection: name, connectionMissing: false });
  }

  const bodyRec = asRecord(body);
  if (bodyRec && typeof bodyRec.error === "string") {
    const message = String(bodyRec.error_description || bodyRec.error);
    throw Object.assign(new Error(
      [
        message,
        `CONNECTION_NAME: ${name}`,
        `Connection missing: no`,
        `Request: ${payload.method} ${safeRequestUrl(String(payload.url))}`,
        httpCode ? `HTTP: ${httpCode}` : "",
        `Zoho response: ${compactJson(response)}`,
      ].filter(Boolean).join("\n"),
    ), { status: httpCode || 400, graph: bodyRec, zoho: response, connection: name, connectionMissing: false });
  }

  const wrappedError = asRecord(bodyRec?.error);
  if (wrappedError) {
    const message = String(wrappedError.message || wrappedError.code || "Request failed");
    throw Object.assign(new Error(
      [
        message,
        `CONNECTION_NAME: ${name}`,
        `Connection missing: no`,
        `Request: ${payload.method} ${safeRequestUrl(String(payload.url))}`,
        `Zoho response: ${compactJson(response)}`,
      ].join("\n"),
    ), { status: httpCode || 502, graph: wrappedError, zoho: response, connection: name, connectionMissing: false });
  }

  if (crmUrl) {
    const dealRecords = extractDealRecords(body);
    if (dealRecords.length) return { data: dealRecords };
    const rootRecords = extractDealRecords(root);
    if (rootRecords.length) return { data: rootRecords };
    if (Array.isArray(asRecord(body)?.users) || Array.isArray(body)) return body;
    if (Array.isArray(root.users)) return root;
    if (Array.isArray(asRecord(details)?.users)) return details;
  }
  if (body && typeof body === "object") return body;
  if (root.code === "SUCCESS" || String(root.status).toLowerCase() === "success") {
    return body === "" ? null : body ?? details;
  }
  return body ?? details ?? response;
}

/** WorkDrive metadata/download/ranges use `zworkdrive`, not CRM `zdbconnection`. */
export async function invokeWorkdriveConnection(request: ConnectionRequest): Promise<unknown> {
  return invokeConnection(workdriveConnectionName(), request);
}

function parseRoleName(raw: Record<string, unknown>): string {
  const role = raw.role ?? raw.Role;
  if (typeof role === "string") return role.trim();
  const rec = asRecord(role);
  if (!rec) return "";
  return String(rec.name || rec.Name || rec.display_label || rec.displayLabel || "").trim();
}

function looksLikeEmail(value: string): boolean {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value);
}

function collectAliasEmails(raw: Record<string, unknown>, primary: string): string[] {
  const extras: string[] = [];
  const add = (value: unknown) => {
    if (typeof value === "string") {
      for (const part of value.split(/[,;]/)) {
        const email = part.trim();
        if (looksLikeEmail(email)) extras.push(email);
      }
      return;
    }
    if (Array.isArray(value)) {
      for (const item of value) add(item);
      return;
    }
    const rec = asRecord(value);
    if (rec) add(rec.email ?? rec.address ?? rec.mail ?? rec.Email);
  };
  add(raw.alias);
  add(raw.Alias);
  add(raw.aliases);
  add(raw.email_ids);
  add(raw.Email_Ids);
  add(raw.other_email);
  add(raw.secondary_email);
  const primaryKey = primary.trim().toLowerCase();
  return [...new Set(extras.map((item) => item.trim().toLowerCase()).filter((item) => item && item !== primaryKey))];
}

function parseCrmUserRow(item: unknown): CrmDirectoryUser | null {
  const raw = asRecord(item);
  if (!raw) return null;
  const email = String(raw.email || raw.email_id || raw.Email || "").trim();
  if (!email) return null;
  const first = String(raw.first_name || raw.First_Name || "");
  const last = String(raw.last_name || raw.Last_Name || "");
  const name = String(
    raw.full_name ||
      raw.fullName ||
      raw.Full_Name ||
      `${first} ${last}`.trim() ||
      raw.name ||
      raw.Name ||
      "",
  ).trim();
  const status = String(raw.status || raw.Status || "").trim();
  const role = parseRoleName(
    raw.role != null || raw.Role != null
      ? raw
      : { ...raw, role: raw["role.name"] ?? raw["Role.name"] },
  );
  const aliases = collectAliasEmails(raw, email);
  return { email, name: name || email, status, role, ...(aliases.length ? { aliases } : {}) };
}

function extractCrmUsers(result: unknown): CrmDirectoryUser[] {
  const root = asRecord(result);
  const nested = asRecord(root?.users);
  const list = Array.isArray(root?.users)
    ? root.users
    : Array.isArray(nested?.users)
      ? nested.users
      : Array.isArray(root?.data)
        ? root.data
        : Array.isArray(result)
          ? result
          : [];
  const seen = new Set<string>();
  const users: CrmDirectoryUser[] = [];
  for (const item of list) {
    const user = parseCrmUserRow(item);
    if (!user) continue;
    const key = user.email.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    users.push(user);
  }
  return users;
}

function usersHaveMore(result: unknown): boolean {
  const root = asRecord(result);
  const info = asRecord(root?.info) || asRecord(root?.Info);
  if (!info) return false;
  return info.more_records === true || String(info.more_records).toLowerCase() === "true";
}

async function zohoRestWithBearer(
  path: string,
  options: { method?: string; query?: Record<string, string>; jsonBody?: Record<string, unknown> },
): Promise<unknown> {
  const { token, api } = await getZohoBearerToken();
  const query = options.query ? `?${new URLSearchParams(options.query).toString()}` : "";
  const url = `${api}${path}${query}`;
  const method = String(options.method || "GET").toUpperCase();
  const headers: Record<string, string> = { Authorization: `Zoho-oauthtoken ${token}` };
  if (options.jsonBody) headers["Content-Type"] = "application/json";
  try {
    const res = await withInvokeTimeout(
      fetch(url, {
        method,
        headers,
        body: options.jsonBody ? JSON.stringify(options.jsonBody) : undefined,
      }),
      `Zoho REST ${method} ${path}`,
      GRAPH_HOP_TIMEOUT_MS,
    );
    if (res.status === 204) return { data: [] };
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      const zohoMessage = zohoMessageOf(asRecord(data) || {}) || `Zoho API ${path} failed (${res.status})`;
      throw Object.assign(new Error(zohoMessage), { status: res.status, zoho: data });
    }
    return data;
  } catch (err) {
    if (!isBrowserBlocked(err)) throw err;
    if (!getSdk()?.CRM?.HTTP) {
      throw Object.assign(
        new Error("Zoho CRM API call from this page was blocked before the published Zoho access token could be used."),
        { status: 0 },
      );
    }
    console.warn("Browser Zoho REST blocked; trying ZOHO.CRM.HTTP", path);
  }
  const httpResult = await invokeCrmViaSdkHttp({
    url,
    method,
    jsonBody: options.jsonBody,
    headers,
  });
  return crmHttpJson(httpResult);
}

function crmHttpJson(result: unknown): unknown {
  const root = asRecord(result);
  if (!root) return result;
  if (root.data || root.users || root.info) return root;
  const body = invokeBody(root);
  if (body && typeof body === "object") return body;
  return result;
}

function fetchCrmUsersFromPagesBootstrap(): CrmDirectoryUser[] {
  if (!skipZdbConnection()) return [];
  const rows = readPagesCrmUsersBootstrap();
  if (!rows.length) return [];
  if (!quietOAuthLogs()) console.log("[zoho] CRM users from Pages publish bootstrap", rows.length);
  return rows.map((row) => ({
    email: row.email,
    name: row.name || row.email,
    status: row.status,
    role: row.role,
  }));
}

/** refresh_token → Zoho-oauthtoken → CRM REST (no zdbconnection). */
async function fetchCrmUsersViaZohoBearerCoql(): Promise<CrmDirectoryUser[]> {
  const select_query =
    "select id, email, full_name, status, role.name from users where status='active' limit 200";
  for (const version of ["v2", "v5", "v6"] as const) {
    try {
      const result = await zohoRestWithBearer(`/crm/${version}/coql`, {
        method: "POST",
        jsonBody: { select_query },
      });
      const users = extractCrmUsers(result);
      if (users.length) {
        console.log("[zoho] CRM users via bearer COQL", version, users.length);
        return users;
      }
    } catch (error) {
      console.warn(`Bearer COQL users failed (${version})`, error);
    }
  }
  return [];
}

/** refresh_token → Zoho-oauthtoken → GET /crm/v2/users (no zdbconnection). */
async function fetchCrmUsersViaZohoBearer(): Promise<CrmDirectoryUser[]> {
  const collected: CrmDirectoryUser[] = [];
  for (let page = 1; page <= 10; page++) {
    const query = {
      type: "ActiveUsers",
      page: String(page),
      per_page: "200",
      $fields: "id,full_name,email,status,role,alias",
    };
    const result = await zohoRestWithBearer("/crm/v2/users", { query });
    const pageUsers = extractCrmUsers(result);
    collected.push(...pageUsers);
    if (!usersHaveMore(result) || !pageUsers.length) break;
  }
  if (collected.length) {
    console.log("[zoho] CRM users via bearer REST", collected.length);
  }
  return collected;
}

/** Active users with role via COQL (roles included when REST $fields is blocked). */
async function fetchCrmUsersViaCoql(): Promise<CrmDirectoryUser[]> {
  const select_query =
    "select id, email, full_name, status, role.name from users where status='active' limit 200";
  const collected: CrmDirectoryUser[] = [];
  const seen = new Set<string>();
  for (const version of ["v5", "v2", "v6"] as const) {
    try {
      const result = await invokeConnection(zohoConnectionName(), {
        url: `${zohoApiBase()}/crm/${version}/coql`,
        method: "POST",
        jsonBody: { select_query },
        parameters: { select_query },
      });
      for (const user of extractCrmUsers(result)) {
        const key = user.email.toLowerCase();
        if (seen.has(key)) continue;
        seen.add(key);
        collected.push(user);
      }
      if (collected.length) return collected;
    } catch (error) {
      console.warn(`COQL users failed (${version})`, error);
    }
  }
  return collected;
}

/** Zoho CRM Users only. Never Microsoft Graph. */
async function fetchCrmUsersViaConnection(usersPath: "/crm/v2/users" | "/crm/v3/users"): Promise<CrmDirectoryUser[]> {
  const collected: CrmDirectoryUser[] = [];
  for (let page = 1; page <= 10; page++) {
    const parameters: Record<string, string> = {
      type: "ActiveUsers",
      page: String(page),
      per_page: "200",
      $fields: "id,full_name,email,status,role,alias,Signature,Calendly",
    };
    const query = new URLSearchParams(parameters).toString();
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}${usersPath}?${query}`,
      method: "GET",
      parameters,
    });
    const pageUsers = extractCrmUsers(result);
    collected.push(...pageUsers);
    if (!usersHaveMore(result) || !pageUsers.length) break;
  }
  return collected;
}

async function fetchCrmUsersViaSdk(): Promise<CrmDirectoryUser[]> {
  await initZohoWidget();
  const getAll = getSdk()?.CRM?.API?.getAllUsers;
  if (!getAll) return [];
  const result = await getAll({ Type: "ActiveUsers" });
  return extractCrmUsers(result);
}

/** Dropdown needs CRM role names; SDK getAllUsers often returns users with blank role. */
function crmUsersIncludeRoles(users: CrmDirectoryUser[]): boolean {
  return users.some((user) => String(user.role || "").trim().length > 0);
}

/**
 * Active Zoho CRM users (full_name, email, role) via zdbconnection GET /crm/v2/users?type=ActiveUsers.
 * Fallback: v3, then ZOHO.CRM.API.getAllUsers({ Type: "ActiveUsers" }).
 */
export async function fetchCrmUsers(): Promise<CrmDirectoryUser[]> {
  try {
  const pagesUsers = fetchCrmUsersFromPagesBootstrap();
  if (pagesUsers.length && crmUsersIncludeRoles(pagesUsers)) {
    markCrmUsersBootstrapDone();
    return pagesUsers;
  }
  /** COQL / Users GET include role; SDK getAllUsers often omits role (→ empty dropdown). */
  const bearerFirst: Array<() => Promise<CrmDirectoryUser[]>> = [
    async () => fetchCrmUsersFromPagesBootstrap(),
    () => fetchCrmUsersViaZohoBearerCoql(),
    () => fetchCrmUsersViaZohoBearer(),
  ];
  const attempts: Array<() => Promise<CrmDirectoryUser[]>> = skipZdbConnection()
    ? [
        ...bearerFirst,
        () => fetchCrmUsersViaCoql(),
        () => fetchCrmUsersViaConnection("/crm/v2/users"),
        () => fetchCrmUsersViaConnection("/crm/v3/users"),
        () => fetchCrmUsersViaSdk(),
      ]
    : [
        () => fetchCrmUsersViaCoql(),
        () => fetchCrmUsersViaConnection("/crm/v2/users"),
        () => fetchCrmUsersViaConnection("/crm/v3/users"),
        () => fetchCrmUsersViaSdk(),
      ];
  let fallback: CrmDirectoryUser[] = [];
  for (const attempt of attempts) {
    try {
      const users = await attempt();
      if (!users.length) continue;
      if (crmUsersIncludeRoles(users)) return users;
      if (!fallback.length) fallback = users;
    } catch (error) {
      console.warn("Zoho CRM users lookup failed", error);
    }
  }
  return fallback;
  } finally {
    markCrmUsersBootstrapDone();
  }
}

export type CrmUserSignatureRecord = {
  id?: string;
  email: string;
  name: string;
  signature: string;
};

const userSignatureCache = new Map<string, { value: CrmUserSignatureRecord; at: number }>();
const USER_SIGNATURE_CACHE_MS = 5 * 60 * 1000;

function readUserSignatureField(raw: Record<string, unknown> | null): string {
  if (!raw) return "";
  const value = raw.Signature ?? raw.signature ?? raw.SIGNATURE;
  if (value == null) return "";
  if (typeof value === "string" || typeof value === "number") return String(value);
  const rec = asRecord(value);
  if (!rec) return "";
  return String(rec.value ?? rec.Value ?? rec.content ?? rec.Content ?? "").trim();
}

function recordToSignature(item: unknown): CrmUserSignatureRecord | null {
  const raw = asRecord(item);
  if (!raw) return null;
  const email = String(raw.email || raw.email_id || raw.Email || "").trim();
  const first = String(raw.first_name || raw.First_Name || "");
  const last = String(raw.last_name || raw.Last_Name || "");
  const name = String(
    raw.full_name || raw.fullName || raw.Full_Name || `${first} ${last}`.trim() || raw.name || raw.Name || "",
  ).trim();
  const id = String(raw.id || raw.Id || raw.ID || "").trim();
  return {
    id: id || undefined,
    email,
    name: name || email,
    signature: readUserSignatureField(raw),
  };
}

function extractUserSignatureRecords(result: unknown): CrmUserSignatureRecord[] {
  const root = asRecord(result);
  const nested = asRecord(root?.users);
  const list = Array.isArray(root?.users)
    ? root.users
    : Array.isArray(nested?.users)
      ? nested.users
      : Array.isArray(root?.data)
        ? root.data
        : Array.isArray(result)
          ? result
          : [];
  return list.map(recordToSignature).filter((row): row is CrmUserSignatureRecord => Boolean(row?.email));
}

async function searchCrmUserSignatureViaSdk(email: string): Promise<CrmUserSignatureRecord | null> {
  await initZohoWidget();
  const search = getSdk()?.CRM?.API?.searchRecord;
  if (!search) return null;
  for (const entity of ["users", "Users"]) {
    try {
      const result = await search({
        Entity: entity,
        Type: "criteria",
        Query: `(email:equals:${email})`,
      });
      const rows = extractUserSignatureRecords(result);
      const match = rows.find((row) => row.email.toLowerCase() === email) || rows[0];
      if (match) return match;
    } catch (error) {
      console.warn("CRM user Signature searchRecord failed", entity, error);
    }
  }
  return null;
}

async function fetchCrmUserById(id: string): Promise<CrmUserSignatureRecord | null> {
  const userId = String(id || "").trim();
  if (!userId) return null;
  for (const usersPath of [`/crm/v2/users/${encodeURIComponent(userId)}`, `/crm/v3/users/${encodeURIComponent(userId)}`] as const) {
    try {
      const result = await invokeConnection(zohoConnectionName(), {
        url: `${zohoApiBase()}${usersPath}`,
        method: "GET",
      });
      const rows = extractUserSignatureRecords(result);
      if (rows[0]) return rows[0];
    } catch (error) {
      console.warn("CRM user Signature get by id failed", usersPath, error);
    }
  }
  try {
    await initZohoWidget();
    const getUser = getSdk()?.CRM?.API?.getUser;
    if (getUser && (!skipZdbConnection() || inCrmWidgetFrame())) {
      const result = await getUser({ ID: userId });
      const rows = extractUserSignatureRecords(result);
      if (rows[0]) return rows[0];
    }
  } catch (error) {
    console.warn("CRM user Signature getUser failed", error);
  }
  return null;
}

async function findCrmUserSignatureViaUsersApi(email: string): Promise<CrmUserSignatureRecord | null> {
  for (const usersPath of ["/crm/v2/users", "/crm/v3/users"] as const) {
    try {
      for (let page = 1; page <= 10; page += 1) {
        const parameters: Record<string, string> = {
          type: "ActiveUsers",
          page: String(page),
          per_page: "200",
          $fields: "id,full_name,email,Signature,Calendly",
        };
        const result = await invokeConnection(zohoConnectionName(), {
          url: `${zohoApiBase()}${usersPath}?${new URLSearchParams(parameters).toString()}`,
          method: "GET",
          parameters,
        });
        const rows = extractUserSignatureRecords(result);
        const match = rows.find((row) => row.email.toLowerCase() === email);
        if (match) return match;
        if (!usersHaveMore(result) || !rows.length) break;
      }
    } catch (error) {
      console.warn("CRM user Signature users API failed", usersPath, error);
    }
  }
  return null;
}

/** CRM Users.Signature for the logged-in user id. Empty record if not found — never throws. */
export async function fetchCrmUserSignatureById(userId: string): Promise<CrmUserSignatureRecord> {
  const id = String(userId || "").trim();
  const empty: CrmUserSignatureRecord = { id, email: "", name: "", signature: "" };
  const cacheKey = `id:${id || "current"}`;
  const cached = userSignatureCache.get(cacheKey);
  if (cached && Date.now() - cached.at < USER_SIGNATURE_CACHE_MS) return cached.value;
  try {
    let found = id ? await fetchCrmUserById(id) : null;
    if (!found?.signature) {
      try {
        await initZohoWidget();
        const getUser = getSdk()?.CRM?.API?.getUser;
        const result = getUser ? await getUser({ Type: "CurrentUser" }) : null;
        const current = extractUserSignatureRecords(result)[0] || recordToSignature(pickUser(result));
        if (current) found = { ...(found || empty), ...current, id: current.id || found?.id || id };
        const currentId = found?.id || pickUser(result)?.id || "";
        if (currentId && !found?.signature) {
          const full = await fetchCrmUserById(currentId);
          if (full) found = { ...(found || empty), ...full };
        }
      } catch (error) {
        console.warn("CRM CurrentUser Signature lookup failed", error);
      }
    }
    const value = found || empty;
    userSignatureCache.set(cacheKey, { value, at: Date.now() });
    return value;
  } catch (error) {
    console.warn("CRM user Signature lookup by id failed", error);
    return empty;
  }
}

/** CRM Users.Signature for the Send-as email. Empty record if not found — never throws. */
export async function fetchCrmUserSignature(email: string): Promise<CrmUserSignatureRecord> {
  const wanted = String(email || "").trim().toLowerCase();
  const empty: CrmUserSignatureRecord = { email: wanted, name: "", signature: "" };
  if (!wanted.includes("@")) return empty;
  const cached = userSignatureCache.get(wanted);
  if (cached && Date.now() - cached.at < USER_SIGNATURE_CACHE_MS) return cached.value;
  try {
    let found = (await searchCrmUserSignatureViaSdk(wanted)) || (await findCrmUserSignatureViaUsersApi(wanted));
    if (found?.id) {
      const full = await fetchCrmUserById(found.id);
      if (full) found = { ...found, ...full, email: found.email || full.email };
    }
    const value = found || empty;
    userSignatureCache.set(wanted, { value, at: Date.now() });
    return value;
  } catch (error) {
    console.warn("CRM user Signature lookup failed", error);
    return empty;
  }
}

/** Walk Zoho wrappers: data[0].id, details.statusMessage.data, Details, body, output. */
export function extractDealId(value: unknown, depth = 0): string | null {
  if (value == null || depth > 8) return null;
  if (typeof value === "number" && Number.isFinite(value) && String(value).length >= 10) return String(value);
  if (typeof value === "string") {
    const trimmed = value.trim();
    if (/^\d{10,}$/.test(trimmed)) return trimmed;
    const parsed = parseMaybeJson(trimmed);
    return parsed === value ? null : extractDealId(parsed, depth + 1);
  }
  if (Array.isArray(value)) {
    for (const item of value) {
      const id = extractDealId(item, depth + 1);
      if (id) return id;
    }
    return null;
  }
  const root = asRecord(value);
  if (!root) return null;
  for (const key of ["id", "Id", "ID"]) {
    const raw = root[key];
    if (raw == null || raw === "") continue;
    if (typeof raw === "string" || typeof raw === "number") {
      const id = String(raw).trim();
      if (id) return id;
    }
  }
  for (const key of [
    "data",
    "Deals",
    "deals",
    "statusMessage",
    "statusInfo",
    "body",
    "details",
    "Details",
    "output",
    "record",
    "result",
    "Success",
  ]) {
    if (root[key] == null) continue;
    const id = extractDealId(root[key], depth + 1);
    if (id) return id;
  }
  return null;
}

function extractDealRecords(value: unknown, depth = 0): Record<string, unknown>[] {
  if (value == null || depth > 6) return [];
  if (typeof value === "string") return extractDealRecords(parseMaybeJson(value), depth + 1);
  if (Array.isArray(value)) {
    return value
      .map((item) => asRecord(item) || {})
      .filter((item) => item.id || item.Id || item.Deal_Name || item.deal_name || extractDealId(item));
  }
  const root = asRecord(value);
  if (!root) return [];
  for (const key of ["data", "Deals", "deals", "statusMessage", "statusInfo", "body", "details", "Details", "output"]) {
    if (root[key] == null) continue;
    const found = extractDealRecords(root[key], depth + 1);
    if (found.length) return found;
  }
  if (root.id || root.Id) return [root];
  const nestedId = extractDealId(root);
  if (nestedId) return [{ ...root, id: nestedId }];
  return [];
}

async function searchDealsViaSdk(options: { Type: string; Query: string }): Promise<Record<string, unknown>[]> {
  await initZohoWidget();
  const search = getSdk()?.CRM?.API?.searchRecord;
  if (!search) {
    throw new Error("ZOHO.CRM.API.searchRecord is not available. Open this widget inside Zoho CRM.");
  }
  const result = await search({
    Entity: "Deals",
    Type: options.Type,
    Query: options.Query,
  });
  const records = extractDealRecords(result);
  if (records.length) return records;
  const id = extractDealId(result);
  return id ? [{ id }] : [];
}

async function searchDealsViaConnection(options: { Type: string; Query: string }): Promise<Record<string, unknown>[]> {
  const parameters: Record<string, string> =
    options.Type === "word" ? { word: options.Query } : { criteria: options.Query };
  const result = await invokeConnection(zohoConnectionName(), {
    url: `${zohoApiBase()}/crm/v2/Deals/search`,
    method: "GET",
    parameters,
  });
  return extractDealRecords(result);
}

export async function searchDealsCoql(claimNumber: string): Promise<Record<string, unknown>[]> {
  const escaped = String(claimNumber || "").replace(/'/g, "''");
  if (!escaped) return [];
  const queries = [
    `select id, Deal_Name, Claim_Number, AI_Status_suggestion from Deals where Deal_Name = '${escaped}' or Deal_Name like '${escaped}%' or Deal_Name like '%${escaped}%' or Claim_Number = '${escaped}' limit 20`,
    `select id, Deal_Name, AI_Status_suggestion from Deals where Deal_Name = '${escaped}' or Deal_Name like '${escaped}%' or Deal_Name like '%${escaped}%' limit 20`,
  ];
  for (const select_query of queries) {
    for (const version of ["v2", "v6"] as const) {
      try {
        const result = await invokeConnection(zohoConnectionName(), {
          url: `${zohoApiBase()}/crm/${version}/coql`,
          method: "POST",
          parameters: { select_query },
        });
        const records = extractDealRecords(result);
        if (records.length) return records;
        const id = extractDealId(result);
        if (id) return [{ id }];
      } catch (error) {
        console.warn("COQL Deals search failed", version, error);
      }
    }
  }
  return [];
}

export async function searchDeals(options: { Type: string; Query: string }): Promise<Record<string, unknown>[]> {
  if (!skipZdbConnection() || inCrmWidgetFrame()) {
    try {
      return await searchDealsViaSdk(options);
    } catch (error) {
      console.warn("ZOHO.CRM.API.searchRecord failed; trying CRM REST Deals/search", options, error);
    }
  }
  try {
    return await searchDealsViaConnection(options);
  } catch (error) {
    const rec = asRecord(error);
    const blob = `${error instanceof Error ? error.message : ""} ${rec?.status || ""}`.toLowerCase();
    if (rec?.status === 204 || /no content|no data|no records|204/.test(blob)) return [];
    throw error;
  }
}

const DEAL_AI_STATUS_FIELDS = "AI_Status_suggestion,Deal_Name,Claim_Number,claim_number";
const DEAL_STAGE_FIELDS =
  "id,Claim_Stage,new_situational_status,new_situational_status_code,claim_situational_status_code,claim_situational_status_code_definition,Claim_Sit_Status,Confidence,Deal_Name,carrier_claim_number";

const SEND_EMAIL_DEAL_FIELDS =
  "id,Deal_Name,Claim_Stage,Owner,Account_Name,Carrier,Carrier_Name,CrrName,claim_total_open_amount_in_usd,Amount,Open_Amount,Open_Amount_USD,Closing_Date,Created_Time,Claim_Date,WD_File_ID";

/** Deal fields used by Send Email (carrier, stage, owner, amounts). */
export async function getDealForSendEmail(id: string): Promise<Record<string, unknown> | null> {
  const recordId = String(id || "").trim();
  if (!recordId) return null;
  await initZohoWidget();
  const getRecord = getSdk()?.CRM?.API?.getRecord;
  if (getRecord && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await getRecord({ Entity: "Deals", RecordID: recordId });
      const records = extractDealRecords(result);
      if (records.length) return records[0];
    } catch (error) {
      console.warn("getRecord Deals (send email) failed; trying connection", error);
    }
  }
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/Deals/${encodeURIComponent(recordId)}?fields=${SEND_EMAIL_DEAL_FIELDS}`,
      method: "GET",
      parameters: { fields: SEND_EMAIL_DEAL_FIELDS },
    });
    const records = extractDealRecords(result);
    if (records.length) return records[0];
  } catch (error) {
    console.warn("Deals/{id} send-email fields failed", error);
  }
  const escaped = recordId.replace(/'/g, "''");
  const select_query = `select ${SEND_EMAIL_DEAL_FIELDS.replace(/\s/g, "")} from Deals where id = '${escaped}' limit 1`;
  for (const version of ["v2", "v6"] as const) {
    try {
      const result = await invokeConnection(zohoConnectionName(), {
        url: `${zohoApiBase()}/crm/${version}/coql`,
        method: "POST",
        parameters: { select_query },
      });
      const records = extractDealRecords(result);
      if (records.length) return records[0];
    } catch (error) {
      console.warn("COQL send-email deal failed", version, error);
    }
  }
  return getDeal(recordId);
}

export async function searchCarriers(options: { Type: string; Query: string }): Promise<Record<string, unknown>[]> {
  await initZohoWidget();
  const search = getSdk()?.CRM?.API?.searchRecord;
  for (const entity of CARRIER_MODULE_NAMES) {
    if (search && (!skipZdbConnection() || inCrmWidgetFrame())) {
      try {
        const result = await search({ Entity: entity, Type: options.Type, Query: options.Query });
        const records = extractCrmRecords(result);
        if (records.length) return records;
      } catch (error) {
        console.warn("Carrier searchRecord failed", entity, options, error);
      }
    }
    try {
      const parameters: Record<string, string> =
        options.Type === "word" ? { word: options.Query } : { criteria: options.Query };
      const result = await invokeConnection(zohoConnectionName(), {
        url: `${zohoApiBase()}/crm/v2/${encodeURIComponent(entity)}/search`,
        method: "GET",
        parameters,
      });
      const records = extractCrmRecords(result);
      if (records.length) return records;
    } catch (error) {
      console.warn("Carriers search connection failed", entity, options, error);
    }
  }
  return [];
}

export async function searchAccounts(options: { Type: string; Query: string }): Promise<Record<string, unknown>[]> {
  await initZohoWidget();
  const search = getSdk()?.CRM?.API?.searchRecord;
  if (search && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await search({ Entity: "Accounts", Type: options.Type, Query: options.Query });
      const records = extractCrmRecords(result);
      if (records.length) return records;
    } catch (error) {
      console.warn("Accounts searchRecord failed", options, error);
    }
  }
  try {
    const parameters: Record<string, string> =
      options.Type === "word" ? { word: options.Query } : { criteria: options.Query };
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/Accounts/search`,
      method: "GET",
      parameters,
    });
    return extractCrmRecords(result);
  } catch (error) {
    console.warn("Accounts search connection failed", options, error);
    return [];
  }
}

export async function searchContacts(options: { Type: string; Query: string }): Promise<Record<string, unknown>[]> {
  await initZohoWidget();
  const search = getSdk()?.CRM?.API?.searchRecord;
  if (search && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await search({ Entity: "Contacts", Type: options.Type, Query: options.Query });
      const records = extractCrmRecords(result);
      if (records.length) return records;
    } catch (error) {
      console.warn("Contacts searchRecord failed", options, error);
    }
  }
  try {
    const parameters: Record<string, string> =
      options.Type === "word" ? { word: options.Query } : { criteria: options.Query };
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/Contacts/search`,
      method: "GET",
      parameters,
    });
    return extractCrmRecords(result);
  } catch (error) {
    console.warn("Contacts search connection failed", options, error);
    return [];
  }
}

/** Fetch one Deal by id. Prefer SDK getRecord; else zdbconnection GET /crm/v2/Deals/{id}. */
export async function getDeal(id: string): Promise<Record<string, unknown> | null> {
  const recordId = String(id || "").trim();
  if (!recordId) return null;
  await initZohoWidget();
  const getRecord = getSdk()?.CRM?.API?.getRecord;
  if (getRecord && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await getRecord({ Entity: "Deals", RecordID: recordId });
      const records = extractDealRecords(result);
      if (records.length) return records[0];
    } catch (error) {
      console.warn("ZOHO.CRM.API.getRecord failed; trying zdbconnection Deals/{id}", error);
    }
  }
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/Deals/${encodeURIComponent(recordId)}?fields=${DEAL_AI_STATUS_FIELDS}`,
      method: "GET",
      parameters: { fields: DEAL_AI_STATUS_FIELDS },
    });
    const records = extractDealRecords(result);
    return records[0] || null;
  } catch (error) {
    console.warn("zdbconnection Deals/{id} failed", error);
    return null;
  }
}

function indexDealRecord(
  out: Record<string, Record<string, unknown>>,
  record: Record<string, unknown> | null | undefined,
  requestedId = "",
) {
  if (!record) return;
  const keys = [requestedId, record.id, record.Id, record.ID].map((value) => String(value || "").trim()).filter(Boolean);
  for (const key of keys) out[key] = { ...(out[key] || {}), ...record };
}

function recordHasKey(record: Record<string, unknown>, name: string): boolean {
  const wanted = name.toLowerCase();
  return Object.keys(record).some((key) => key.toLowerCase() === wanted);
}

function dealNeedsStageFields(record: Record<string, unknown> | undefined): boolean {
  if (!record) return true;
  return !recordHasKey(record, "Claim_Stage") || !recordHasKey(record, "new_situational_status");
}

async function fetchDealStageFieldsByCoql(ids: string[]): Promise<Record<string, unknown>[]> {
  const rows: Record<string, unknown>[] = [];
  for (let index = 0; index < ids.length; index += 50) {
    const batch = ids.slice(index, index + 50);
    const idList = batch.map((id) => `'${id.replace(/'/g, "''")}'`).join(", ");
    const select_query =
      "select id, Claim_Stage, new_situational_status, new_situational_status_code, Confidence, carrier_claim_number from Deals " +
      `where id in (${idList}) limit 200`;
    for (const version of ["v2", "v6"] as const) {
      try {
        const result = await invokeConnection(zohoConnectionName(), {
          url: `${zohoApiBase()}/crm/${version}/coql`,
          method: "POST",
          parameters: { select_query },
        });
        const records = extractDealRecords(result);
        if (records.length) {
          rows.push(...records);
          break;
        }
      } catch (error) {
        console.warn("COQL deal stage fields failed", version, error);
      }
    }
  }
  return rows;
}

/** Current Claim_Stage, situational status, and Confidence for every related claim. */
export async function getDealStageSnapshots(ids: string[]): Promise<Record<string, Record<string, unknown>>> {
  const unique = [...new Set((ids || []).map((id) => String(id || "").trim()).filter(Boolean))];
  const out: Record<string, Record<string, unknown>> = {};
  if (!unique.length) return out;
  await initZohoWidget();

  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/Deals?ids=${unique.map(encodeURIComponent).join(",")}&fields=${DEAL_STAGE_FIELDS}`,
      method: "GET",
      parameters: { ids: unique.join(","), fields: DEAL_STAGE_FIELDS },
    });
    for (const record of extractDealRecords(result)) indexDealRecord(out, record);
  } catch (error) {
    console.warn("zdbconnection Deals batch stage snapshot failed", error);
  }

  const missingSituational = unique.filter((id) => dealNeedsStageFields(out[id]));
  if (missingSituational.length) {
    for (const record of await fetchDealStageFieldsByCoql(missingSituational)) indexDealRecord(out, record);
  }

  const incomplete = unique.filter((id) => dealNeedsStageFields(out[id]));
  await Promise.all(
    incomplete.map(async (id) => {
      try {
        const result = await invokeConnection(zohoConnectionName(), {
          url: `${zohoApiBase()}/crm/v2/Deals/${encodeURIComponent(id)}?fields=${DEAL_STAGE_FIELDS}`,
          method: "GET",
          parameters: { fields: DEAL_STAGE_FIELDS },
        });
        indexDealRecord(out, extractDealRecords(result)[0], id);
      } catch (error) {
        console.warn("zdbconnection Deals/{id} stage snapshot failed", id, error);
      }
    }),
  );

  const getRecord = getSdk()?.CRM?.API?.getRecord;
  const stillMissing = unique.filter((id) => dealNeedsStageFields(out[id]));
  if (getRecord && stillMissing.length) {
    const records = await Promise.all(
      stillMissing.map(async (id) => {
        try {
          const result = await getRecord({ Entity: "Deals", RecordID: id });
          return extractDealRecords(result)[0] || null;
        } catch (error) {
          console.warn("ZOHO.CRM.API.getRecord stage snapshot failed", id, error);
          return null;
        }
      }),
    );
    stillMissing.forEach((id, index) => indexDealRecord(out, records[index], id));
  }

  console.log("[zoho] deal stage snapshots", unique.length, Object.keys(out).length);
  return out;
}

const CLAIM_EMAIL_LIST_CANDIDATES = [
  "Claim_Emails18",
  "Claim_Emails",
  "Claim_Email",
  "Emails_History",
  "Emails",
  "Email_History",
  "Email History",
  "EmailHistory",
  "Email_Histories",
  "Email_Histories__s",
  "EmailHistories",
  "Claim_Email_History",
  "Emails_History",
];
let cachedClaimEmailRelatedList = "";
let cachedEmailHistoryModules: string[] | null = null;

function isClaimShapedThreadToken(value: string): boolean {
  return /^10\d{5,6}$/.test(String(value || "").trim());
}

function threadIdsFromText(value: unknown): string[] {
  const text = String(value == null ? "" : typeof value === "object" ? JSON.stringify(value) : value);
  const ids: string[] = [];
  const seen = new Set<string>();
  const add = (raw: string) => {
    const threadId = String(raw || "").trim();
    if (!threadId || seen.has(threadId) || isClaimShapedThreadToken(threadId)) return;
    seen.add(threadId);
    ids.push(threadId);
  };
  for (const match of text.matchAll(/Thread[\s_]*ID\s*[:#"=-]?\s*"?(\d+(?:\s*,\s*\d+)*)/gi)) {
    for (const part of String(match[1] || "").split(/\s*,\s*/)) add(part);
  }
  const delivered = text.match(/delivered-(\d{4,10})-/i);
  if (delivered) add(delivered[1]);
  if (/^\d{4,10}$/.test(text.trim())) add(text.trim());
  return ids;
}

function recordMatchesThisClaim(record: Record<string, unknown>, claimNumber: string): boolean {
  const claim = String(claimNumber || "").trim();
  if (!claim) return true;
  const blob = JSON.stringify(record);
  if (new RegExp(`\\b${claim}\\b`).test(blob)) return true;
  const other = [...blob.matchAll(/\b10\d{5,6}\b/g)].map((match) => match[0]).filter((value) => value !== claim);
  return !other.length;
}

function extractCrmRecords(value: unknown, depth = 0): Record<string, unknown>[] {
  if (depth > 6) return [];
  if (Array.isArray(value)) {
    return value.map((item) => asRecord(item) || {}).filter((item) => Object.keys(item).length);
  }
  const root = asRecord(value);
  if (!root) return [];
  for (const key of ["data", "Claim_Emails", "Claim_Email", "Emails", "Email_History", "EmailHistory", "Email_Histories", "related_lists", "modules", "statusMessage", "statusInfo", "body", "details", "Details", "output"]) {
    if (root[key] == null) continue;
    const found = extractCrmRecords(root[key], depth + 1);
    if (found.length) return found;
  }
  if (root.id || root.Name || root.name) return [root];
  return [];
}

function threadIdsFromClaimEmailRecords(records: Record<string, unknown>[]): string[] {
  const ids: string[] = [];
  const seen = new Set<string>();
  const add = (value: unknown) => {
    for (const threadId of threadIdsFromText(value)) {
      if (seen.has(threadId)) continue;
      seen.add(threadId);
      ids.push(threadId);
    }
  };
  for (const record of records) {
    add(record.Thread_ID);
    add(record.Thread_Id);
    add(record.thread_id);
    add(record.Subject);
    add(record.Claims_Emails);
    add(record.Name);
    add(record.name);
    add(record.Claim_Email_Name);
  }
  return ids;
}

function collectNamedApi(rec: Record<string, unknown>): string[] {
  const moduleRec = asRecord(rec.module);
  return [
    rec.api_name,
    rec.API_Name,
    rec.apiName,
    rec.name,
    rec.Name,
    rec.plural_label,
    rec.Plural_Label,
    rec.display_label,
    rec.Display_Label,
    moduleRec?.api_name,
    moduleRec?.API_Name,
  ]
    .map((value) => String(value || "").trim())
    .filter(Boolean);
}

function isThreadRelatedName(value: string): boolean {
  return /claim\s*emails?|email\s*histor/i.test(value);
}

function extractNamedEntries(value: unknown, arrayKeys: string[], depth = 0): Record<string, unknown>[] {
  if (depth > 8 || value == null) return [];
  if (typeof value === "string") return extractNamedEntries(parseMaybeJson(value), arrayKeys, depth + 1);
  if (Array.isArray(value)) {
    return value.map((item) => asRecord(item) || {}).filter((item) => Object.keys(item).length);
  }
  const root = asRecord(value);
  if (!root) return [];
  for (const key of arrayKeys) {
    if (Array.isArray(root[key])) return extractNamedEntries(root[key], arrayKeys, depth + 1);
  }
  return extractCrmRecords(value, depth);
}

async function discoverDealThreadRelatedLists(): Promise<string[]> {
  const found: string[] = [];
  const add = (value: string) => {
    const name = String(value || "").trim();
    if (!name || found.includes(name)) return;
    found.push(name);
  };
  if (cachedClaimEmailRelatedList) add(cachedClaimEmailRelatedList);
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/settings/related_lists?module=Deals`,
      method: "GET",
    });
    for (const item of extractNamedEntries(result, ["related_lists"])) {
      const names = collectNamedApi(item);
      const blob = names.join(" ");
      if (!isThreadRelatedName(blob)) continue;
      for (const name of names) {
        if (isThreadRelatedName(name) || /email|claim/i.test(name)) add(name);
      }
    }
    if (found.length) console.log(`[zoho] Deal related lists for threads ${found.join(",")}`);
  } catch (error) {
    console.warn("Could not list Deal related lists for Claim Emails / Email History", error);
  }
  return found;
}

async function discoverEmailHistoryModules(): Promise<string[]> {
  if (cachedEmailHistoryModules) return cachedEmailHistoryModules;
  const found: string[] = [];
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/settings/modules`,
      method: "GET",
    });
    for (const item of extractNamedEntries(result, ["modules"])) {
      const names = collectNamedApi(item);
      if (!isThreadRelatedName(names.join(" "))) continue;
      const apiName = String(item.api_name || item.API_Name || item.module_name || "").trim();
      if (apiName && !found.includes(apiName)) found.push(apiName);
    }
    if (found.length) console.log(`[zoho] Email History modules ${found.join(",")}`);
  } catch (error) {
    console.warn("Could not list CRM modules for Email History", error);
  }
  cachedEmailHistoryModules = found;
  return found;
}

async function searchModuleRecords(moduleName: string, claimNumber: string, dealId: string): Promise<Record<string, unknown>[]> {
  const module = String(moduleName || "").trim();
  const claim = String(claimNumber || "").trim();
  if (!module || !claim) return [];
  const records: Record<string, unknown>[] = [];
  const seen = new Set<string>();
  const addAll = (rows: Record<string, unknown>[]) => {
    for (const row of rows) {
      const key = String(row.id || row.Id || JSON.stringify(row));
      if (seen.has(key)) continue;
      seen.add(key);
      records.push(row);
    }
  };
  const search = getSdk()?.CRM?.API?.searchRecord;
  const queries = [
    { Type: "word", Query: claim },
    { Type: "criteria", Query: `(Subject:equals:${claim})` },
    { Type: "criteria", Query: `(Claim_List:equals:${claim})` },
    dealId ? { Type: "criteria", Query: `(Claim_List:equals:${dealId})` } : null,
  ].filter(Boolean) as Array<{ Type: string; Query: string }>;
  if (search && (!skipZdbConnection() || inCrmWidgetFrame())) {
    for (const query of queries) {
      try {
        const result = await search({ Entity: module, Type: query.Type, Query: query.Query });
        addAll(extractCrmRecords(result));
      } catch (error) {
        console.warn("ZOHO.CRM.API.searchRecord failed", module, query, error);
      }
    }
    if (records.some((row) => isInboundClaimEmail(row))) return records;
  }
  for (const query of queries) {
    try {
      const parameters = query.Type === "word" ? { word: query.Query } : { criteria: query.Query };
      const result = await invokeConnection(zohoConnectionName(), {
        url: `${zohoApiBase()}/crm/v2/${encodeURIComponent(module)}/search`,
        method: "GET",
        parameters,
      });
      addAll(extractCrmRecords(result));
    } catch (error) {
      console.warn("zdbconnection module search failed", module, query, error);
    }
  }
  if (records.some((row) => isInboundClaimEmail(row))) return records;
  const escaped = claim.replace(/'/g, "''");
  const dealEscaped = String(dealId || "").replace(/'/g, "''");
  const coqls = [
    `select id, Name, Subject, Thread_ID, Claim_List from ${module} where Subject like '%${escaped}%' limit 50`,
    `select id, Name, Subject, Thread_ID, Claim_List from ${module} where Claim_List = '${escaped}' limit 50`,
    dealEscaped
      ? `select id, Name, Subject, Thread_ID, Claim_List from ${module} where Claim_List = '${dealEscaped}' limit 50`
      : "",
  ].filter(Boolean);
  for (const select_query of coqls) {
    try {
      const result = await invokeConnection(zohoConnectionName(), {
        url: `${zohoApiBase()}/crm/v2/coql`,
        method: "POST",
        parameters: { select_query },
      });
      addAll(extractCrmRecords(result));
    } catch (error) {
      console.warn("COQL Email History search failed", module, error);
    }
  }
  return records;
}

async function fetchEntityRelatedRecords(
  entity: string,
  recordId: string,
  relatedList: string,
): Promise<Record<string, unknown>[]> {
  const module = String(entity || "").trim();
  const id = String(recordId || "").trim();
  const name = String(relatedList || "").trim();
  if (!module || !id || !name) return [];
  const getRelated = getSdk()?.CRM?.API?.getRelatedRecords;
  if (getRelated && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await getRelated({
        Entity: module,
        RecordID: id,
        RelatedList: name,
        page: 1,
        per_page: 200,
      });
      const records = extractCrmRecords(result);
      if (records.length) return records;
    } catch (error) {
      console.warn("ZOHO.CRM.API.getRelatedRecords failed", module, name, error);
    }
  }
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/${encodeURIComponent(module)}/${encodeURIComponent(id)}/${encodeURIComponent(name)}`,
      method: "GET",
      parameters: { per_page: "200", page: "1" },
    });
    return extractCrmRecords(result);
  } catch (error) {
    console.warn("zdbconnection related list failed", module, name, error);
    return [];
  }
}

async function fetchDealRelatedRecords(dealId: string, relatedList: string): Promise<Record<string, unknown>[]> {
  return fetchEntityRelatedRecords("Deals", dealId, relatedList);
}

/** Contacts related list on a CRM Account (legacy). */
export async function fetchAccountRelatedContacts(accountId: string): Promise<Record<string, unknown>[]> {
  const id = String(accountId || "").trim();
  if (!id) return [];
  for (const list of ["Contacts", "contacts", "Contact_Roles"]) {
    const rows = await fetchEntityRelatedRecords("Accounts", id, list);
    if (rows.length) return rows;
  }
  return [];
}

const CARRIER_MODULE_NAMES = ["Carriers", "Carrier"] as const;

function crmOwnerDisplayName(record: Record<string, unknown> | null | undefined): string {
  if (!record) return "";
  const fromLookup = lookupDisplayName(record.Owner ?? record.owner);
  if (fromLookup) return fromLookup;
  for (const key of ["Owner_Name", "owner_name"]) {
    const raw = record[key];
    if (typeof raw === "string" || typeof raw === "number") {
      const text = String(raw).trim();
      if (text) return text;
    }
  }
  return "";
}

/** Owner on the Carriers record linked from the Deal (not the Deal owner). */
export async function fetchCarrierOwnerForDeal(dealRecord: Record<string, unknown> | null | undefined): Promise<string> {
  if (!dealRecord) return "";
  for (const key of ["Carrier", "Carrier_Name", "CrrName", "Crr_Name"]) {
    const id = lookupId(dealRecord[key]);
    if (!id) continue;
    for (const module of CARRIER_MODULE_NAMES) {
      const carrier = await getCrmModuleRecord(module, id);
      const owner = crmOwnerDisplayName(carrier);
      if (owner) return owner;
    }
  }
  return "";
}

/** Contacts related list on a Carriers module record. */
export async function fetchCarrierRelatedContacts(carrierId: string): Promise<Record<string, unknown>[]> {
  const id = String(carrierId || "").trim();
  if (!id) return [];
  const lists = ["Contacts", "contacts", "Contact_Roles", "Carrier_Contacts"];
  for (const module of CARRIER_MODULE_NAMES) {
    for (const list of lists) {
      const rows = await fetchEntityRelatedRecords(module, id, list);
      if (rows.length) return rows;
    }
  }
  return [];
}

async function getCrmRecord(moduleName: string, recordId: string): Promise<Record<string, unknown> | null> {
  const module = String(moduleName || "").trim();
  const id = String(recordId || "").trim();
  if (!module || !id) return null;
  const getRecord = getSdk()?.CRM?.API?.getRecord;
  if (getRecord && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await getRecord({ Entity: module, RecordID: id });
      const records = extractCrmRecords(result);
      if (records[0]) return records[0];
    } catch (error) {
      console.warn("ZOHO.CRM.API.getRecord failed", module, error);
    }
  }
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/${encodeURIComponent(module)}/${encodeURIComponent(id)}`,
      method: "GET",
    });
    return extractCrmRecords(result)[0] || null;
  } catch (error) {
    console.warn("zdbconnection getRecord failed", module, error);
    return null;
  }
}

export function lookupId(value: unknown): string {
  const rec = asRecord(value);
  return String(rec?.id || rec?.Id || "").trim();
}

function escapeCrmHtml(value: string): string {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function parseRecipientList(value: unknown): Recipient[] {
  return String(value || "")
    .split(/[,;]+/)
    .map((part) => part.trim())
    .filter((part) => part.includes("@"))
    .map((address) => ({ emailAddress: { address, name: address } }));
}

const CRM_MESSAGE_PREFIX = "crm:";
const crmMessageCache = new Map<string, GraphMessage>();
const DELIVERED_EML_RE = /^delivered-(\d{4,10})-(\d{4}-\d{2}-\d{2}T[\d:.]+Z)-IN-/i;

function parseDeliveredEmlName(value: string): { threadId: string; iso: string } | null {
  const match = String(value || "").match(DELIVERED_EML_RE);
  if (!match) return null;
  return { threadId: match[1], iso: match[2] };
}

function isInboundClaimEmail(record: Record<string, unknown>): boolean {
  if (/inbound/i.test(String(record.Email_Type || ""))) return true;
  return Boolean(parseDeliveredEmlName(String(record.Subject || record.Name || "")));
}

export function isCrmMessageId(id: string): boolean {
  return String(id || "").startsWith(CRM_MESSAGE_PREFIX);
}

export function getCachedCrmMessage(id: string): GraphMessage | null {
  return crmMessageCache.get(String(id || "")) || null;
}

export function threadIdFromMessage(message: { subject?: string; conversationId?: string; bodyPreview?: string } | null | undefined): string {
  const crmThread = String(message?.conversationId || "").match(/^crm-thread:(.+)$/);
  if (crmThread) return crmThread[1];
  return threadIdsFromText(`${message?.subject || ""} ${message?.bodyPreview || ""}`)[0] || "";
}

function inboundClaimSubject(record: Record<string, unknown>, threadId: string, rawSubject: string): string {
  const outbound = asRecord(record.Outbound_Email);
  const outboundName = String(outbound?.name || outbound?.Name || "").trim();
  const claimList = String(record.Claim_List || "").trim();
  let subject = rawSubject;
  if (parseDeliveredEmlName(rawSubject) && outboundName) {
    subject = /^re\s*:/i.test(outboundName) ? outboundName : `RE: ${outboundName}`;
  } else if (parseDeliveredEmlName(rawSubject)) {
    subject = claimList ? `RE: Claim Number: ${claimList} Thread ID: ${threadId}` : `RE: Thread ID: ${threadId}`;
  }
  if (threadId && !/thread\s*id/i.test(subject)) subject = `${subject} Thread ID: ${threadId}`.trim();
  if (claimList && !new RegExp(`\\b${claimList}\\b`).test(subject)) {
    subject = `${subject} Claim Number: ${claimList}`.trim();
  }
  return subject;
}

export function claimEmailToMessage(record: Record<string, unknown>): GraphMessage | null {
  const recordId = String(record.id || record.Id || "").trim();
  if (!recordId) return null;
  const rawSubject = String(record.Subject || record.Name || "").trim();
  const delivered = parseDeliveredEmlName(rawSubject) || parseDeliveredEmlName(String(record.Name || ""));
  const inbound = isInboundClaimEmail(record);
  const sender = String(record.Sender || "").trim();
  const created = String(record.Created_Time || "").trim();
  const sentDate = String(record.Sent_Date || "").trim();
  const iso =
    delivered?.iso ||
    (/^\d{4}-\d{2}-\d{2}T/.test(created) ? created : "") ||
    (/^\d{4}-\d{2}-\d{2}$/.test(sentDate) ? `${sentDate}T12:00:00.000Z` : sentDate);
  const link = String(record.Email_Link || "").trim();
  const recipients = String(record.Recipients || "");
  const type = inbound ? "Inbound" : String(record.Email_Type || "Outbound");
  const threadId = String(
    record.Thread_ID || record.Thread_Id || delivered?.threadId || threadIdsFromText(rawSubject)[0] || "",
  ).trim();
  const subject = inbound ? inboundClaimSubject(record, threadId, rawSubject) : rawSubject;
  const id = `${CRM_MESSAGE_PREFIX}${recordId}`;
  const fromAddress = inbound ? sender : sender || "correspondence@condata.com";
  const fromName = inbound ? sender || "Inbound reply" : sender || "correspondence";
  const message: GraphMessage = {
    id,
    subject,
    bodyPreview: `${type}${recipients ? ` · ${recipients}` : inbound ? " reply" : ""}`.slice(0, 220),
    receivedDateTime: iso || undefined,
    sentDateTime: iso || undefined,
    isRead: true,
    conversationId: threadId ? `crm-thread:${threadId}` : id,
    webLink: link || undefined,
    from: { emailAddress: { address: fromAddress, name: fromName } },
    sender: { emailAddress: { address: fromAddress, name: fromName } },
    toRecipients: parseRecipientList(recipients),
    body: {
      contentType: "html",
      content: "",
    },
  };
  crmMessageCache.set(id, message);
  return message;
}

function decodeMaybeBase64Eml(value: string): string {
  if (looksLikeEml(value)) return value;
  const compact = String(value || "").replace(/\s+/g, "");
  if (compact.length < 80 || compact.length > 2_000_000) return "";
  if (!/^[A-Za-z0-9+/]+=*$/.test(compact.slice(0, 120))) return "";
  try {
    const decoded = atob(compact);
    return looksLikeEml(decoded) ? decoded : "";
  } catch {
    return "";
  }
}

function extractEmlPayload(value: unknown, depth = 0): string {
  if (depth > 8 || value == null) return "";
  if (typeof value === "string") return decodeMaybeBase64Eml(value);
  if (Array.isArray(value)) {
    for (const item of value) {
      const found = extractEmlPayload(item, depth + 1);
      if (found) return found;
    }
    return "";
  }
  const rec = asRecord(value);
  if (!rec) return "";
  const preferred = ["statusMessage", "statusInfo", "response", "body", "content", "contentBytes", "data", "details", "Details", "output"];
  for (const key of preferred) {
    const found = extractEmlPayload(rec[key], depth + 1);
    if (found) return found;
  }
  for (const [key, item] of Object.entries(rec)) {
    if (preferred.includes(key)) continue;
    const found = extractEmlPayload(item, depth + 1);
    if (found) return found;
  }
  return "";
}

function parseFromHeader(value: string): { name: string; address: string } {
  const text = String(value || "").trim();
  const angle = text.match(/^(?:"?([^"]*)"?\s*)?<([^>]+)>/);
  if (angle) return { name: (angle[1] || angle[2]).trim(), address: angle[2].trim() };
  if (text.includes("@")) return { name: text, address: text.replace(/^<|>$/g, "") };
  return { name: text || "Inbound reply", address: "" };
}

const EML_HEAD_BYTES = 131072;
const EML_HEAD_RANGE = `bytes=0-${EML_HEAD_BYTES - 1}`;

function isCrmStubBody(message: GraphMessage): boolean {
  const html = String(message.body?.content || "");
  return !html.trim() || /Loading email|This email could not be loaded|Inbound carrier reply/i.test(html);
}

function usableEml(text: string): string {
  const raw = extractEmlPayload(text) || (looksLikeEml(text) ? text : "");
  return raw && parseEmlMessage(raw) ? raw : "";
}

async function connectionEml(url: string): Promise<string> {
  const result = await invokeWorkdriveConnection({
    url,
    method: "GET",
    detailed: true,
    headers: {
      Range: EML_HEAD_RANGE,
      range: EML_HEAD_RANGE,
      Accept: "message/rfc822, text/plain, application/octet-stream, */*",
    },
    timeoutMs: 8_000,
  });
  return usableEml(extractEmlPayload(result)) || usableEml(typeof result === "string" ? result : "");
}

async function workdriveDirectDownloadUrl(fileId: string): Promise<string> {
  for (const url of [
    `https://www.zohoapis.com/workdrive/api/v1/files/${fileId}`,
    `https://workdrive.zoho.com/api/v1/files/${fileId}`,
  ]) {
    try {
      const result = await invokeWorkdriveConnection({ url, method: "GET", timeoutMs: 8_000 });
      const rec = asRecord(result);
      const dataRaw = rec?.data;
      const data = asRecord(dataRaw) || (Array.isArray(dataRaw) ? asRecord(dataRaw[0]) : null) || rec;
      const attrs = asRecord(data?.attributes) || data;
      const download = String(attrs?.download_url || attrs?.download_url_w_filename || "").trim();
      if (/^https?:\/\//i.test(download)) return download;
    } catch (error) {
      console.warn("WorkDrive file metadata failed", error);
    }
  }
  return "";
}

async function downloadWorkdriveEml(link: string): Promise<string> {
  const fileId = String(link || "").match(/\/file\/([a-z0-9]+)/i)?.[1] || "";
  if (!fileId) return "";
  const urls = [
    `https://www.zohoapis.com/workdrive/api/v1/download/${fileId}`,
    `https://workdrive.zoho.com/api/v1/download/${fileId}`,
  ];
  for (const url of urls) {
    try {
      const text = await connectionEml(url);
      if (text) return text;
    } catch (error) {
      console.warn("WorkDrive email body download failed", error);
    }
  }
  const direct = await workdriveDirectDownloadUrl(fileId);
  if (!direct) return "";
  try {
    const text = await connectionEml(direct);
    if (text) return text;
  } catch (error) {
    console.warn("WorkDrive direct email body download failed", error);
  }
  return "";
}

export async function hydrateCrmThreadMessages(messages: GraphMessage[]): Promise<GraphMessage[]> {
  const next = await Promise.all(
    (messages || []).map(async (message) => {
      if (!isCrmMessageId(message.id) || !message.webLink || !isCrmStubBody(message)) return message;
      const fromAddress = String(message.from?.emailAddress?.address || "").toLowerCase();
      if (fromAddress.includes("correspondence@")) return message;
      const raw = await downloadWorkdriveEml(message.webLink);
      const parsed = parseEmlMessage(raw);
      if (!parsed?.html) {
        const failed: GraphMessage = {
          ...message,
          body: { contentType: "html", content: "<p>This email could not be loaded.</p>" },
        };
        crmMessageCache.set(message.id, failed);
        return failed;
      }
      const from = parseFromHeader(parsed.from);
      const hydrated: GraphMessage = {
        ...message,
        subject: parsed.subject || message.subject,
        bodyPreview: parsed.subject || message.bodyPreview,
        from: { emailAddress: { address: from.address || message.from?.emailAddress?.address || "", name: from.name } },
        sender: { emailAddress: { address: from.address || message.sender?.emailAddress?.address || "", name: from.name } },
        body: { contentType: "html", content: parsed.html },
      };
      crmMessageCache.set(message.id, hydrated);
      console.log("[graph] show real emails from workdrive eml body", message.id);
      return hydrated;
    }),
  );
  return next;
}

async function dealIdFromClaimNumber(claimNumber: string): Promise<string> {
  const claim = extractClaimNumber(claimNumber);
  if (!claim) return "";
  try {
    const equals = await searchDeals({ Type: "criteria", Query: `(Deal_Name:equals:${claim})` });
    const id = String(equals[0]?.id || extractDealId(equals[0]) || "").trim();
    if (id) return id;
  } catch (error) {
    console.warn("Deal lookup by claim number failed", error);
  }
  try {
    const word = await searchDeals({ Type: "word", Query: claim });
    const id = String(word[0]?.id || extractDealId(word[0]) || "").trim();
    if (id) return id;
  } catch (error) {
    console.warn("Deal word search by claim number failed", error);
  }
  return "";
}

/** Claim Emails / Email History records for this Deal (CRM), including rows Graph no longer has. */
export async function listClaimEmailRecordsForDeal(
  dealId = getRelatedListDealId(),
  claimNumber = "",
): Promise<Record<string, unknown>[]> {
  await initZohoWidget();
  let recordId = String(dealId || getRelatedListDealId() || "").trim();
  if (!recordId && claimNumber) {
    recordId = await dealIdFromClaimNumber(claimNumber);
  }
  const claim = String(claimNumber || "").trim();
  if (recordId) rememberRelatedListDeal(recordId);
  const found: Record<string, unknown>[] = [];
  const seen = new Set<string>();
  const add = (rows: Record<string, unknown>[]) => {
    for (const row of rows) {
      const id = String(row.id || row.Id || "").trim();
      if (!id || seen.has(id)) continue;
      if (claim && !recordMatchesThisClaim(row, claim)) continue;
      if (!row.Subject && !row.Name && !row.Thread_ID && !row.Thread_Id) continue;
      seen.add(id);
      found.push(row);
    }
  };
  const resolveLinks = async (rows: Record<string, unknown>[]) => {
    const ids = rows.map((row) => lookupId(row.Claims_Emails)).filter(Boolean);
    const unique = ids.filter((id, index, all) => all.indexOf(id) === index);
    const records = await Promise.all(unique.map((id) => getCrmRecord("Claim_Emails", id)));
    add(records.filter((row): row is Record<string, unknown> => Boolean(row)));
    add(rows);
  };
  add(await searchModuleRecords("Claim_Emails", claim, recordId));
  if (recordId && (!found.length || !found.some((row) => isInboundClaimEmail(row)))) {
    const discovered = await discoverDealThreadRelatedLists();
    const names = [...discovered, ...CLAIM_EMAIL_LIST_CANDIDATES].filter(
      (name, index, all) => name && all.indexOf(name) === index,
    );
    const related = await Promise.all(names.map((name) => fetchDealRelatedRecords(recordId, name)));
    for (const rows of related) await resolveLinks(rows);
  }
  if (found.length) {
    console.log(
      `[zoho] Claim Emails related list Claim_Emails threads=${threadIdsFromClaimEmailRecords(found).join(",")}`,
    );
  }
  return found;
}

/** Thread IDs from this Deal's Claim Emails and Email History related lists. */
export async function listClaimThreadIdsForDeal(dealId = getRelatedListDealId(), claimNumber = ""): Promise<string[]> {
  return threadIdsFromClaimEmailRecords(await listClaimEmailRecordsForDeal(dealId, claimNumber));
}

function errorBlob(value: unknown): string {
  const rec = asRecord(value);
  const nested = asRecord(rec?.zoho) || rec;
  return `${zohoCodeOf(nested)} ${zohoMessageOf(nested)} ${zohoCodeOf(value)} ${
    value instanceof Error ? value.message : compactJson(value)
  }`.toLowerCase();
}

function isMicrosoftHostBlocked(value: unknown): boolean {
  const rec = asRecord(value);
  if (rec?.microsoftHostBlocked === true) return true;
  const blob = errorBlob(value);
  return (
    /allow login\.microsoftonline\.com and graph\.microsoft\.com/i.test(blob) ||
    /not (allowed|permitted|whitelisted|white-listed) (to )?(access|call|reach|use)?/.test(blob) ||
    /domain.{0,40}not (allowed|whitelisted|authorized)/.test(blob) ||
    /host.{0,40}not (allowed|whitelisted|authorized)/.test(blob) ||
    /untrusted (url|host|domain)/.test(blob) ||
    /restricted (url|host|domain)/.test(blob) ||
    /unauthorized (url|host|domain)/.test(blob) ||
    /connection cannot access/.test(blob) ||
    (/invalid_url|invalid url/.test(blob) && /microsoftonline|graph\.microsoft/.test(blob))
  );
}

function hostAllowError(cause: unknown): Error {
  return Object.assign(new Error(graphInboxSetupBanner()), {
    status: 502,
    graphSetup: true,
    microsoftHostBlocked: true,
    zoho: asRecord(cause)?.zoho ?? redactSecrets(cause),
    cause,
  });
}

function isAzureJwt(token: string): boolean {
  const parts = String(token || "").trim().split(".");
  return parts.length === 3 && parts.every((part) => part.length > 0);
}

function isBrowserBlocked(err: unknown): boolean {
  if (!err) return false;
  if (err instanceof TypeError) return true;
  const message = err instanceof Error ? err.message : String(err);
  return /failed to fetch|networkerror|load failed|cors|blocked by cors|access-control-allow-origin/i.test(
    message,
  );
}

function tokenFormFields(oauth: GraphOauthConfig): Record<string, string> {
  return {
    grant_type: oauth.grant_type || "client_credentials",
    client_id: oauth.client_id,
    client_secret: oauth.client_secret,
    scope: oauth.scope || "https://graph.microsoft.com/.default",
  };
}

function azureTokenUrl(tenantId: string): string {
  return `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
}

function safeRequestUrl(url: string): string {
  const text = String(url || "");
  if (
    /login\.microsoftonline\.com\/.+\/oauth2\/v2\.0\/token/i.test(text) ||
    /accounts\.zoho\.[^/]+\/oauth\/v2\/token/i.test(text) ||
    /functions\/getappconfigvariable/i.test(text) ||
    /blob\.core\.windows\.net/i.test(text)
  ) {
    return text.split("?")[0];
  }
  return String(redactSecrets(text));
}

function pickAccessToken(data: unknown): string {
  const seen = new Set<unknown>();
  const walk = (value: unknown, depth = 0): string => {
    if (value == null || depth > 8) return "";
    if (typeof value === "string") {
      const parsed = parseMaybeJson(value);
      return parsed === value ? "" : walk(parsed, depth + 1);
    }
    if (typeof value !== "object" || seen.has(value)) return "";
    seen.add(value);
    const rec = asRecord(value);
    if (!rec) {
      if (Array.isArray(value)) {
        for (const item of value) {
          const found = walk(item, depth + 1);
          if (found) return found;
        }
      }
      return "";
    }
    const direct = String(rec.access_token || rec.accessToken || "").trim();
    if (direct.length > 20) return direct;
    for (const key of ["details", "Details", "statusMessage", "statusInfo", "body", "data", "Success", "success", "Content", "content"]) {
      const found = walk(rec[key], depth + 1);
      if (found) return found;
    }
    return "";
  };
  return walk(data);
}

async function fetchAzureTokenBrowser(oauth: GraphOauthConfig): Promise<string | null> {
  const fields = tokenFormFields(oauth);
  const tokenUrl = azureTokenUrl(oauth.tenant_id);
  try {
    const res = await withGraphHopTimeout(
      fetch(tokenUrl, {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams(fields),
      }),
      "browser POST login.microsoftonline.com token",
    );
    const data = parseMaybeJson(await res.text());
    const token = pickAccessToken(data);
    if (isAzureJwt(token)) {
      const expires = Number(asRecord(data)?.expires_in || 3600);
      cachedAzureExpiresAt = Date.now() + Math.max(60, expires - 60) * 1000;
      return token;
    }
    return null;
  } catch (err) {
    if (isGraphHopTimeout(err)) throw err;
    console.warn("Browser Azure token fetch blocked (CORS or network); trying zdbconnection");
    return null;
  }
}

async function readAzureTokenFromConnection(
  oauth: GraphOauthConfig,
  parameters: Record<string, string> | string,
): Promise<string> {
  const data = await invokeConnection(zohoConnectionName(), {
    url: azureTokenUrl(oauth.tenant_id),
    method: "POST",
    param_type: 1,
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    parameters,
  });
  const token = pickAccessToken(data);
  if (!isAzureJwt(token)) {
    throw Object.assign(
      new Error("Azure token from zdbconnection was not a JWT. Graph needs a Microsoft access_token, never a Zoho token."),
      { status: 401, zoho: redactSecrets(data) },
    );
  }
  const expires = Number(asRecord(data)?.expires_in || 3600);
  cachedAzureExpiresAt = Date.now() + Math.max(60, expires - 60) * 1000;
  return token;
}

function shouldRetryTokenFormString(err: unknown): boolean {
  if (isGraphHopTimeout(err) || isGraphVarMissing(err) || isMicrosoftHostBlocked(err)) return false;
  return true;
}

async function fetchAzureTokenViaConnection(oauth: GraphOauthConfig): Promise<string> {
  const fields = tokenFormFields(oauth);
  const formString = new URLSearchParams(fields).toString();
  try {
    return await readAzureTokenFromConnection(oauth, fields);
  } catch (err) {
    if (!shouldRetryTokenFormString(err)) {
      if (isMicrosoftHostBlocked(err)) throw hostAllowError(err);
      throw err;
    }
    try {
      return await readAzureTokenFromConnection(oauth, formString);
    } catch (retryErr) {
      if (isGraphHopTimeout(retryErr) || isGraphVarMissing(retryErr)) throw retryErr;
      if (isMicrosoftHostBlocked(retryErr)) throw hostAllowError(retryErr);
      throw retryErr;
    }
  }
}

let cachedAzureJwt = "";
let cachedAzureExpiresAt = 0;

function loadGraphFromPagesBootstrap(): GraphOauthConfig | null {
  if (!skipZdbConnection()) return null;
  const boot = readPagesGraphOauthBootstrap();
  if (!boot) return null;
  return {
    tenant_id: boot.tenant_id,
    client_id: boot.client_id,
    client_secret: boot.client_secret,
    scope: boot.scope,
    grant_type: boot.grant_type,
    access_token: boot.access_token,
    access_token_expires_at: boot.access_token_expires_at,
  };
}

async function getAzureAccessToken(): Promise<string> {
  if (cachedAzureJwt && isAzureJwt(cachedAzureJwt) && cachedAzureExpiresAt > Date.now() + 15_000) {
    return cachedAzureJwt;
  }
  const pagesBoot = loadGraphFromPagesBootstrap();
  if (
    pagesBoot?.access_token &&
    isAzureJwt(pagesBoot.access_token) &&
    Number(pagesBoot.access_token_expires_at || 0) > Date.now() + 15_000
  ) {
    cachedAzureJwt = pagesBoot.access_token;
    cachedAzureExpiresAt = Number(pagesBoot.access_token_expires_at);
    if (!quietOAuthLogs()) console.log("[graph-oauth] bearer from Pages publish bootstrap (Zoho org var graph)");
    return pagesBoot.access_token;
  }
  const needsPagesOnly = skipZdbConnection() || graphProxyFunctionName();
  if (needsPagesOnly && pagesBoot?.client_secret && pagesBoot.client_secret.length >= 16) {
    const browserToken = await fetchAzureTokenBrowser(pagesBoot);
    if (browserToken && isAzureJwt(browserToken)) {
      cachedAzureJwt = browserToken;
      cachedAzureExpiresAt = Date.now() + 50 * 60 * 1000;
      if (!quietOAuthLogs()) console.log("[graph-oauth] bearer minted in browser from Pages graph bootstrap");
      return browserToken;
    }
  }
  if (needsPagesOnly && !pagesPublishedGraphReady()) {
    throw Object.assign(
      new Error(
        graphProxyFunctionName() && !pagesBoot
          ? `Graph token must be minted in CRM (${graphProxyFunctionName()}), not in the browser.`
          : EXTERNAL_GRAPH_SETUP_BANNER,
      ),
      { graphSetup: true, code: "GRAPH_PROXY_REQUIRED" },
    );
  }
  await initZohoWidget();
  const oauth = await loadGraphOrgVariable();
  if (!oauth?.tenant_id || !oauth.client_id || !oauth.client_secret) {
    throw Object.assign(
      new Error(
        "CRM Organization Variable graph could not be read (tenant_id, client_id, client_secret, scope, grant_type).",
      ),
      { graphSetup: true, code: "GRAPH_VAR_MISSING" },
    );
  }
  const browserToken = await fetchAzureTokenBrowser(oauth);
  const token = browserToken || (await fetchAzureTokenViaConnection(oauth));
  if (!isAzureJwt(token)) {
    throw new Error("Graph Authorization must be a Microsoft JWT (two dots), never a Zoho token.");
  }
  cachedAzureJwt = token;
  return token;
}

async function graphFetchBrowser(
  url: string,
  method: string,
  token: string,
  body?: unknown,
): Promise<unknown | undefined> {
  try {
    const headers: Record<string, string> = {
      Authorization: `Bearer ${token}`,
      ConsistencyLevel: "eventual",
    };
    if (body != null) headers["Content-Type"] = "application/json";
    const res = await withGraphHopTimeout(
      fetch(url, {
        method,
        headers,
        body: body != null ? JSON.stringify(body) : undefined,
      }),
      `browser ${method} graph.microsoft.com`,
    );
    if (res.status === 204) return null;
    const data = parseMaybeJson(await res.text());
    if (!res.ok) {
      const err = asRecord(asRecord(data)?.error) || asRecord(data);
      const throttled = res.status === 503 || res.status === 429;
      const fallback = throttled
        ? `Graph is busy (${res.status}). Microsoft Graph or zdbconnection is overloaded. Wait a moment and press Refresh.`
        : `Graph failed (${res.status})`;
      throw Object.assign(new Error(throttled ? fallback : String(err?.message || err?.error_description || fallback)), {
        status: res.status,
        graph: err || data,
        graphThrottled: throttled,
      });
    }
    return data;
  } catch (err) {
    if (isGraphHopTimeout(err)) throw err;
    if (isBrowserBlocked(err)) {
      console.warn("Browser Graph fetch blocked (CORS or network); trying zdbconnection");
      return undefined;
    }
    throw err;
  }
}

async function graphFetchConnection(
  url: string,
  method: string,
  token: string,
  body?: unknown,
): Promise<unknown> {
  if (!isAzureJwt(token)) {
    throw new Error("Graph Authorization must be a Microsoft JWT (two dots), never a Zoho token.");
  }
  const request: ConnectionRequest = {
    url,
    method,
    headers: { Authorization: `Bearer ${token}` },
  };
  if (body != null && typeof body === "object" && !Array.isArray(body)) {
    request.parameters = body as Record<string, unknown>;
  }
  try {
    return await invokeConnection(zohoConnectionName(), request);
  } catch (err) {
    if (isGraphHopTimeout(err) || isGraphVarMissing(err)) throw err;
    if (isMicrosoftHostBlocked(err)) throw hostAllowError(err);
    throw err;
  }
}

function unwrapCrmFunctionPayload(result: unknown): unknown {
  const root = asRecord(result);
  if (!root) return result;
  if (root["@odata.context"] != null || Array.isArray(root.value)) return root;
  const err = asRecord(root.error);
  if (err?.code) {
    const graphSetup = /GRAPH_VAR_MISSING|TOKEN_FAILED|GRAPH_PROXY/i.test(String(err.code));
    throw Object.assign(new Error(String(err.message || err.code)), { graph: err, code: err.code, graphSetup });
  }
  const details = asRecord(root.details) || asRecord(root.Details);
  const output = details?.output ?? details?.Output ?? root.output ?? root.Output;
  if (output != null && output !== "") {
    return typeof output === "string" ? parseMaybeJson(output) : output;
  }
  const body = invokeBody(root);
  if (body != null && body !== "") {
    const parsed = typeof body === "string" ? parseMaybeJson(body) : body;
    const bodyErr = asRecord(asRecord(parsed)?.error);
    if (bodyErr?.code) {
      throw Object.assign(new Error(String(bodyErr.message || bodyErr.code)), { graph: bodyErr, code: bodyErr.code });
    }
    return parsed;
  }
  return root;
}

function graphProxyExecuteBodies(args: Record<string, string>): Array<Record<string, unknown>> {
  return [{ arguments: args }, { parameters: args }, { parameters: { arguments: args } }];
}

async function executeGraphCrmProxyFunction(fn: string, args: Record<string, string>): Promise<unknown> {
  if (inCrmWidgetFrame()) {
    await waitForZohoConnectionReady();
  } else {
    await initZohoWidget();
  }
  const executeFn = getSdk()?.CRM?.FUNCTIONS?.execute;
  if (typeof executeFn === "function") {
    try {
      const raw = await executeFn(fn, { arguments: args });
      return unwrapCrmFunctionPayload(raw);
    } catch (err) {
      console.warn("FUNCTIONS.execute graph proxy failed; trying HTTP / Pages CRM", redactSecrets(err));
    }
  }

  let last: unknown;
  for (const version of ["v7", "v2"] as const) {
    const executeUrl = `${zohoApiBase()}/crm/${version}/functions/${encodeURIComponent(fn)}/actions/execute`;
    const httpPost = getSdk()?.CRM?.HTTP?.post;
    if (typeof httpPost === "function" && !inCrmWidgetFrame()) {
      for (const params of [{ arguments: args }, args]) {
        try {
          const raw = await httpPost({ url: executeUrl, params });
          return unwrapCrmFunctionPayload(raw);
        } catch (err) {
          last = err;
        }
      }
    }
    for (const json of graphProxyExecuteBodies(args)) {
      if (pagesApiBase() && !inCrmWidgetFrame()) {
        try {
          const raw = await invokeViaPagesProxy("pages-crm", {
            url: executeUrl,
            method: "POST",
            headers: { "Content-Type": "application/json" },
            jsonBody: json,
          });
          return unwrapCrmFunctionPayload(raw);
        } catch (err) {
          last = err;
        }
      }
      if (skipZdbConnection()) continue;
      try {
        const raw = await dispatchConnectionInvoke(
          zohoConnectionName(),
          {
            url: executeUrl,
            method: "POST",
            headers: { "Content-Type": "application/json" },
            parameters: json,
          },
          getSdk()?.CRM?.CONNECTION?.invoke,
        );
        return unwrapCrmFunctionPayload(raw);
      } catch (err) {
        last = err;
      }
    }
  }
  const message = `CRM function ${fn} could not run. Paste widget/deluge/${fn}.dg into Zoho (Standalone) and ensure org variable graph is set.`;
  if (last) {
    throw Object.assign(last instanceof Error ? last : new Error(String(last)), {
      graphSetup: true,
      message: last instanceof Error && last.message ? last.message : message,
    });
  }
  throw Object.assign(new Error(message), { graphSetup: true });
}

async function invokeGraphCrmProxy(graphUrl: string, method: string): Promise<unknown> {
  const fn = graphProxyFunctionName();
  if (!fn) {
    throw Object.assign(new Error("Graph CRM proxy function is not configured."), { graphSetup: true });
  }
  const args = { httpMethod: String(method || "GET").toUpperCase(), graphUrl: String(graphUrl || "").trim() };
  return executeGraphCrmProxyFunction(fn, args);
}

function bytesFromGraphProxyPayload(data: unknown): Uint8Array | null {
  if (data instanceof Uint8Array) return data;
  if (typeof data === "string") {
    const trimmed = data.trim();
    if (!trimmed || trimmed.startsWith("{") || trimmed.startsWith("[")) return null;
    return new TextEncoder().encode(data);
  }
  const rec = asRecord(data);
  const encoded = rec && (rec.contentBytes || rec.content || rec.value);
  if (typeof encoded === "string" && encoded.length) {
    try {
      const binary = atob(encoded.replace(/\s+/g, ""));
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
      return bytes;
    } catch {
      return new TextEncoder().encode(encoded);
    }
  }
  return null;
}

/**
 * Mail path: ZOHO.CRM.API.getOrgVariable("graph") → Azure client-credentials JWT → Graph.
 * External hosting: CRM function in config (__CARRIER_GRAPH_FUNCTION__) → Deluge invokeurl Graph.
 * Try browser fetch first (often CORS). Then zdbconnection POST token with param_type 1
 * (form body, clean URL). Graph GET with Bearer JWT. Never a CRM function or PC.
 */
export async function invokeGraph(request: ConnectionRequest): Promise<unknown> {
  const url = String(request.url || "");
  if (!/graph\.microsoft\.com/i.test(url)) {
    throw new Error("invokeGraph is only for Microsoft Graph URLs.");
  }
  if (skipZdbConnection() || graphProxyFunctionName()) {
    await waitForCrmUsersBootstrap();
  }
  const method = request.method || "GET";
  if (graphProxyFunctionName() && !pagesPublishedGraphReady()) {
    return invokeGraphCrmProxy(url, method);
  }
  if (skipZdbConnection() && !pagesPublishedGraphReady() && !loadGraphFromPagesBootstrap()) {
    throw Object.assign(new Error(EXTERNAL_GRAPH_SETUP_BANNER), { graphSetup: true });
  }
  const token = await getAzureAccessToken();
  const browser = await graphFetchBrowser(url, method, token, request.body);
  if (browser !== undefined) return browser;
  if (skipZdbConnection()) {
    throw Object.assign(
      new Error("Graph API call was blocked in the browser (CORS). Republish Pages or add carrier_graph_proxy in CRM."),
      { graphSetup: true, graphCors: true },
    );
  }
  return graphFetchConnection(url, method, token, request.body);
}

/** Raw MIME for /$value — do not JSON-parse the body. */
export async function invokeGraphRaw(url: string): Promise<Uint8Array> {
  if (!/graph\.microsoft\.com/i.test(url)) {
    throw new Error("invokeGraph is only for Microsoft Graph URLs.");
  }
  if (skipZdbConnection() || graphProxyFunctionName()) {
    await waitForCrmUsersBootstrap();
  }
  if (graphProxyFunctionName() && !pagesPublishedGraphReady()) {
    const payload = await invokeGraphCrmProxy(url, "GET");
    const bytes = bytesFromGraphProxyPayload(payload);
    if (bytes) return bytes;
    throw new Error("Could not download the email as .eml.");
  }
  if (skipZdbConnection() && !pagesPublishedGraphReady() && !loadGraphFromPagesBootstrap()) {
    throw Object.assign(new Error(EXTERNAL_GRAPH_SETUP_BANNER), { graphSetup: true });
  }
  const token = await getAzureAccessToken();
  try {
    const res = await withGraphHopTimeout(
      fetch(url, {
        method: "GET",
        headers: {
          Authorization: `Bearer ${token}`,
          Accept: "message/rfc822, application/octet-stream, text/plain, */*",
        },
      }),
      "browser GET graph.microsoft.com/$value",
    );
    if (!res.ok) {
      const data = parseMaybeJson(await res.text());
      const err = asRecord(asRecord(data)?.error) || asRecord(data);
      throw Object.assign(new Error(String(err?.message || `Graph failed (${res.status})`)), {
        status: res.status,
        graph: err || data,
      });
    }
    return new Uint8Array(await res.arrayBuffer());
  } catch (err) {
    if (isGraphHopTimeout(err)) throw err;
    if (!isBrowserBlocked(err)) throw err;
    console.warn("Browser Graph MIME fetch blocked (CORS or network); trying zdbconnection");
  }
  const fallback = await graphFetchConnection(url, "GET", token);
  if (fallback instanceof Uint8Array) return fallback;
  if (typeof fallback === "string") {
    const trimmed = fallback.trim();
    if (!trimmed || trimmed.startsWith("{") || trimmed.startsWith("[")) {
      throw new Error("Could not download the email as .eml.");
    }
    return new TextEncoder().encode(fallback);
  }
  const rec = asRecord(fallback);
  const encoded = rec && (rec.contentBytes || rec.content || rec.value);
  if (typeof encoded === "string" && encoded.length && !encoded.trim().startsWith("{")) {
    try {
      const binary = atob(encoded.replace(/\s+/g, ""));
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
      return bytes;
    } catch {
      return new TextEncoder().encode(encoded);
    }
  }
  throw new Error("Could not download the email as .eml.");
}

function extractOrgVariablePayload(data: unknown, name = GRAPH_ORG_VARIABLE): unknown {
  if (data == null) return null;
  if (isBareInvalidData(data) || isFailedOrgVariableResult(data)) return null;
  if (typeof data === "string") return parseMaybeJson(data);
  const root = asRecord(data);
  if (!root) return data;
  const success = asRecord(root.Success) || asRecord(root.success);
  if (success) {
    const content = success.Content ?? success.content ?? success.value;
    const contentRec = asRecord(content);
    if (contentRec && contentRec[name] != null) {
      const entry = asRecord(contentRec[name]);
      return entry?.value ?? entry?.Content ?? entry?.content ?? contentRec[name];
    }
    return typeof content === "string" ? parseMaybeJson(content) : content;
  }
  if ("Content" in root || "content" in root) {
    const content = root.Content ?? root.content;
    return typeof content === "string" ? parseMaybeJson(content) : content;
  }
  return root;
}

function trimOrgVariableScalar(value: string): string {
  let text = String(value || "").replace(/^\uFEFF/, "").replace(/\r\n/g, "\n");
  text = text.replace(/^[\s\n]+|[\s\n]+$/g, "");
  if (
    ((text.startsWith('"') && text.endsWith('"')) || (text.startsWith("'") && text.endsWith("'"))) &&
    text.length >= 2
  ) {
    text = text.slice(1, -1).replace(/^[\s\n]+|[\s\n]+$/g, "");
  }
  return text.replace(/\n+/g, "").trim();
}

function asOrgVariableText(value: unknown, name: string): string {
  if (value == null) return "";
  if (typeof value === "number" || typeof value === "boolean") return String(value);
  if (typeof value === "string") {
    const trimmed = trimOrgVariableScalar(value);
    if (!trimmed) return "";
    if (name === AZURE_SAS_ORG_VARIABLE || looksLikeSasToken(trimmed)) {
      return trimmed;
    }
    const parsed = parseMaybeJson(trimmed);
    if (typeof parsed === "string") return trimOrgVariableScalar(parsed);
    if (parsed !== trimmed) return asOrgVariableText(parsed, name);
    return trimmed;
  }
  const rec = asRecord(value);
  if (!rec) return "";
  if (rec[name] != null) return asOrgVariableText(rec[name], name);
  return asOrgVariableText(rec.value ?? rec.Value ?? rec.Content ?? rec.content, name);
}

function parseGraphOauthJson(raw: unknown): GraphOauthConfig | null {
  let value: unknown = raw;
  if (typeof value === "string") value = parseMaybeJson(value);
  const rec = asRecord(value);
  if (!rec) return null;
  if (!rec.tenant_id && !rec.client_id && (rec.Content != null || rec.content != null)) {
    return parseGraphOauthJson(rec.Content ?? rec.content);
  }
  const nested = asRecord(rec.Success) || asRecord(rec.success);
  if (nested && (nested.Content != null || nested.content != null)) {
    return parseGraphOauthJson(nested.Content ?? nested.content);
  }
  const tenantId = String(rec.tenant_id || rec.tenantId || "").trim();
  const clientId = String(rec.client_id || rec.clientId || "").trim();
  const clientSecret = String(rec.client_secret || rec.clientSecret || "").trim();
  if (!tenantId || !clientId) return null;
  return {
    tenant_id: tenantId,
    client_id: clientId,
    client_secret: clientSecret,
    scope: String(rec.scope || "https://graph.microsoft.com/.default").trim(),
    grant_type: String(rec.grant_type || rec.grantType || "client_credentials").trim(),
  };
}

function orgVariableAttempts(name: string): Array<{ label: string; arg: string | { apiKeys: string[] } }> {
  const attempts: Array<{ label: string; arg: string | { apiKeys: string[] } }> = [
    { label: `ZOHO.CRM.API.getOrgVariable("${name}")`, arg: name },
    { label: `ZOHO.CRM.API.getOrgVariable({ apiKeys: ["${name}"] })`, arg: { apiKeys: [name] } },
  ];
  if (name === GRAPH_ORG_VARIABLE) {
    attempts.push({ label: 'ZOHO.CRM.API.getOrgVariable("Graph")', arg: "Graph" });
    attempts.push({
      label: 'ZOHO.CRM.API.getOrgVariable({ apiKeys: ["Graph"] })',
      arg: { apiKeys: ["Graph"] },
    });
  }
  const aliases =
    name === ZOHO_CLIENT_ID_ORG_VARIABLE
      ? ZOHO_CLIENT_ID_ORG_VARIABLE_ALIASES
      : name === ZOHO_CLIENT_SECRET_ORG_VARIABLE
        ? ZOHO_CLIENT_SECRET_ORG_VARIABLE_ALIASES
        : name === ZOHO_REFRESH_TOKEN_ORG_VARIABLE
          ? ZOHO_REFRESH_TOKEN_ORG_VARIABLE_ALIASES
          : name === ZOHO_OAUTH_ORG_VARIABLE
            ? ["Zoho"]
            : [];
  for (const alias of aliases) {
    attempts.push({ label: `ZOHO.CRM.API.getOrgVariable("${alias}")`, arg: alias });
    attempts.push({
      label: `ZOHO.CRM.API.getOrgVariable({ apiKeys: ["${alias}"] })`,
      arg: { apiKeys: [alias] },
    });
  }
  return attempts;
}

function isFailedOrgVariableResult(result: unknown): boolean {
  const rec = asRecord(result);
  if (!rec) return false;
  if (rec.Error != null || (typeof rec.error === "string" && rec.error)) return true;
  const status = String(rec.status || "").toLowerCase();
  if (status === "error" || status === "false") return true;
  if (isBareInvalidData(rec)) return true;
  return false;
}

async function fetchOrgVariableFromSdk(name: string): Promise<unknown> {
  const getOrg = getSdk()?.CRM?.API?.getOrgVariable;
  if (!getOrg) return null;
  for (const attempt of orgVariableAttempts(name)) {
    try {
      const result = await getOrg(attempt.arg);
      if (isFailedOrgVariableResult(result)) {
        console.warn(`${attempt.label} returned error; trying remaining org variable hops`, redactSecrets(result));
        continue;
      }
      if (result != null) return result;
    } catch (thrown) {
      console.warn(`${attempt.label} failed; trying remaining org variable hops`, redactSecrets(thrown));
    }
  }
  return null;
}

function pickCrmVariableValue(list: unknown, name: string): unknown {
  const rec = asRecord(list);
  const variables = Array.isArray(rec?.variables)
    ? rec.variables
    : Array.isArray(rec?.data)
      ? rec.data
      : Array.isArray(list)
        ? list
        : [];
  const wanted = name.toLowerCase();
  for (const item of variables) {
    const row = asRecord(item);
    if (!row) continue;
    const apiName = String(row.api_name || row.apiName || row.name || "").toLowerCase();
    if (apiName === wanted) return row.value ?? row.Value ?? row.content ?? row.Content;
  }
  return null;
}

/** Zoho CRM only. Never used for Microsoft hosts. */
async function fetchOrgVariableFromCrmApi(name: string): Promise<unknown> {
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/settings/variables`,
      method: "GET",
    });
    return pickCrmVariableValue(result, name);
  } catch (err) {
    console.warn("zdbconnection variables list failed; continuing without it", redactSecrets(err));
    return null;
  }
}

let cachedGraphOauth: GraphOauthConfig | null | undefined;

/**
 * Load CRM Organization Variable `graph` (JSON OAuth settings).
 * Primary: ZOHO.CRM.API.getOrgVariable("graph") → Success.Content.
 * Never logs client_secret. Does not tell the user to create the variable.
 */
export async function loadGraphOrgVariable(): Promise<GraphOauthConfig | null> {
  if (cachedGraphOauth !== undefined) return cachedGraphOauth;
  try {
    const pagesBoot = loadGraphFromPagesBootstrap();
    if (pagesBoot) {
      cachedGraphOauth = pagesBoot;
      if (!quietOAuthLogs()) console.log("[graph-oauth] config from Pages publish (CRM org variable graph via Zoho API)");
      return pagesBoot;
    }
    await initZohoWidget();
    const sdkRaw = await fetchOrgVariableFromSdk(GRAPH_ORG_VARIABLE);
    let parsed = parseGraphOauthJson(extractOrgVariablePayload(sdkRaw, GRAPH_ORG_VARIABLE));
    if (!parsed) {
      const crmRaw = await fetchOrgVariableFromCrmApi(GRAPH_ORG_VARIABLE);
      parsed = parseGraphOauthJson(extractOrgVariablePayload(crmRaw, GRAPH_ORG_VARIABLE) ?? crmRaw);
    }
    cachedGraphOauth = parsed;
    if (parsed) {
      console.log('ZOHO.CRM.API.getOrgVariable("graph")', {
        tenant_id: parsed.tenant_id,
        client_id: parsed.client_id,
        has_client_secret: Boolean(parsed.client_secret),
      });
    } else {
      console.warn('getOrgVariable("graph") did not parse');
    }
    return parsed;
  } catch (err) {
    console.warn('getOrgVariable("graph") failed', redactSecrets(err));
    cachedGraphOauth = null;
    return null;
  }
}

function parseZohoOauthJson(raw: unknown): ZohoOauthConfig | null {
  let value: unknown = raw;
  if (typeof value === "string") value = parseMaybeJson(value);
  const rec = asRecord(value);
  if (!rec) return null;
  if (!rec.client_id && (rec.Content != null || rec.content != null)) {
    return parseZohoOauthJson(rec.Content ?? rec.content);
  }
  const nested = asRecord(rec.Success) || asRecord(rec.success);
  if (nested && (nested.Content != null || nested.content != null)) {
    return parseZohoOauthJson(nested.Content ?? nested.content);
  }
  const clientId = String(
    rec.client_id || rec.clientId || rec.ZOHO_CLIENT_ID || rec.ZOHOCLIENT_ID || rec[ZOHO_CLIENT_ID_ORG_VARIABLE] || "",
  ).trim();
  const clientSecret = String(
    rec.client_secret || rec.clientSecret || rec.ZOHO_CLIENT_SECRET || rec.ZOHOCLIENT_SECRET || rec[ZOHO_CLIENT_SECRET_ORG_VARIABLE] || "",
  ).trim();
  const refreshToken = String(
    rec.refresh_token || rec.refreshToken || rec.ZOHO_REFRESH_TOKEN || rec.ZOHOREFRESHTOKEN || rec[ZOHO_REFRESH_TOKEN_ORG_VARIABLE] || "",
  ).trim();
  if (!clientId || !clientSecret || !refreshToken) return null;
  const issuedAt = Number(rec.issued_at || rec.issuedAt || 0);
  const expiresAt = Number(rec.access_token_expires_at || rec.accessTokenExpiresAt || 0);
  const accessToken = String(rec.access_token || rec.accessToken || "").trim();
  return {
    client_id: clientId,
    client_secret: clientSecret,
    refresh_token: refreshToken,
    accounts_url: trimSlash(String(rec.accounts_url || rec.accountsUrl || rec.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com")),
    api_url: trimSlash(String(rec.api_url || rec.apiUrl || rec.ZOHO_API_URL || zohoApiBase())),
    access_token: accessToken || undefined,
    access_token_expires_at: expiresAt || (issuedAt > 0 ? issuedAt + 50 * 60 * 1000 : 0) || undefined,
  };
}

function trimSlash(value: string): string {
  return value.replace(/\/+$/, "");
}

let cachedZohoOauth: ZohoOauthConfig | null | undefined;
let cachedZohoBearer = "";
let cachedZohoBearerExpiresAt = 0;
let cachedZohoApi = "";

function looksLikeZohoOauthId(value: string): boolean {
  return /^1000\./.test(String(value || "").trim()) && String(value).trim().length >= 20;
}

function getAppConfigFunctionUrl(): string {
  const url = new URL(GETAPPCONFIG_FUNCTION_URL);
  url.searchParams.set("auth_type", "apikey");
  url.searchParams.set("zapikey", GETAPPCONFIG_ZAPIKEY);
  url.searchParams.set("variableName", GETAPPCONFIG_VARIABLE_NAME);
  return url.toString();
}

function parseAppConfigFunctionOutput(data: unknown): ZohoOauthConfig | null {
  const rec = asRecord(data);
  const details = asRecord(rec?.details) || asRecord(rec?.Details);
  return (
    parseZohoOauthJson(details?.output ?? details?.Output) ||
    parseZohoOauthJson(rec?.output) ||
    parseZohoOauthJson(data)
  );
}

function getClaimPdfFilesExecuteUrl(claimNumbers: string): string {
  const url = new URL(GET_CLAIM_PDF_FILES_FUNCTION_URL);
  url.searchParams.set("auth_type", "apikey");
  url.searchParams.set("zapikey", GETAPPCONFIG_ZAPIKEY);
  const claimNumbersArg = String(claimNumbers || "").trim();
  if (claimNumbersArg) url.searchParams.set("claimNumbers", claimNumbersArg);
  return url.toString();
}

function coerceClaimPdfFunctionItems(value: unknown): unknown[] {
  if (value == null) return [];
  if (Array.isArray(value)) return value;
  const rec = asRecord(value);
  if (Array.isArray(rec?.attachments)) return rec.attachments as unknown[];
  if (typeof value === "string") {
    const text = value.trim();
    if (!text) return [];
    const tryParse = (raw: string): unknown[] | null => {
      try {
        const parsed = JSON.parse(raw) as unknown;
        return coerceClaimPdfFunctionItems(parsed);
      } catch {
        return null;
      }
    };
    let items = tryParse(text);
    if (items?.length) return items;
    if (text.startsWith("{") && text.includes("},{")) {
      items = tryParse(`[${text}]`);
      if (items?.length) return items;
    }
    if (/^[\[{]/.test(text)) {
      items = tryParse(text);
      if (items?.length) return items;
    }
    return [];
  }
  if (rec) return [value];
  return [];
}

function oversizeClaimsFromRawJson(text: string): string[] {
  if (!/"contentType"\s*:\s*"error"/i.test(text)) return [];
  const claims: string[] = [];
  const re = /"name"\s*:\s*"?(\d{5,})"?/gi;
  let match: RegExpExecArray | null;
  while ((match = re.exec(text))) {
    const claim = match[1];
    if (claim) claims.push(claim);
  }
  return claims;
}

function crmFunctionOutputPayload(data: unknown): unknown {
  const seen = new Set<unknown>();
  const queue: unknown[] = [data];
  while (queue.length) {
    const current = queue.shift();
    if (current == null || seen.has(current)) continue;
    seen.add(current);
    if (typeof current === "string") {
      const items = coerceClaimPdfFunctionItems(current);
      if (items.length) return items;
      const parsed = parseMaybeJson(current);
      if (parsed !== current) queue.push(parsed);
      continue;
    }
    const rec = asRecord(current);
    if (!rec) continue;
    const contentType = String(rec.contentType || rec.content_type || "").trim().toLowerCase();
    const directBytes = rec.contentBytes ?? rec.content_bytes;
    if (rec.name != null && directBytes != null && directBytes !== "" && contentType !== "error") return rec;
    const details = asRecord(rec.details) || asRecord(rec.Details);
    const output = details?.output ?? details?.Output ?? rec.output ?? rec.Output;
    if (output != null && output !== "") {
      const items = coerceClaimPdfFunctionItems(output);
      if (items.length) return items;
      const parsed = parseMaybeJson(output);
      const fromParsed = coerceClaimPdfFunctionItems(parsed);
      if (fromParsed.length) return fromParsed;
      if (typeof output === "string") return output;
    }
    for (const key of ["details", "Details", "statusMessage", "statusInfo", "body", "data", "output", "response"]) {
      if (rec[key] != null) queue.push(rec[key]);
    }
  }
  return data;
}

export type ClaimPdfFunctionParse = {
  attachments: ReplyAttachment[];
  oversizeClaimNumbers: string[];
};

function claimNumberFromFunctionAttachmentName(name: unknown): string {
  const raw = String(name ?? "").trim();
  if (!raw) return "";
  if (/^\d+$/.test(raw)) return raw;
  const fromPdf = raw.replace(/\.pdf$/i, "").trim();
  return fromPdf || raw;
}

function claimPdfOversizeFromFunctionItem(item: unknown): string {
  const rec = asRecord(item);
  if (!rec) return "";
  const contentType = String(rec.contentType || rec.content_type || "").trim().toLowerCase();
  if (contentType !== "error") return "";
  return claimNumberFromFunctionAttachmentName(rec.name ?? rec.Name);
}

function attachmentFromClaimPdfMap(item: unknown): ReplyAttachment | null {
  const rec = asRecord(item);
  if (!rec) return null;
  const contentTypeRaw = String(rec.contentType || rec.content_type || "").trim();
  if (/^error$/i.test(contentTypeRaw)) return null;
  const name = String(rec.name || rec.Name || "").trim();
  const contentBytes = String(rec.contentBytes || rec.content_bytes || "").trim();
  if (!name || !contentBytes) return null;
  const contentType = contentTypeRaw || "application/pdf";
  const sizeRaw = rec.size ?? rec.Size;
  const size =
    typeof sizeRaw === "number" && !Number.isNaN(sizeRaw)
      ? sizeRaw
      : Math.max(0, Math.floor((contentBytes.replace(/\s+/g, "").length * 3) / 4));
  return { name, contentType, size, contentBytes };
}

function collectClaimPdfFunctionItems(payload: unknown): unknown[] {
  const coerced = coerceClaimPdfFunctionItems(payload);
  if (coerced.length) return coerced;
  if (payload != null && typeof payload === "object") return [payload];
  return [];
}

function parseGetClaimPdfFilesOutput(data: unknown): ClaimPdfFunctionParse {
  const oversize = new Set<string>();
  const attachments: ReplyAttachment[] = [];
  const candidates = [data, unwrapInvokeResult(data)];
  for (const candidate of candidates) {
    const payload = crmFunctionOutputPayload(candidate);
    const list = collectClaimPdfFunctionItems(payload);
    for (const item of list) {
      const oversizeClaim = claimPdfOversizeFromFunctionItem(item);
      if (oversizeClaim) {
        oversize.add(oversizeClaim);
        continue;
      }
      const att = attachmentFromClaimPdfMap(item);
      if (att) attachments.push(att);
    }
    if (attachments.length || oversize.size) {
      return { attachments, oversizeClaimNumbers: [...oversize] };
    }
    const singleOversize = claimPdfOversizeFromFunctionItem(payload);
    if (singleOversize) oversize.add(singleOversize);
    const single = attachmentFromClaimPdfMap(payload);
    if (single) attachments.push(single);
    if (attachments.length || oversize.size) {
      return { attachments, oversizeClaimNumbers: [...oversize] };
    }
    const raw = compactJson(candidate);
    for (const claim of oversizeClaimsFromRawJson(raw)) oversize.add(claim);
    if (oversize.size) return { attachments: [], oversizeClaimNumbers: [...oversize] };
  }
  return { attachments: [], oversizeClaimNumbers: [] };
}

export function formatClaimPdfOversizeNote(claimNumbers: string[]): string {
  const unique = [...new Set(claimNumbers.map((value) => String(value || "").trim()).filter(Boolean))];
  if (!unique.length) {
    return "One or more claim PDFs were not attached because they exceed the size limit for automatic download. Please attach them manually.";
  }
  const list = unique.join(", ");
  if (unique.length === 1) {
    return `The claim PDF for ${list} was not attached because the file is too large for automatic download. Please attach it manually.`;
  }
  return `Claim PDFs for ${list} were not attached because those files are too large for automatic download. Please attach them manually.`;
}

export function formatClaimPdfMissingNote(claimNumbers: string[]): string {
  const unique = [...new Set(claimNumbers.map((value) => String(value || "").trim()).filter(Boolean))];
  if (!unique.length) {
    return "Claim PDFs could not be attached automatically. Please attach them manually below.";
  }
  const list = unique.join(", ");
  if (unique.length === 1) {
    return `We could not attach the claim PDF for ${list}. Please attach it manually below.`;
  }
  return `We could not attach claim PDFs for ${list}. Please attach them manually below.`;
}

function mergeClaimPdfFunctionParses(parts: ClaimPdfFunctionParse[]): ClaimPdfFunctionParse {
  const attachments: ReplyAttachment[] = [];
  const oversize = new Set<string>();
  const seenNames = new Set<string>();
  for (const part of parts) {
    for (const claim of part.oversizeClaimNumbers) oversize.add(claim);
    for (const att of part.attachments) {
      const key = att.name.toLowerCase();
      if (seenNames.has(key)) continue;
      seenNames.add(key);
      attachments.push(att);
    }
  }
  return { attachments, oversizeClaimNumbers: [...oversize] };
}

function splitClaimNumbersArg(claimNumbers: string): string[] {
  return [...new Set(String(claimNumbers || "").split(/[\s,;]+/).map((value) => value.trim()).filter(Boolean))];
}

function finalizeClaimPdfHop(hop: string, result: unknown): ClaimPdfFunctionParse {
  const parsed = parseGetClaimPdfFilesOutput(result);
  if (parsed.attachments.length) {
    console.log(`getclaimpdffiles ok via ${hop}`, parsed.attachments.map((item) => item.name).join(", "));
  }
  if (parsed.oversizeClaimNumbers.length) {
    console.warn(`getclaimpdffiles oversize via ${hop}`, parsed.oversizeClaimNumbers.join(", "));
  }
  return parsed;
}

function claimPdfParseReady(parsed: ClaimPdfFunctionParse): boolean {
  return parsed.attachments.length > 0 || parsed.oversizeClaimNumbers.length > 0;
}

async function loadClaimPdfAttachmentsFromCrmFunctionOne(claimNumber: string): Promise<ClaimPdfFunctionParse> {
  const claim = String(claimNumber || "").trim();
  const empty: ClaimPdfFunctionParse = { attachments: [], oversizeClaimNumbers: [] };
  if (!claim) return empty;
  const url = getClaimPdfFilesExecuteUrl(claim);
  const timeout = CLAIM_PDF_FUNCTION_TIMEOUT_MS;

  const runHop = async (label: string, run: () => Promise<unknown>): Promise<ClaimPdfFunctionParse> => {
    try {
      const result = await withSdkTimeout(run(), label, timeout);
      return finalizeClaimPdfHop(label, result);
    } catch (error) {
      console.warn(`${label} getclaimpdffiles failed`, claim, redactSecrets(error));
      return empty;
    }
  };

  const httpGet = getSdk()?.CRM?.HTTP?.get;
  if (typeof httpGet === "function") {
    const viaHttp = await runHop(`HTTP.get getclaimpdffiles ${claim}`, () => Promise.resolve(httpGet({ url })));
    if (claimPdfParseReady(viaHttp)) return viaHttp;
  }

  const viaZdb = await runHop(`zdbconnection getclaimpdffiles ${claim}`, () =>
    invokeConnection(zohoConnectionName(), {
      url,
      method: "GET",
      userAccess: false,
      timeoutMs: timeout,
    }),
  );
  if (claimPdfParseReady(viaZdb)) return viaZdb;

  return claimPdfParseReady(viaZdb) ? viaZdb : empty;
}

/** Calls CRM `getclaimpdffiles` (Deluge: zworkdrive download + base64 Graph attachments). */
export async function loadClaimPdfAttachmentsFromCrmFunction(claimNumbers: string): Promise<ClaimPdfFunctionParse> {
  const unique = splitClaimNumbersArg(claimNumbers);
  if (!unique.length) return { attachments: [], oversizeClaimNumbers: [] };
  const perClaimCap = CLAIM_PDF_FUNCTION_TIMEOUT_MS + 8_000;
  const batch = Promise.all(
    unique.map((claim) =>
      withSdkTimeout(loadClaimPdfAttachmentsFromCrmFunctionOne(claim), `getclaimpdffiles ${claim}`, perClaimCap).catch(
        () => ({ attachments: [], oversizeClaimNumbers: [] as string[] }),
      ),
    ),
  ).then((results) => mergeClaimPdfFunctionParses(results));
  try {
    return await withSdkTimeout(batch, `getclaimpdffiles batch ${unique.join(",")}`, CLAIM_PDF_BATCH_TIMEOUT_MS);
  } catch (error) {
    console.warn("getclaimpdffiles batch timed out", unique.join(", "), redactSecrets(error));
    return { attachments: [], oversizeClaimNumbers: [] };
  }
}

async function loadZohoOauthFromAppConfigFunction(): Promise<ZohoOauthConfig | null> {
  const url = getAppConfigFunctionUrl();
  const execute = getSdk()?.CRM?.FUNCTIONS?.execute;
  if (typeof execute === "function") {
    try {
      const result = await withWriteTimeout(
        Promise.resolve(
          execute(GETAPPCONFIG_FUNCTION_NAME, {
            arguments: JSON.stringify({ variableName: GETAPPCONFIG_VARIABLE_NAME }),
          }),
        ),
        "FUNCTIONS.execute getappconfigvariable",
      );
      const parsed = parseAppConfigFunctionOutput(unwrapInvokeResult(result) ?? result);
      if (parsed) return parsed;
    } catch (error) {
      console.warn("FUNCTIONS.execute getappconfigvariable failed", redactSecrets(error));
    }
  }
  try {
    const res = await withWriteTimeout(fetch(url), "getappconfigvariable");
    const parsed = parseAppConfigFunctionOutput(await res.json().catch(() => ({})));
    if (parsed) return parsed;
  } catch {
    console.warn("Browser getappconfigvariable blocked; trying widget HTTP / zdbconnection");
  }
  const httpGet = getSdk()?.CRM?.HTTP?.get;
  if (typeof httpGet === "function") {
    try {
      const result = await withWriteTimeout(
        Promise.resolve(httpGet({ url, params: { auth_type: "apikey", zapikey: GETAPPCONFIG_ZAPIKEY, variableName: GETAPPCONFIG_VARIABLE_NAME } })),
        "HTTP.get getappconfigvariable",
      );
      const parsed = parseAppConfigFunctionOutput(unwrapInvokeResult(result) ?? result);
      if (parsed) return parsed;
    } catch (error) {
      console.warn("ZOHO.CRM.HTTP.get getappconfigvariable failed", redactSecrets(error));
    }
  }
  try {
    const data = await invokeConnection(zohoConnectionName(), { url, method: "GET", userAccess: false });
    return parseAppConfigFunctionOutput(data);
  } catch (error) {
    console.warn("zdbconnection getappconfigvariable failed", redactSecrets(error));
    return null;
  }
}

function zohoOauthFromNamedValues(clientId: string, clientSecret: string, refreshToken: string): ZohoOauthConfig | null {
  if (!clientId || !clientSecret || !refreshToken) return null;
  if (!looksLikeZohoOauthId(clientId) || !looksLikeZohoOauthId(refreshToken) || clientSecret.length < 16) return null;
  return {
    client_id: clientId,
    client_secret: clientSecret,
    refresh_token: refreshToken,
    accounts_url: "https://accounts.zoho.com",
    api_url: zohoApiBase(),
  };
}

async function loadZohoOauthFromNamedVars(): Promise<ZohoOauthConfig | null> {
  const names = [ZOHO_CLIENT_ID_ORG_VARIABLE, ZOHO_CLIENT_SECRET_ORG_VARIABLE, ZOHO_REFRESH_TOKEN_ORG_VARIABLE];
  const getOrg = getSdk()?.CRM?.API?.getOrgVariable;
  if (typeof getOrg === "function") {
    try {
      const batch = await getOrg({ apiKeys: names });
      if (!isFailedOrgVariableResult(batch) && batch != null) {
        const parsed = zohoOauthFromNamedValues(
          asOrgVariableText(extractOrgVariablePayload(batch, names[0]) ?? batch, names[0]),
          asOrgVariableText(extractOrgVariablePayload(batch, names[1]) ?? batch, names[1]),
          asOrgVariableText(extractOrgVariablePayload(batch, names[2]) ?? batch, names[2]),
        );
        if (parsed) return parsed;
      }
    } catch (err) {
      console.warn("getOrgVariable Zoho OAuth batch failed; trying one name at a time", redactSecrets(err));
    }
  }
  const [clientId, clientSecret, refreshToken] = await Promise.all(names.map((name) => loadNamedOrgVariableString(name)));
  return zohoOauthFromNamedValues(clientId, clientSecret, refreshToken);
}

async function loadZohoOauthFromJsonFallback(): Promise<ZohoOauthConfig | null> {
  const sdkRaw = await fetchOrgVariableFromSdk(ZOHO_OAUTH_ORG_VARIABLE);
  let parsed = parseZohoOauthJson(extractOrgVariablePayload(sdkRaw, ZOHO_OAUTH_ORG_VARIABLE));
  if (!parsed) {
    const crmRaw = await fetchOrgVariableFromCrmApi(ZOHO_OAUTH_ORG_VARIABLE);
    parsed = parseZohoOauthJson(extractOrgVariablePayload(crmRaw, ZOHO_OAUTH_ORG_VARIABLE) ?? crmRaw);
  }
  return parsed;
}

function loadZohoOauthFromPagesBootstrap(): ZohoOauthConfig | null {
  if (!skipZdbConnection()) return null;
  const boot = readPagesZohoOauthBootstrap();
  if (!boot) return null;
  return parseZohoOauthJson(boot);
}

export async function loadZohoOauthConfig(): Promise<ZohoOauthConfig | null> {
  if (cachedZohoOauth !== undefined) return cachedZohoOauth;
  try {
    const pagesBoot = loadZohoOauthFromPagesBootstrap();
    if (pagesBoot) {
      cachedZohoOauth = pagesBoot;
      if (!quietOAuthLogs()) console.log("[zoho-oauth] credentials loaded from Pages bootstrap (not getOrgVariable)");
      return pagesBoot;
    }
    await initZohoWidget();
    const fromFunction = await loadZohoOauthFromAppConfigFunction();
    const named = fromFunction ? null : await loadZohoOauthFromNamedVars();
    const json = fromFunction || named ? null : await loadZohoOauthFromJsonFallback();
    const parsed = fromFunction || named || json;
    if (parsed && !parsed.access_token && json?.access_token) {
      parsed.access_token = json.access_token;
      parsed.access_token_expires_at = json.access_token_expires_at;
    }
    cachedZohoOauth = parsed;
    if (parsed && !quietOAuthLogs()) {
      console.log("getappconfigvariable Zoho_token_parameters", {
        ZOHO_CLIENT_ID: Boolean(parsed.client_id),
        ZOHO_CLIENT_SECRET: Boolean(parsed.client_secret),
        ZOHO_REFRESH_TOKEN: Boolean(parsed.refresh_token),
      });
    } else {
      console.warn("getOrgVariable ZOHO_CLIENT_ID / ZOHO_CLIENT_SECRET / ZOHO_REFRESH_TOKEN did not parse");
    }
    return parsed;
  } catch (err) {
    console.warn("getOrgVariable Zoho OAuth failed", redactSecrets(err));
    cachedZohoOauth = null;
    return null;
  }
}

function zohoTokenForm(oauth: ZohoOauthConfig): Record<string, string> {
  return {
    refresh_token: oauth.refresh_token,
    client_id: oauth.client_id,
    client_secret: oauth.client_secret,
    grant_type: "refresh_token",
  };
}

function zohoTokenUrl(oauth: ZohoOauthConfig): string {
  return `${oauth.accounts_url}/oauth/v2/token`;
}

function zohoTokenQueryUrl(oauth: ZohoOauthConfig): string {
  return `${zohoTokenUrl(oauth)}?${new URLSearchParams(zohoTokenForm(oauth)).toString()}`;
}

function zohoTokenHopError(lastError: unknown): Error {
  const blob = `${lastError instanceof Error ? lastError.message : ""} ${compactJson(lastError)}`;
  if (/whitelist|white.?listed|not allowed|untrusted|accounts\.zoho/i.test(blob)) {
    return new Error(
      skipZdbConnection()
        ? "Could not reach accounts.zoho.com to mint Zoho-oauthtoken. Use ZOHO.CRM.HTTP from the CRM web tab or set org variables ZOHO_CLIENT_ID / ZOHO_CLIENT_SECRET / ZOHO_REFRESH_TOKEN."
        : "Could not reach accounts.zoho.com to generate a Zoho bearer token. Allow accounts.zoho.com on connection zdbconnection.",
    );
  }
  if (/invalid_client|invalid_code|invalid_grant/i.test(blob)) {
    return new Error("Zoho rejected ZOHO_CLIENT_ID / ZOHO_CLIENT_SECRET / ZOHO_REFRESH_TOKEN.");
  }
  return new Error("Could not generate a Zoho bearer token from ZOHO_CLIENT_ID / ZOHO_CLIENT_SECRET / ZOHO_REFRESH_TOKEN.");
}

async function fetchZohoBearerBrowser(oauth: ZohoOauthConfig): Promise<string | null> {
  const form = new URLSearchParams(zohoTokenForm(oauth)).toString();
  for (const url of [zohoTokenUrl(oauth), zohoTokenQueryUrl(oauth)]) {
    try {
      const res = await withWriteTimeout(
        fetch(url, {
          method: "POST",
          headers: { "Content-Type": "application/x-www-form-urlencoded" },
          body: url.includes("?") ? undefined : form,
        }),
        "Zoho OAuth token",
      );
      const token = pickAccessToken(await res.json().catch(() => ({})));
      if (token) return token;
    } catch {
      console.warn("Browser Zoho token fetch blocked; trying widget HTTP / zdbconnection");
    }
  }
  return null;
}

async function fetchZohoBearerViaConnection(oauth: ZohoOauthConfig): Promise<string | null> {
  const fields = zohoTokenForm(oauth);
  const formString = new URLSearchParams(fields).toString();
  const tokenUrl = zohoTokenUrl(oauth);
  const owner = { userAccess: false as const };
  const attempts: ConnectionRequest[] = [
    {
      url: tokenUrl,
      method: "POST",
      type: "POST",
      param_type: 1,
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      parameters: fields,
      include_authorization: false,
      ...owner,
    },
    {
      url: tokenUrl,
      method: "POST",
      param_type: 1,
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      parameters: formString,
      include_authorization: false,
      ...owner,
    },
    { url: zohoTokenQueryUrl(oauth), method: "POST", include_authorization: false, ...owner },
  ];
  for (const request of attempts) {
    try {
      const token = pickAccessToken(await invokeConnection(zohoConnectionName(), request));
      if (token) return token;
    } catch (error) {
      console.warn("zdbconnection Zoho token failed", redactSecrets(error));
    }
  }
  return null;
}

async function fetchZohoBearerViaHttp(oauth: ZohoOauthConfig): Promise<string | null> {
  const fields = zohoTokenForm(oauth);
  const form = new URLSearchParams(fields).toString();
  const requests: ConnectionRequest[] = [
    {
      url: zohoTokenUrl(oauth),
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      parameters: fields,
      jsonBody: fields,
    },
    { url: zohoTokenQueryUrl(oauth), method: "POST" },
    {
      url: zohoTokenUrl(oauth),
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      rawBody: form,
    },
  ];
  if (skipZdbConnection() && inCrmWidgetFrame()) {
    for (const request of requests) {
      try {
        const result = await invokeCrmViaSdkHttp(request);
        const token = pickAccessToken(unwrapInvokeResult(result) ?? result);
        if (token) return token;
      } catch (error) {
        console.warn("CRM.HTTP accounts token failed", redactSecrets(error));
      }
    }
  }
  const post = getSdk()?.CRM?.HTTP?.post;
  if (typeof post !== "function") return null;
  const payloads: Record<string, unknown>[] = [
    { url: zohoTokenUrl(oauth), params: fields, parameters: fields },
    { url: zohoTokenUrl(oauth), params: fields },
    { url: zohoTokenQueryUrl(oauth), params: {} },
    { url: zohoTokenUrl(oauth), headers: { "Content-Type": "application/x-www-form-urlencoded" }, body: form, parameters: form },
    { url: zohoTokenUrl(oauth), headers: { "Content-Type": "application/x-www-form-urlencoded" }, body: fields, parameters: fields },
  ];
  for (const payload of payloads) {
    try {
      const result = await withWriteTimeout(Promise.resolve(post(payload)), "Zoho HTTP.post token");
      const token = pickAccessToken(unwrapInvokeResult(result) ?? result);
      if (token) return token;
    } catch (error) {
      console.warn("ZOHO.CRM.HTTP.post token failed", redactSecrets(error));
    }
  }
  return null;
}

async function fetchZohoBearerViaInvokeUrl(oauth: ZohoOauthConfig): Promise<string | null> {
  for (const [url, parameters] of [
    [zohoTokenUrl(oauth), zohoTokenForm(oauth)] as const,
    [zohoTokenQueryUrl(oauth), {}] as const,
  ]) {
    try {
      const token = pickAccessToken(await invokeZdbInvokeUrl("POST", url, parameters));
      if (token) return token;
    } catch (error) {
      console.warn("zdbconnection invokeurl Zoho token failed", redactSecrets(error));
    }
  }
  return null;
}

function clearZohoBearerCache() {
  cachedZohoBearer = "";
  cachedZohoBearerExpiresAt = 0;
  cachedZohoApi = "";
}

export type ZohoAccessTokenLog = {
  /** Safe one-line summary (no secrets). */
  line: string;
  minted: boolean;
  hop: string;
  expiresIn: number | null;
  crmUsers?: number;
};

let zohoAccessTokenLog: ZohoAccessTokenLog | null = null;

function publishZohoAccessTokenLog(hop: string, minted: boolean, expiresIn: number | null, extra?: Partial<ZohoAccessTokenLog>) {
  const line = [
    "zoho_token",
    `hop=${hop}`,
    `minted=${minted ? "yes" : "no"}`,
    `expires_in=${expiresIn ?? "-"}`,
    "no_zdbconnection",
    extra?.crmUsers != null ? `crm_users=${extra.crmUsers}` : "",
  ]
    .filter(Boolean)
    .join(" ");
  zohoAccessTokenLog = { line, minted, hop, expiresIn, ...extra };
  if (!quietOAuthLogs()) console.info("[zoho-oauth]", line);
}

/** Last mint diagnostics for the widget footer / debug (tokens never included). */
export function readZohoAccessTokenLog(): ZohoAccessTokenLog | null {
  return zohoAccessTokenLog;
}

function isZohoBearerAuthFailure(err: unknown): boolean {
  const blob = `${err instanceof Error ? err.message : ""} ${compactJson(err)} ${compactJson(asRecord(err)?.zoho)}`;
  return /AUTHENTICATION_FAILURE|Authentication failed|INVALID_TOKEN|invalid oauth|Could not update this Deal with the Zoho bearer token/i.test(blob);
}

async function regenerateZohoBearerToken(oauth: ZohoOauthConfig): Promise<{ token: string; hop: string; expiresIn: number }> {
  if (skipZdbConnection() && inCrmWidgetFrame()) {
    try {
      await initZohoWidget();
    } catch (error) {
      console.warn("Zoho init before token mint", redactSecrets(error));
    }
  }
  const hops: Array<[string, () => Promise<string | null>]> = skipZdbConnection()
    ? [
        ["CRM.HTTP.accounts", () => fetchZohoBearerViaHttp(oauth)],
        ["browser", () => fetchZohoBearerBrowser(oauth)],
      ]
    : [
        ["CRM.HTTP", () => fetchZohoBearerViaHttp(oauth)],
        ["invokeurl", () => fetchZohoBearerViaInvokeUrl(oauth)],
        ["browser", () => fetchZohoBearerBrowser(oauth)],
        ["zdbconnection", () => fetchZohoBearerViaConnection(oauth)],
      ];
  for (const [hop, fetch] of hops) {
    const token = await fetch();
    if (token) return { token, hop, expiresIn: 3600 };
  }
  publishZohoAccessTokenLog("none", false, null);
  throw zohoTokenHopError(
    new Error("Could not generate a Zoho bearer token from ZOHO_CLIENT_ID / ZOHO_CLIENT_SECRET / ZOHO_REFRESH_TOKEN."),
  );
}

async function getZohoBearerToken(forceRefresh = false): Promise<{ token: string; api: string }> {
  if (!forceRefresh && cachedZohoBearer && cachedZohoBearerExpiresAt > Date.now() + 15_000) {
    if (!quietOAuthLogs()) console.log("[zoho] bearer from session cache");
    publishZohoAccessTokenLog("session-cache", true, Math.max(0, Math.floor((cachedZohoBearerExpiresAt - Date.now()) / 1000)));
    return { token: cachedZohoBearer, api: cachedZohoApi || zohoApiBase() };
  }
  const oauth = await loadZohoOauthConfig();
  if (!oauth) throw new Error("CRM Organization Variables ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, and ZOHO_REFRESH_TOKEN could not be read.");
  if (
    !forceRefresh &&
    oauth.access_token &&
    Number(oauth.access_token_expires_at || 0) > Date.now() + 15_000
  ) {
    cachedZohoBearer = oauth.access_token;
    cachedZohoApi = oauth.api_url;
    cachedZohoBearerExpiresAt = Number(oauth.access_token_expires_at);
    const ttl = Math.max(0, Math.floor((cachedZohoBearerExpiresAt - Date.now()) / 1000));
    publishZohoAccessTokenLog("pages-publish", true, ttl);
    if (!quietOAuthLogs()) console.log("[zoho] bearer from Pages publish bootstrap", `ttl=${ttl}s`);
    return { token: oauth.access_token, api: oauth.api_url };
  }
  const minted = await regenerateZohoBearerToken(oauth);
  cachedZohoBearer = minted.token;
  cachedZohoApi = oauth.api_url;
  cachedZohoBearerExpiresAt = Date.now() + 50 * 60 * 1000;
  publishZohoAccessTokenLog(minted.hop, true, minted.expiresIn);
  if (!quietOAuthLogs()) console.log("[zoho] bearer regenerated via refresh_token", `hop=${minted.hop}`);
  return { token: minted.token, api: oauth.api_url };
}

/** Mint Zoho-oauthtoken and probe CRM users API — logs only, safe for UI. */
export async function proveZohoApiAccessToken(): Promise<ZohoAccessTokenLog> {
  try {
    await initZohoWidget();
  } catch (error) {
    console.warn("proveZohoApiAccessToken init", redactSecrets(error));
  }
  await getZohoBearerToken(false);
  try {
    const result = await zohoRestWithBearer("/crm/v2/users", {
      query: { type: "ActiveUsers", per_page: "1" },
    });
    const count = extractCrmUsers(result).length;
    publishZohoAccessTokenLog(readZohoAccessTokenLog()?.hop || "bearer", true, readZohoAccessTokenLog()?.expiresIn ?? 3600, {
      crmUsers: count,
    });
    if (!quietOAuthLogs()) console.info("[zoho-api]", "GET /crm/v2/users", `http=200`, `sample=${count}`);
  } catch (err) {
    console.warn("[zoho-api] GET /crm/v2/users failed after token mint", redactSecrets(err));
  }
  return readZohoAccessTokenLog() ?? { line: "zoho_token minted=no", minted: false, hop: "none", expiresIn: null };
}

async function putDealWithBearerOnce(recordId: string, payload: Record<string, unknown>, forceRefresh = false): Promise<unknown> {
  const { token, api } = await getZohoBearerToken(forceRefresh);
  const url = `${api}/crm/v2/Deals/${encodeURIComponent(recordId)}`;
  const body = { data: [payload] };
  const headers = {
    Authorization: `Zoho-oauthtoken ${token}`,
    "Content-Type": "application/json",
  };
  try {
    const res = await withWriteTimeout(
      fetch(url, { method: "PUT", headers, body: JSON.stringify(body) }),
      "Zoho bearer Deal PUT",
    );
    const result = await res.json().catch(() => ({}));
    if (res.ok) return finishDealWrite(result, "zoho bearer");
    console.warn("Browser Zoho bearer PUT failed", res.status);
  } catch (error) {
    console.warn("Browser Zoho bearer PUT blocked; trying widget HTTP / zdbconnection", redactSecrets(error));
  }
  const httpPut = getSdk()?.CRM?.HTTP?.put;
  if (typeof httpPut === "function") {
    try {
      const result = await withWriteTimeout(
        Promise.resolve(
          httpPut({
            url,
            headers,
            body,
            parameters: body,
          }),
        ),
        "Zoho HTTP.put bearer",
      );
      return finishDealWrite(unwrapInvokeResult(result) ?? result, "zoho bearer HTTP.put");
    } catch (error) {
      console.warn("ZOHO.CRM.HTTP.put bearer failed; trying zdbconnection", redactSecrets(error));
    }
  }
  const result = await invokeConnection(zohoConnectionName(), {
    url,
    method: "PUT",
    jsonBody: body,
    headers,
    include_authorization: false,
    userAccess: false,
  });
  return finishDealWrite(result, "zoho bearer zdbconnection");
}

async function putDealWithBearer(recordId: string, payload: Record<string, unknown>): Promise<unknown> {
  try {
    return await putDealWithBearerOnce(recordId, payload);
  } catch (err) {
    if (!isZohoBearerAuthFailure(err)) throw err;
    clearZohoBearerCache();
    console.warn("[zoho] Deal PUT auth failed; regenerating bearer token and retrying once");
    return await putDealWithBearerOnce(recordId, payload, true);
  }
}

type AzureBlobSettings = {
  account: string;
  container: string;
  sasToken: string;
};

let cachedAzureBlob: AzureBlobSettings | null | undefined;

function azureOrgVarsMissingError(): Error {
  return Object.assign(new Error(AZURE_ORG_VARS_MISSING), {
    azureHelper: true,
    azureOrgVarsMissing: true,
  });
}

export async function loadNamedOrgVariableString(name: string): Promise<string> {
  await initZohoWidget();
  const sdkRaw = await fetchOrgVariableFromSdk(name);
  let value = asOrgVariableText(extractOrgVariablePayload(sdkRaw, name) ?? sdkRaw, name);
  if (!value) {
    const crmRaw = await fetchOrgVariableFromCrmApi(name);
    value = asOrgVariableText(extractOrgVariablePayload(crmRaw, name) ?? crmRaw, name);
  }
  return value;
}

/**
 * Load CRM org variables myAzureAccount / myAzureContainer / sasToken.
 * Same hop as graph: ZOHO.CRM.API.getOrgVariable, then CRM variables list.
 * Account/container fall back to prodzohofiles / claim-files. Never logs the SAS token.
 */
async function loadAzureBlobSettings(): Promise<AzureBlobSettings> {
  if (cachedAzureBlob) return cachedAzureBlob;
  try {
    const [account, container, sasToken] = await Promise.all([
      loadNamedOrgVariableString(AZURE_ACCOUNT_ORG_VARIABLE),
      loadNamedOrgVariableString(AZURE_CONTAINER_ORG_VARIABLE),
      loadNamedOrgVariableString(AZURE_SAS_ORG_VARIABLE),
    ]);
    const settings: AzureBlobSettings = {
      account: account || DEFAULT_AZURE_ACCOUNT,
      container: container || DEFAULT_AZURE_CONTAINER,
      sasToken,
    };
    console.log("ZOHO.CRM.API.getOrgVariable Azure blob", {
      myAzureAccount: settings.account,
      myAzureContainer: settings.container,
      sasToken: Boolean(sasToken),
    });
    if (account && container && sasToken) cachedAzureBlob = settings;
    return settings;
  } catch (err) {
    console.warn("getOrgVariable Azure blob failed", redactSecrets(err));
    return {
      account: DEFAULT_AZURE_ACCOUNT,
      container: DEFAULT_AZURE_CONTAINER,
      sasToken: "",
    };
  }
}

export async function loadAzureBlobOrgVariables(): Promise<AzureBlobSettings> {
  const settings = await loadAzureBlobSettings();
  if (!settings.sasToken) throw azureOrgVarsMissingError();
  return settings;
}

function isGraphVarMissing(err: unknown): boolean {
  const rec = asRecord(err);
  const code = String(rec?.code || asRecord(rec?.graph)?.code || "");
  const message =
    err instanceof Error
      ? err.message
      : typeof err === "string"
        ? err
        : compactJson(err);
  return (
    code === "GRAPH_VAR_MISSING" ||
    /GRAPH_VAR_MISSING|GRAPH_VARIABLES_MISSING/i.test(message) ||
    /organization variable named graph/i.test(message)
  );
}

function isRecordUpdatedMessage(value: unknown): boolean {
  const text = typeof value === "string" ? value : zohoMessageOf(value);
  return /records?\s+updated/i.test(String(text || "").trim());
}

function crmMutationFailed(result: unknown): string | null {
  if (dealWriteConfirmed(result)) return null;
  const root = asRecord(result);
  if (!root) return null;
  const status = String(root.status || "").toLowerCase();
  if (status === "error" || status === "false" || (root.error && !isRecordUpdatedMessage(root))) {
    return zohoMessageOf(root) || "CRM write failed";
  }
  const rows = Array.isArray(root.data) ? root.data : [];
  for (const row of rows) {
    const rec = asRecord(row);
    if (!rec) continue;
    const code = String(rec.code || rec.Code || "");
    if (code && !/SUCCESS/i.test(code) && !isRecordUpdatedMessage(rec)) return zohoMessageOf(rec) || code;
  }
  return null;
}

function invalidApiNames(err: unknown): string[] {
  const names = new Set<string>();
  const visit = (value: unknown, depth = 0) => {
    if (value == null || depth > 6) return;
    if (Array.isArray(value)) {
      for (const item of value) visit(item, depth + 1);
      return;
    }
    const rec = asRecord(value);
    if (!rec) return;
    const apiName = String(rec.api_name || rec.apiName || rec.API_NAME || "").trim();
    if (apiName) names.add(apiName);
    visit(rec.details || rec.Details || rec.data || rec.zoho, depth + 1);
  };
  visit(err);
  if (err instanceof Error) visit(err.message);
  return [...names];
}

function lookupDisplayName(value: unknown): string {
  if (value == null) return "";
  if (typeof value === "string" || typeof value === "number") return String(value).trim();
  const rec = asRecord(value);
  return String(rec?.name || rec?.Name || rec?.full_name || rec?.display_value || "").trim();
}

export function parseCpasUserRecord(record: Record<string, unknown> | null | undefined): CpasUserProfile | null {
  if (!record) return null;
  const owner = record.Owner || record.owner;
  const pid = String(
    record.PID || record.Pid || record.pid || record.uts_pid || record.UTS_PID || record.Uts_Pid || "",
  ).trim();
  const ownerName = lookupDisplayName(owner) || String(record.Owner_Name || record.owner_name || record.Name || record.name || "").trim();
  const email = String(record.Email || record.email || record.Email_ID || "").trim();
  const id = String(record.id || record.Id || "").trim();
  if (!pid && !ownerName && !id) return null;
  return { id, pid, ownerName, email };
}

async function searchCpasUsers(userId: string): Promise<CpasUserProfile | null> {
  const ownerId = String(userId || "").trim();
  if (!ownerId) return null;
  const modules = ["CPAS_Users", "Cpas_Users"];
  const queries = [
    { Type: "criteria", Query: `(Owner:equals:${ownerId})` },
    { Type: "criteria", Query: `(Owner.id:equals:${ownerId})` },
  ];
  const search = getSdk()?.CRM?.API?.searchRecord;
  for (const module of modules) {
    if (search && (!skipZdbConnection() || inCrmWidgetFrame())) {
      for (const query of queries) {
        try {
          const result = await search({ Entity: module, Type: query.Type, Query: query.Query });
          const parsed = extractCrmRecords(result).map(parseCpasUserRecord).filter(Boolean) as CpasUserProfile[];
          const match = parsed.find((row) => row.pid) || parsed[0];
          if (match) return match;
        } catch (error) {
          console.warn("CPAS_Users searchRecord failed", module, query, error);
        }
      }
    }
    for (const query of queries) {
      try {
        const result = await invokeConnection(zohoConnectionName(), {
          url: `${zohoApiBase()}/crm/v2/${encodeURIComponent(module)}/search`,
          method: "GET",
          parameters: { criteria: query.Query },
        });
        const parsed = extractCrmRecords(result).map(parseCpasUserRecord).filter(Boolean) as CpasUserProfile[];
        const match = parsed.find((row) => row.pid) || parsed[0];
        if (match) return match;
      } catch (error) {
        console.warn("zdbconnection CPAS_Users search failed", module, query, error);
      }
    }
    const escaped = ownerId.replace(/'/g, "''");
    for (const version of ["v2", "v6"] as const) {
      try {
        const result = await invokeConnection(zohoConnectionName(), {
          url: `${zohoApiBase()}/crm/${version}/coql`,
          method: "POST",
          parameters: {
            select_query: `select id, Name, PID, Owner from ${module} where Owner = '${escaped}' limit 10`,
          },
        });
        const parsed = extractCrmRecords(result).map(parseCpasUserRecord).filter(Boolean) as CpasUserProfile[];
        const match = parsed.find((row) => row.pid) || parsed[0];
        if (match) return match;
      } catch (error) {
        console.warn("COQL CPAS_Users search failed", module, version, error);
      }
    }
  }
  return null;
}

/** CPAS_Users row for the signed-in CRM user (Owner = user id). Pulls PID and Owner Name. */
export async function lookupCpasUserByOwner(userId: string): Promise<CpasUserProfile | null> {
  const ownerId = String(userId || "").trim();
  if (!ownerId) return null;
  if (cpasUserByOwner.has(ownerId)) return cpasUserByOwner.get(ownerId) || null;
  await initZohoWidget();
  const profile = await searchCpasUsers(ownerId);
  cpasUserByOwner.set(ownerId, profile);
  if (profile) console.log("[zoho] CPAS_Users", profile.ownerName || "-", "pid", profile.pid || "-");
  else console.warn("[zoho] CPAS_Users not found for Owner", ownerId);
  return profile;
}

export async function claimUpdaterFields(user?: ZohoCrmUser | null): Promise<Record<string, string>> {
  const current = user || lastCrmUser || (await initZohoWidget());
  const email = String(current?.email || "").trim();
  const fields: Record<string, string> = {};
  if (email) fields.Updated_By = email;
  const profile = current?.id ? await lookupCpasUserByOwner(current.id) : null;
  if (profile?.email && !fields.Updated_By) fields.Updated_By = profile.email;
  if (profile?.pid) fields.uts_pid = profile.pid;
  return fields;
}

function unwrapInvokeResult(result: unknown): unknown {
  const root = asRecord(result);
  if (!root) return result;
  const body = invokeBody(root);
  return body ?? result;
}

/** Deluge sample: invokeurl [ url, type, parameters, connection: "zdbconnection" ]. */
async function invokeZdbInvokeUrl(
  type: string,
  url: string,
  parameters: Record<string, unknown> | string,
  connectionName = "zdbconnection",
): Promise<unknown> {
  if (skipZdbConnection()) {
    return invokeConnection(connectionName, {
      url,
      method: type,
      type,
      jsonBody: typeof parameters === "string" ? undefined : parameters,
      parameters: typeof parameters === "string" ? parameters : undefined,
    });
  }
  await initZohoWidget();
  const trigger = getCrmEventTrigger();
  const encoded = typeof parameters === "string" ? parameters : JSON.stringify(parameters);
  if (trigger) {
    const result = await withWriteTimeout(
      Promise.resolve(
        trigger(
          "CRM_EVENT",
          {
            sdkVersion: "1",
            category: "CRM_CONNECTION",
            connectionName,
            data: {
              data: {
                url,
                type,
                parameters: encoded,
              },
            },
          },
          true,
        ),
      ),
      `${connectionName} invokeurl`,
    );
    return unwrapInvokeResult(result);
  }
  return invokeConnection(connectionName, {
    url,
    method: type,
    type,
    jsonBody: typeof parameters === "string" ? undefined : parameters,
    parameters: typeof parameters === "string" ? parameters : undefined,
    userAccess: false,
  });
}

function connectionWriteRejected(err: unknown): boolean {
  return /AUTHENTICATION_FAILURE|Authentication failed|INVALID_TOKEN|invalid oauth/i.test(
    `${err instanceof Error ? err.message : ""} ${compactJson(err)}`,
  );
}

async function invokeCrmWrite(method: string, path: string, jsonBody: Record<string, unknown>): Promise<unknown> {
  const url = `${zohoApiBase()}${path}`;
  const name = zohoConnectionName();
  const attempts: Array<{ label: string; run: () => Promise<unknown> }> = [
    {
      label: `${name} ${method} same shape as Deals search`,
      run: () => invokeConnection(name, { url, method, jsonBody }),
    },
    {
      label: `${name} ${method} owner credentials`,
      run: () => invokeConnection(name, { url, method, type: method, jsonBody, userAccess: false }),
    },
    {
      label: `${name} invokeurl`,
      run: () => invokeZdbInvokeUrl(method, url, jsonBody, name),
    },
  ];
  let lastError: unknown;
  for (const attempt of attempts) {
    try {
      const result = await attempt.run();
      const failed = crmMutationFailed(result);
      if (failed) throw Object.assign(new Error(failed), { zoho: result });
      if (connectionWriteRejected(result)) throw Object.assign(new Error("zdbconnection could not update this Deal."), { zoho: result });
      return result;
    } catch (error) {
      lastError = error;
      console.warn(`${attempt.label} failed`, error);
    }
  }
  throw lastError || new Error("zdbconnection could not update this Deal.");
}

function isCannotPerformAction(err: unknown): boolean {
  return /CANNOT_PERFORM_ACTION|no permission to perform an action/i.test(
    `${err instanceof Error ? err.message : ""} ${compactJson(err)}`,
  );
}

function dealWriteFields(fields: Record<string, unknown>): Record<string, unknown> {
  const payload: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(fields || {})) {
    if (value == null) continue;
    if (/^id$/i.test(key)) continue;
    payload[key] = value;
  }
  return payload;
}

function dealWriteConfirmed(result: unknown, depth = 0): boolean {
  if (result == null || depth > 6) return false;
  if (typeof result === "string") {
    const parsed = parseMaybeJson(result);
    if (parsed !== result) return dealWriteConfirmed(parsed, depth + 1);
    return /SUCCESS/i.test(result) || isRecordUpdatedMessage(result);
  }
  const root = asRecord(result);
  if (!root) return false;
  if (/SUCCESS/i.test(String(root.code || root.status || ""))) return true;
  if (isRecordUpdatedMessage(root)) return true;
  const rows = Array.isArray(root.data) ? root.data : [];
  if (
    rows.some((row) => {
      const rec = asRecord(row);
      if (!rec) return false;
      if (/SUCCESS/i.test(String(rec.code || rec.status || ""))) return true;
      if (isRecordUpdatedMessage(rec)) return true;
      return Boolean(String(rec.id || rec.Id || rec.ID || "").trim());
    })
  ) {
    return true;
  }
  const nested = root.details ?? root.Details ?? root.statusMessage ?? root.output ?? root.Content ?? root.content;
  return nested != null && nested !== result ? dealWriteConfirmed(nested, depth + 1) : false;
}

async function finishDealWrite(result: unknown, via: string): Promise<unknown> {
  const unwrapped = unwrapInvokeResult(result) ?? result;
  if (dealWriteConfirmed(result) || dealWriteConfirmed(unwrapped)) {
    console.log("[zoho] Deal update via", via);
    return result;
  }
  const failed = crmMutationFailed(result) || crmMutationFailed(unwrapped);
  if (failed) throw Object.assign(new Error(failed), { zoho: result });
  throw Object.assign(new Error(zohoMessageOf(unwrapped) || zohoMessageOf(result) || "CRM write did not confirm SUCCESS."), {
    zoho: result,
  });
}

async function putDealRecord(
  recordId: string,
  payload: Record<string, unknown>,
  triggerWorkflow: boolean,
): Promise<unknown> {
  const body: Record<string, unknown> = { data: [payload] };
  if (triggerWorkflow) body.trigger = ["workflow"];
  return finishDealWrite(
    await invokeCrmWrite("PUT", `/crm/v2/Deals/${encodeURIComponent(recordId)}`, body),
    triggerWorkflow ? "zohoadmin zdbconnection workflow" : "zohoadmin zdbconnection",
  );
}

async function putDealCollection(recordId: string, payload: Record<string, unknown>): Promise<unknown> {
  return finishDealWrite(
    await invokeCrmWrite("PUT", "/crm/v2/Deals", { data: [{ id: recordId, ...payload }] }),
    "zohoadmin zdbconnection collection",
  );
}

function fieldText(value: unknown): string {
  if (value == null) return "";
  if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
    return String(value).replace(/%/g, "").trim().toLowerCase();
  }
  const rec = asRecord(value);
  return fieldText(rec?.name ?? rec?.display_value ?? rec?.display_label ?? rec?.value ?? "");
}

async function dealFieldsApplied(recordId: string, fields: Record<string, unknown>): Promise<boolean> {
  for (let attempt = 0; attempt < 3; attempt += 1) {
    const record = await getCrmModuleRecord("Deals", recordId);
    if (record) {
      const stageOk = !fields.Claim_Stage || fieldText(record.Claim_Stage) === fieldText(fields.Claim_Stage);
      const wantSit = fields.new_situational_status_code || fields.claim_situational_status_code;
      const gotSit = record.new_situational_status_code || record.claim_situational_status_code;
      const sitOk = !wantSit || fieldText(gotSit) === fieldText(wantSit);
      if (stageOk && sitOk) return true;
    }
    if (attempt < 2) await new Promise((resolve) => setTimeout(resolve, 400));
  }
  return false;
}

function followUpDateOnDeal(record: Record<string, unknown> | null | undefined): string {
  if (!record) return "";
  const raw = record.Follow_Up_Date ?? record.follow_up_date;
  if (raw == null || raw === "") return "";
  return String(raw).trim().slice(0, 10);
}

async function followUpDateApplied(recordId: string, expected: string): Promise<boolean> {
  for (let attempt = 0; attempt < 3; attempt += 1) {
    const record = await getCrmModuleRecord("Deals", recordId);
    if (record && followUpDateOnDeal(record) === expected) return true;
    if (attempt < 2) await new Promise((resolve) => setTimeout(resolve, 400));
  }
  return false;
}

export type FollowUpDateUpdateResult = {
  date: string;
  updated: string[];
  failed: { id: string; reason: string }[];
  unverified: string[];
};

/** Set Deals.Follow_Up_Date to today on each Deal (by id or claim number), then read back to verify. */
export async function updateFollowUpDateForDeals(options: {
  dealIds?: Array<string | null | undefined>;
  claimNumbers?: Array<string | null | undefined>;
} = {}): Promise<FollowUpDateUpdateResult> {
  const today = todayIsoDate();
  const ids = new Set<string>();
  for (const id of options.dealIds || []) {
    const next = String(id || "").trim();
    if (next) ids.add(next);
  }
  for (const claim of options.claimNumbers || []) {
    const num = String(claim || "").trim();
    if (!num) continue;
    try {
      const id = await dealIdFromClaimNumber(num);
      if (id) ids.add(id);
    } catch (err) {
      console.warn("[zoho] Follow_Up_Date deal lookup failed", num, err);
    }
  }
  const updated: string[] = [];
  const failed: { id: string; reason: string }[] = [];
  const unverified: string[] = [];
  for (const dealId of ids) {
    try {
      await updateDealRecord(dealId, { Follow_Up_Date: today });
      const ok = await followUpDateApplied(dealId, today);
      if (ok) updated.push(dealId);
      else unverified.push(dealId);
    } catch (err: unknown) {
      failed.push({ id: dealId, reason: err instanceof Error ? err.message : String(err) });
    }
  }
  console.log("[zoho] Follow_Up_Date batch", today, {
    deals: ids.size,
    updated: updated.length,
    failed: failed.length,
    unverified: unverified.length,
  });
  return { date: today, updated, failed, unverified };
}

export async function updateDealRecord(
  id: string,
  fields: Record<string, unknown>,
  _options?: { claimNumber?: string },
): Promise<unknown> {
  const recordId = String(id || "").trim();
  if (!recordId) throw new Error("Missing Deal id.");
  await initZohoWidget();
  const updater = await claimUpdaterFields();
  const payload = dealWriteFields({ ...updater, ...fields });
  const result = await putDealWithBearer(recordId, payload);
  console.log("[zoho] Deal update via zoho bearer");
  return result;
}

/** After a send from the widget: set Deals.Follow_Up_Date on the current claim (verified). */
export async function updateCurrentDealFollowUpDate(options: {
  claimNumber?: string;
  claimDealIds?: string[];
} = {}): Promise<string | null> {
  let dealId = String(getRelatedListDealId() || "").trim();
  const extraIds = [...(options.claimDealIds || [])].map((id) => String(id || "").trim()).filter(Boolean);
  if (!dealId && extraIds.length) dealId = extraIds[0];
  if (!dealId) {
    rememberRelatedListDeal(widgetPageContext?.entityId || "");
    dealId = String(getRelatedListDealId() || "").trim();
  }
  const result = await updateFollowUpDateForDeals({
    dealIds: dealId ? [dealId, ...extraIds] : extraIds,
    claimNumbers: options.claimNumber ? [options.claimNumber] : [],
  });
  const primary = dealId && result.updated.includes(dealId) ? dealId : result.updated[0] || dealId || null;
  if (primary) rememberRelatedListDeal(primary);
  if (!result.updated.length && !result.failed.length) {
    console.warn("Follow_Up_Date skipped: no Deal id");
    return null;
  }
  if (result.unverified.length || result.failed.length) {
    console.warn("[zoho] Follow_Up_Date partial", result);
  }
  return primary;
}

function extractCreatedId(result: unknown): string {
  const visit = (value: unknown, depth = 0): string => {
    if (value == null || depth > 5) return "";
    if (Array.isArray(value)) {
      for (const item of value) {
        const found = visit(item, depth + 1);
        if (found) return found;
      }
      return "";
    }
    const rec = asRecord(value);
    if (!rec) return "";
    const details = asRecord(rec.details) || asRecord(rec.Details);
    const id = String(details?.id || rec.id || "").trim();
    if (id && /^\d{6,}$/.test(id)) return id;
    return visit(rec.data ?? rec.details ?? rec.Details, depth + 1);
  };
  return visit(result);
}

function lookupRef(id: string): { id: string } {
  return { id };
}

async function insertCrmRecordZdb(entity: string, apiData: Record<string, unknown>): Promise<unknown> {
  const result = await invokeCrmWrite("POST", `/crm/v2/${encodeURIComponent(entity)}`, { data: [apiData] });
  const failed = crmMutationFailed(result);
  if (failed) throw Object.assign(new Error(failed), { zoho: result });
  return result;
}

async function insertCrmRecord(entity: string, apiData: Record<string, unknown>): Promise<unknown> {
  await initZohoWidget();
  const insert = getSdk()?.CRM?.API?.insertRecord;
  if (insert && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await withWriteTimeout(
        Promise.resolve(insert({ Entity: entity, APIData: apiData })),
        `${entity} insertRecord`,
      );
      const failed = crmMutationFailed(result);
      if (failed) throw Object.assign(new Error(failed), { zoho: result });
      return result;
    } catch (error) {
      console.warn(`ZOHO.CRM.API.insertRecord ${entity} failed; trying zdbconnection`, error);
    }
  }
  return insertCrmRecordZdb(entity, apiData);
}

/** One SDK + one zdb for the first shape; at most one extra zdb shape. No retry storm. */
async function insertCrmRecordWithFallbacks(entity: string, payloads: Record<string, unknown>[]): Promise<unknown> {
  const list = payloads.filter((row) => row && Object.keys(row).length);
  let lastError: unknown;
  for (let index = 0; index < Math.min(list.length, 2); index += 1) {
    const apiData = list[index];
    try {
      if (index === 0) return await insertCrmRecord(entity, apiData);
      return await insertCrmRecordZdb(entity, apiData);
    } catch (error) {
      lastError = error;
      const invalid = invalidApiNames(error);
      if (invalid.length) {
        const next = { ...apiData };
        for (const name of invalid) delete next[name];
        if (Object.keys(next).length && Object.keys(next).length < Object.keys(apiData).length) {
          try {
            return await insertCrmRecordZdb(entity, next);
          } catch (retryError) {
            lastError = retryError;
          }
        }
      }
    }
  }
  throw lastError || new Error(`${entity} insert failed`);
}

async function getCrmModuleRecord(entity: string, recordId: string): Promise<Record<string, unknown> | null> {
  const id = String(recordId || "").trim();
  if (!id) return null;
  await initZohoWidget();
  const getRecord = getSdk()?.CRM?.API?.getRecord;
  if (getRecord && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await getRecord({ Entity: entity, RecordID: id });
      const records = extractDealRecords(result);
      if (records.length) return records[0];
      const rec = asRecord(result);
      if (rec && (rec.id || rec.File_Upload)) return rec;
    } catch (error) {
      console.warn(`ZOHO.CRM.API.getRecord ${entity} failed; trying zdbconnection`, error);
    }
  }
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/${encodeURIComponent(entity)}/${encodeURIComponent(id)}`,
      method: "GET",
    });
    const records = extractDealRecords(result);
    return records[0] || asRecord(result);
  } catch (error) {
    console.warn(`zdbconnection ${entity}/{id} failed`, error);
    return null;
  }
}

async function updateCrmRecord(entity: string, recordId: string, fields: Record<string, unknown>): Promise<unknown> {
  const id = String(recordId || "").trim();
  if (!id) throw new Error(`Missing ${entity} id.`);
  await initZohoWidget();
  const update = getSdk()?.CRM?.API?.updateRecord;
  if (update && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await withWriteTimeout(
        Promise.resolve(
          update({
            Entity: entity,
            RecordID: id,
            APIData: { id, ...fields },
          }),
        ),
        `${entity} updateRecord`,
      );
      const failed = crmMutationFailed(result);
      if (failed) throw Object.assign(new Error(failed), { zoho: result });
      return result;
    } catch (error) {
      console.warn(`ZOHO.CRM.API.updateRecord ${entity} failed; trying zdbconnection PUT`, error);
    }
  }
  const result = await invokeCrmWrite("PUT", `/crm/v2/${encodeURIComponent(entity)}/${encodeURIComponent(id)}`, {
    data: [fields],
  });
  const failed = crmMutationFailed(result);
  if (failed) throw Object.assign(new Error(failed), { zoho: result });
  return result;
}

export async function insertDealNote(
  dealId: string,
  title: string,
  content: string,
  ownerId?: string,
): Promise<unknown> {
  const parent = String(dealId || "").trim();
  const note = String(content || "").trim();
  if (!parent || !note) return null;
  await initZohoWidget();
  const owner = String(ownerId || "").trim();
  const base: Record<string, unknown> = {
    Note_Title: title,
    Note_Content: note,
  };
  const sdkPayload: Record<string, unknown> = {
    ...base,
    Parent_Id: parent,
    se_module: "Deals",
    $se_module: "Deals",
    ...(owner ? { Owner: owner } : {}),
  };
  const insert = getSdk()?.CRM?.API?.insertRecord;
  if (insert && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await withWriteTimeout(
        Promise.resolve(insert({ Entity: "Notes", APIData: sdkPayload })),
        "Notes insertRecord",
      );
      const failed = crmMutationFailed(result);
      if (failed) throw Object.assign(new Error(failed), { zoho: result });
      return result;
    } catch (error) {
      console.warn("ZOHO.CRM.API.insertRecord Notes failed; trying zdbconnection", error);
    }
  }
  return insertCrmRecordZdb("Notes", {
    ...base,
    Parent_Id: lookupRef(parent),
    se_module: "Deals",
    $se_module: "Deals",
    ...(owner ? { Owner: lookupRef(owner) } : {}),
  });
}

export async function insertConfidenceChange(fields: Record<string, unknown>): Promise<unknown> {
  await initZohoWidget();
  const insert = getSdk()?.CRM?.API?.insertRecord;
  if (insert && (!skipZdbConnection() || inCrmWidgetFrame())) {
    try {
      const result = await withWriteTimeout(
        Promise.resolve(insert({ Entity: "Confidence_Changes", APIData: fields })),
        "Confidence_Changes insertRecord",
      );
      const failed = crmMutationFailed(result);
      if (failed) throw Object.assign(new Error(failed), { zoho: result });
      return result;
    } catch (error) {
      console.warn("ZOHO.CRM.API.insertRecord Confidence_Changes failed; trying zdbconnection", error);
    }
  }
  const result = await invokeCrmWrite("POST", "/crm/v2/Confidence_Changes", { data: [fields] });
  const failed = crmMutationFailed(result);
  if (failed) throw Object.assign(new Error(failed), { zoho: result });
  return result;
}

export type AttachCrmFileResult = {
  ok: boolean;
  unavailable?: boolean;
  skipped?: boolean;
  id?: string;
  error?: string;
};

function extractAttachmentRecords(value: unknown, depth = 0): Record<string, unknown>[] {
  if (value == null || depth > 6) return [];
  if (typeof value === "string") return extractAttachmentRecords(parseMaybeJson(value), depth + 1);
  if (Array.isArray(value)) {
    return value
      .map((item) => asRecord(item) || {})
      .filter((item) => item.id || item.Id || item.File_Name || item.$file_id);
  }
  const root = asRecord(value);
  if (!root) return [];
  for (const key of ["data", "statusMessage", "statusInfo", "body", "details", "Details", "attachments"]) {
    if (root[key] == null) continue;
    const found = extractAttachmentRecords(root[key], depth + 1);
    if (found.length) return found;
  }
  if (root.id || root.File_Name || root.$file_id) return [root];
  return [];
}

async function findDealAttachmentId(dealId: string, fileName: string): Promise<string> {
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/Deals/${encodeURIComponent(dealId)}/Attachments`,
      method: "GET",
    });
    const rows = extractAttachmentRecords(result);
    const wanted = String(fileName || "").replace(/[/\\]/g, "_");
    const match = rows.find((row) => {
      const name = String(row.File_Name || row.file_name || row.Name || "").replace(/[/\\]/g, "_");
      return name === wanted || name === fileName;
    });
    return String(match?.id || "").trim();
  } catch (error) {
    console.warn("CRM Attachments list failed", error);
    return "";
  }
}

async function crmAttachmentDownloadUrl(dealId: string, attachmentId: string): Promise<string> {
  const api = zohoApiBase();
  const fallback = `${api}/crm/v2/Deals/${encodeURIComponent(dealId)}/Attachments/${encodeURIComponent(attachmentId)}`;
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: fallback,
      method: "GET",
    });
    const row = extractAttachmentRecords(result)[0] || asRecord(result) || {};
    const link = String(row.$link_url || row.download_url || row.Download_Url || "").trim();
    if (/^https?:\/\//i.test(link)) return link;
    const fileId = String(row.$file_id || row.file_id || row.File_Id || "").trim();
    if (fileId) return `${api}/crm/v2/files?id=${encodeURIComponent(fileId)}`;
  } catch (error) {
    console.warn("CRM attachment metadata lookup failed", error);
  }
  return fallback;
}

export async function listDealAttachments(dealId: string): Promise<Record<string, unknown>[]> {
  const id = String(dealId || "").trim();
  if (!id) return [];
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/Deals/${encodeURIComponent(id)}/Attachments`,
      method: "GET",
    });
    return extractAttachmentRecords(result);
  } catch (error) {
    console.warn("listDealAttachments failed", error);
    return [];
  }
}

/** Download a CRM `files` id (v3) to a browser File. */
export async function downloadCrmStoredFile(fileId: string, fileName: string): Promise<File> {
  const id = String(fileId || "").trim();
  const name = String(fileName || "attachment").trim() || "attachment";
  const fallback = new File([], name, { type: name.toLowerCase().endsWith(".pdf") ? "application/pdf" : "application/octet-stream" });
  if (!id) return fallback;
  return downloadCrmV3File(id, name, fallback);
}

function attachmentFileName(row: Record<string, unknown>): string {
  return String(row.File_Name || row.file_name || row.Name || row.name || "").trim();
}

function attachmentFileId(row: Record<string, unknown>): string {
  return String(row.$file_id || row.file_id || row.File_Id || row.id || row.Id || "").trim();
}

function pickClaimPdfRow(rows: Record<string, unknown>[], claimNumber: string): Record<string, unknown> | null {
  const claim = String(claimNumber || "").trim();
  const pdfs = rows.filter((row) => attachmentFileName(row).toLowerCase().endsWith(".pdf"));
  if (!pdfs.length) return null;
  if (claim) {
    const exact = pdfs.find((row) => attachmentFileName(row).includes(claim));
    if (exact) return exact;
    const word = pdfs.find((row) => new RegExp(`\\b${claim}\\b`).test(attachmentFileName(row)));
    if (word) return word;
  }
  return pdfs[0];
}

async function claimPdfRowsFromDealRelatedLists(dealId: string): Promise<Record<string, unknown>[]> {
  const lists = ["Claim_Files", "Attached_Files", "Claim_Files_X_Claims"];
  const out: Record<string, unknown>[] = [];
  for (const list of lists) {
    const rows = await fetchEntityRelatedRecords("Deals", dealId, list);
    for (const row of rows) {
      const meta = extractFileUploadMeta(row);
      if (meta?.fileId) {
        out.push({
          File_Name: meta.fileName,
          $file_id: meta.fileId,
          _fromRelated: list,
        });
        continue;
      }
      const linked = row.Attached_Files ?? row.attached_files;
      const linkedId = lookupId(linked);
      if (linkedId) {
        const record = await getCrmModuleRecord("Claim_Files", linkedId);
        const meta2 = extractFileUploadMeta(record);
        if (meta2?.fileId) {
          out.push({ File_Name: meta2.fileName, $file_id: meta2.fileId, _fromRelated: list });
        }
      }
    }
    if (out.length) break;
  }
  return out;
}

const WORKDRIVE_RANGE_CHUNK = 262144;

type WorkdriveFileMeta = { name: string; size: number; downloadUrl: string };

function workdriveAttrsFromInvoke(result: unknown): Record<string, unknown> | null {
  const seen = new Set<unknown>();
  const queue: unknown[] = [result];
  while (queue.length) {
    const value = queue.shift();
    if (value == null || seen.has(value)) continue;
    seen.add(value);
    if (typeof value === "string") {
      const parsed = parseMaybeJson(value);
      if (parsed !== value) queue.push(parsed);
      continue;
    }
    const rec = asRecord(value);
    if (!rec) continue;
    const attrs = asRecord(rec.attributes);
    if (attrs && (attrs.name || attrs.file_name || attrs.download_url || attrs.storage_info)) return attrs;
    const dataRaw = rec.data;
    if (Array.isArray(dataRaw)) {
      for (const item of dataRaw) queue.push(item);
    } else if (dataRaw != null) {
      queue.push(dataRaw);
    }
    for (const key of ["details", "Details", "statusMessage", "statusInfo", "body", "output", "response"]) {
      if (rec[key] != null) queue.push(rec[key]);
    }
  }
  return null;
}

function workdriveDownloadUrlFromAttrs(attrs: Record<string, unknown>): string {
  const download = String(attrs.download_url || attrs.download_url_w_filename || "").trim();
  return /^https?:\/\//i.test(download) ? download : "";
}

function contentRangeTotalFromInvoke(result: unknown): number {
  const seen = new Set<unknown>();
  const queue: unknown[] = [result];
  while (queue.length) {
    const value = queue.shift();
    if (value == null || seen.has(value)) continue;
    seen.add(value);
    if (typeof value === "string") {
      const match = value.match(/bytes\s+\d+\s*-\s*\d+\s*\/\s*(\d+)/i);
      if (match) return Number(match[1]) || 0;
      const parsed = parseMaybeJson(value);
      if (parsed !== value) queue.push(parsed);
      continue;
    }
    const rec = asRecord(value);
    if (!rec) continue;
    for (const [key, raw] of Object.entries(rec)) {
      if (/content-?range/i.test(key)) {
        const match = String(raw).match(/\/\s*(\d+)\s*$/);
        if (match) return Number(match[1]) || 0;
      }
    }
    for (const item of Object.values(rec)) queue.push(item);
  }
  return 0;
}

async function workdriveFileMeta(fileId: string, fallbackName: string): Promise<WorkdriveFileMeta> {
  const id = String(fileId || "").trim();
  if (!id) return { name: fallbackName, size: 0, downloadUrl: "" };
  const api = zohoApiBase();
  let best: WorkdriveFileMeta = { name: fallbackName, size: 0, downloadUrl: "" };
  for (const url of [
    `${api}/workdrive/api/v1/files/${id}`,
    `https://workdrive.zoho.com/api/v1/files/${id}`,
  ]) {
    try {
      const result = await invokeWorkdriveConnection({ url, method: "GET", timeoutMs: 12_000 });
      const attrs = workdriveAttrsFromInvoke(result) || {};
      const storage = asRecord(attrs.storage_info);
      const size = Number(storage?.size_in_bytes ?? attrs.size ?? attrs.file_size ?? 0) || 0;
      const name = String(attrs.name || attrs.file_name || "").trim() || fallbackName;
      const downloadUrl = workdriveDownloadUrlFromAttrs(attrs);
      if (size > best.size) best = { name: name || best.name, size, downloadUrl: downloadUrl || best.downloadUrl };
      else if ((name || downloadUrl) && !best.size) {
        best = {
          name: name || best.name,
          size: best.size,
          downloadUrl: downloadUrl || best.downloadUrl,
        };
      }
      if (best.size > 0 && best.downloadUrl) return best;
    } catch (error) {
      console.warn("WorkDrive file metadata failed", error);
    }
  }
  return best;
}

async function downloadWorkdriveBinaryViaConnection(url: string, fileName: string, fallback: File): Promise<File | null> {
  const target = String(url || "").trim();
  if (!/^https?:\/\//i.test(target)) return null;
  try {
    const result = await invokeWorkdriveConnection({
      url: target,
      method: "GET",
      detailed: true,
      binaryResponse: true,
      timeoutMs: AZURE_UPLOAD_TIMEOUT_MS,
      headers: { Accept: "application/pdf, application/octet-stream, */*" },
    });
    const file = fileFromInvokeBinaryDownload(result, fileName, fallback);
    return file.size > 0 ? file : null;
  } catch (error) {
    console.warn("WorkDrive binary invoke failed", safeRequestUrl(target), error);
    return null;
  }
}

async function workdrivePdfFileName(fileId: string, fallbackName: string): Promise<string> {
  return (await workdriveFileMeta(fileId, fallbackName)).name;
}

/** Download binary from WorkDrive using a file id (`WD_File_ID`). */
export async function downloadWorkdriveStoredFile(fileId: string, fileName: string): Promise<File> {
  const id = String(fileId || "").trim();
  const name = String(fileName || "claim.pdf").trim() || "claim.pdf";
  const type = name.toLowerCase().endsWith(".pdf") ? "application/pdf" : "application/octet-stream";
  const fallback = new File([], name, { type });
  if (!id) return fallback;

  const devFile = await downloadWorkdriveViaDevApi(id, name);
  if (devFile?.size) return devFile;

  const meta = await workdriveFileMeta(id, name);
  const label = meta.name || name;
  const accl = meta.downloadUrl || (await workdriveDirectDownloadUrl(id)) || "";
  if (accl) {
    const fromAccl = await downloadWorkdriveBinaryViaConnection(accl, label, fallback);
    if (fromAccl?.size) return fromAccl;
  }

  let sizeHint = meta.size;
  if (sizeHint < 1) {
    const probeUrl = `${zohoApiBase()}/workdrive/api/v1/download/${encodeURIComponent(id)}`;
    const probe = await invokeWorkdriveRangeDownload(probeUrl, `bytes=0-${WORKDRIVE_RANGE_CHUNK - 1}`);
    if (probe.total > 0) sizeHint = probe.total;
  }
  if (sizeHint > 0) {
    const ranged = await downloadWorkdriveViaRanges(id, label, sizeHint);
    if (ranged.size > 0) return ranged;
  }

  const api = zohoApiBase();
  const downloadUrls = [
    `${api}/workdrive/api/v1/download/${id}`,
    `https://workdrive.zoho.com/api/v1/download/${id}`,
    ...(accl ? [accl] : []),
  ];
  for (const url of downloadUrls) {
    const file = await downloadWorkdriveBinaryViaConnection(url, label, fallback);
    if (file?.size) return file;
  }

  const httpFile = await downloadWorkdriveViaSdkHttp(id, label, fallback);
  if (httpFile?.size) return httpFile;

  return fallback;
}

/** Best-effort claim PDF: Deal `WD_File_ID` (WorkDrive), then attachments + Claim_Files. */
export async function fetchClaimPdfFile(
  dealId: string,
  claimNumber: string,
  wdFileId?: string,
): Promise<File | null> {
  const id = String(dealId || "").trim();
  const wd = String(wdFileId || "").trim();
  if (wd) {
    const fallbackName = `${claimNumber || "claim"}.pdf`;
    const meta = await workdriveFileMeta(wd, fallbackName);
    const fromWorkdrive = await downloadWorkdriveStoredFile(wd, meta.name || fallbackName);
    if (fromWorkdrive.size > 0) return fromWorkdrive;
  }
  if (!id) return null;
  const fromDeal = pickClaimPdfRow(await listDealAttachments(id), claimNumber);
  const fromRelated = pickClaimPdfRow(await claimPdfRowsFromDealRelatedLists(id), claimNumber);
  const row = fromDeal || fromRelated;
  if (!row) return null;
  const fileId = attachmentFileId(row);
  const name = attachmentFileName(row) || `${claimNumber || "claim"}.pdf`;
  if (!fileId) return null;
  const file = await downloadCrmStoredFile(fileId, name);
  return file.size > 0 ? file : null;
}

export async function attachCrmFile(
  entity: string,
  recordId: string,
  file: File,
  options: { timeoutMs?: number } = {},
): Promise<AttachCrmFileResult> {
  const id = String(recordId || "").trim();
  const moduleName = String(entity || "").trim();
  if (!moduleName || !id || !file) return { ok: false, error: "Missing module, record id, or file." };
  await initZohoWidget();
  const attach = getSdk()?.CRM?.API?.attachFile;
  if (!attach) {
    return { ok: false, unavailable: true, skipped: true, error: "ZOHO.CRM.API.attachFile is not available." };
  }
  const timeoutMs = options.timeoutMs && options.timeoutMs > 0 ? options.timeoutMs : CRM_SDK_TIMEOUT_MS;
  try {
    const result = await withInvokeTimeout(
      Promise.resolve(
        attach({
          Entity: moduleName,
          RecordID: id,
          File: { Name: file.name, Content: file },
        }),
      ),
      "attachFile",
      timeoutMs,
    );
    const failed = crmMutationFailed(result);
    if (failed) return { ok: false, error: failed };
    let attachmentId = extractCreatedId(result);
    if (!attachmentId && moduleName === "Deals") {
      attachmentId = await findDealAttachmentId(id, file.name);
    }
    return { ok: true, id: attachmentId };
  } catch (error) {
    console.warn(`ZOHO.CRM.API.attachFile ${moduleName} failed`, error);
    return { ok: false, error: formatUnknownError(error) };
  }
}

const azureUploadCache = new WeakMap<File, Map<string, Promise<AzureUploadResult>>>();

export type AzureUploadResult = {
  url: string;
  path: string;
};

function azureUploadError(fileName: string, detail?: string): Error {
  const extra = String(detail || "").trim();
  return Object.assign(
    new Error(
      extra
        ? `${fileName} was not uploaded to Azure. ${extra}`
        : `${fileName} was not uploaded to Azure.`,
    ),
    { azureHelper: true },
  );
}

function azureBlobGmtDate(): string {
  return new Date().toUTCString();
}

function azureBlobPutHeaders(): Record<string, string> {
  return {
    "x-ms-blob-type": "BlockBlob",
    "x-ms-date": azureBlobGmtDate(),
    "x-ms-version": AZURE_BLOB_API_VERSION,
  };
}

function azureBlobPutUrl(address: string, sasToken: string): string {
  const token = String(sasToken || "").replace(/[\r\n]+/g, "").trim();
  if (!token) return address;
  if (token.startsWith("?")) return `${address}${token}`;
  return `${address}?${token}`;
}

function stripAzureQuery(address: string): string {
  const text = String(address || "").trim();
  const cut = text.indexOf("?");
  return cut >= 0 ? text.slice(0, cut) : text;
}

function azureAuthFailedFromBody(status: number, body: string): boolean {
  const text = String(body || "");
  if (/AuthenticationFailed/i.test(text)) return true;
  const code = text.match(/<Code>([^<]+)<\/Code>/i)?.[1]?.trim() || "";
  return /AuthenticationFailed|AuthorizationFailure|AuthenticationError/i.test(code) || (status === 403 && /<Error[\s>]/i.test(text));
}

function azurePutAuthError(status?: number): Error {
  return Object.assign(new Error(AZURE_PUT_AUTH_ERROR), {
    azureHelper: true,
    azureAuthFailed: true,
    azureBlobPut: true,
    status: status || 403,
  });
}

function mapAzureUploadError(fileName: string, error: unknown): Error {
  if (asRecord(error)?.azureOrgVarsMissing === true) {
    return error instanceof Error ? error : azureOrgVarsMissingError();
  }
  const rec = asRecord(error);
  const message = error instanceof Error ? error.message : String(error);
  if (rec?.azureAuthFailed === true && rec?.azureBlobPut === true) {
    return azureUploadError(fileName, AZURE_PUT_AUTH_ERROR);
  }
  if (/timed out after/i.test(message)) return azureUploadError(fileName, "Upload timed out after 30s.");
  return azureUploadError(fileName, formatAzureHelperError(error));
}

function extractCrmUploadedFileId(value: unknown, depth = 0): string {
  if (value == null || depth > 6) return "";
  if (typeof value === "string") return extractCrmUploadedFileId(parseMaybeJson(value), depth + 1);
  if (Array.isArray(value)) {
    for (const item of value) {
      const found = extractCrmUploadedFileId(item, depth + 1);
      if (found) return found;
    }
    return "";
  }
  const rec = asRecord(value);
  if (!rec) return "";
  const details = asRecord(rec.details) || asRecord(rec.Details);
  const id = String(
    details?.id || rec.file_Id || rec.file_id || rec.File_Id || rec.id || "",
  ).trim();
  if (id && id.length >= 6 && !/SUCCESS|ERROR|INVALID/i.test(id)) return id;
  return extractCrmUploadedFileId(rec.data ?? rec.details ?? rec.Details ?? rec.body, depth + 1);
}

function extractFileUploadMeta(record: unknown): { fileId: string; fileName: string } | null {
  const rec = asRecord(record);
  if (!rec) return null;
  const upload = rec.File_Upload ?? rec.file_upload ?? rec.File_upload;
  const first = Array.isArray(upload) ? asRecord(upload[0]) : asRecord(upload);
  if (!first) return null;
  const fileId = String(first.file_Id || first.file_id || first.File_Id || first.id || "").trim();
  const fileName = String(first.file_Name || first.file_name || first.File_Name || first.name || "").trim();
  if (!fileId) return null;
  return { fileId, fileName: fileName || "attachment" };
}

function decodePossiblyBase64(text: string): Uint8Array | null {
  const trimmed = String(text || "").trim();
  if (!trimmed || /<Error[\s>]|AuthenticationFailed|\{/.test(trimmed)) return null;
  const payload = trimmed.replace(/^data:[^;]+;base64,/, "");
  if (!/^[A-Za-z0-9+/=\s]+$/.test(payload) || payload.length < 64) return null;
  try {
    const bin = atob(payload.replace(/\s+/g, ""));
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i += 1) out[i] = bin.charCodeAt(i);
    return out.byteLength ? out : null;
  } catch {
    return null;
  }
}

function bytesLookLikePdf(bytes: Uint8Array): boolean {
  return bytes.length > 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46;
}

function decodeChunkBytes(text: string): Uint8Array | null {
  const bytes = decodePossiblyBase64(text);
  if (bytes?.length) return bytes;
  const raw = String(text || "");
  if (!raw.length) return null;
  const out = new Uint8Array(raw.length);
  for (let i = 0; i < raw.length; i += 1) {
    const code = raw.charCodeAt(i);
    if (code > 255) return null;
    out[i] = code;
  }
  return out.length ? out : null;
}

function walkForBinaryBytes(value: unknown, depth = 0): Uint8Array | null {
  if (depth > 14 || value == null) return null;
  let best: Uint8Array | null = null;
  const consider = (bytes: Uint8Array | null) => {
    if (!bytes?.length) return;
    if (!best || bytes.length > best.length) best = bytes;
  };
  if (typeof value === "string") {
    consider(decodeChunkBytes(value));
    return best;
  }
  if (Array.isArray(value)) {
    for (const item of value) consider(walkForBinaryBytes(item, depth + 1));
    return best;
  }
  if (typeof File !== "undefined" && value instanceof File) return null;
  if (typeof Blob !== "undefined" && value instanceof Blob) return null;
  const rec = asRecord(value);
  if (!rec) return null;
  for (const key of ["statusMessage", "statusInfo", "body", "content", "output", "response", "data", "details", "Details"]) {
    consider(walkForBinaryBytes(rec[key], depth + 1));
  }
  for (const item of Object.values(rec)) consider(walkForBinaryBytes(item, depth + 1));
  return best;
}

type WorkdriveRangeHop = { bytes: Uint8Array | null; total: number };

async function invokeWorkdriveRangeDownload(url: string, range: string): Promise<WorkdriveRangeHop> {
  const headers = {
    Accept: "application/pdf, application/octet-stream, */*",
    Range: range,
  };
  try {
    const result = await invokeWorkdriveConnection({
      url,
      method: "GET",
      detailed: true,
      binaryResponse: true,
      timeoutMs: AZURE_UPLOAD_TIMEOUT_MS,
      headers,
    });
    const total = contentRangeTotalFromInvoke(result);
    const bytes = walkForBinaryBytes(result);
    if (bytes?.length) return { bytes, total };
  } catch (error) {
    console.warn("WorkDrive range invoke failed", error);
  }
  await initZohoWidget();
  const httpGet = getSdk()?.CRM?.HTTP?.get;
  if (!httpGet) return { bytes: null, total: 0 };
  try {
    const result = await withInvokeTimeout(
      Promise.resolve(httpGet({ url, headers })),
      "HTTP.get workdrive range",
      AZURE_UPLOAD_TIMEOUT_MS,
    );
    return { bytes: walkForBinaryBytes(result), total: contentRangeTotalFromInvoke(result) };
  } catch (error) {
    console.warn("HTTP.get WorkDrive range failed", error);
    return { bytes: null, total: 0 };
  }
}

async function downloadWorkdriveViaRanges(fileId: string, fileName: string, totalBytes: number): Promise<File> {
  const id = String(fileId || "").trim();
  const name = String(fileName || "claim.pdf").trim() || "claim.pdf";
  const size = Math.max(0, Math.floor(totalBytes));
  const fallback = new File([], name, { type: "application/pdf" });
  if (!id || size < 1) return fallback;
  const url = `${zohoApiBase()}/workdrive/api/v1/download/${encodeURIComponent(id)}`;
  const merged = new Uint8Array(size);
  let offset = 0;
  for (let start = 0; start < size; start += WORKDRIVE_RANGE_CHUNK) {
    const end = Math.min(start + WORKDRIVE_RANGE_CHUNK - 1, size - 1);
    const expected = end - start + 1;
    const hop = await invokeWorkdriveRangeDownload(url, `bytes=${start}-${end}`);
    const bytes = hop.bytes;
    if (!bytes?.length) {
      console.warn("WorkDrive range empty", { start, end, expected });
      return fallback;
    }
    const slice = bytes.length > expected ? bytes.subarray(0, expected) : bytes;
    merged.set(slice, offset);
    offset += slice.length;
    if (slice.length < expected && end < size - 1) {
      console.warn("WorkDrive range short", { start, end, expected, got: slice.length });
      return fallback;
    }
  }
  if (!bytesLookLikePdf(merged)) {
    console.warn("WorkDrive assembled file is not a PDF", { size: merged.length });
    return fallback;
  }
  return new File([merged], name, { type: "application/pdf" });
}

function decodeBase64AttachmentBytes(text: string): Uint8Array | null {
  const bytes = decodePossiblyBase64(text);
  if (!bytes || bytes.length < 32) return null;
  if (looksLikeEml(text) || /^From:/m.test(text)) return null;
  return bytes;
}

function latin1StringToPdfBytes(value: string): Uint8Array | null {
  const text = String(value || "");
  if (text.length < 128) return null;
  const out = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i += 1) {
    const code = text.charCodeAt(i);
    if (code > 255) return null;
    out[i] = code;
  }
  return bytesLookLikePdf(out) ? out : null;
}

function walkForPdfBytes(value: unknown, depth = 0): Uint8Array | null {
  if (depth > 14 || value == null) return null;
  if (typeof value === "string") {
    const fromB64 = decodeBase64AttachmentBytes(value);
    if (fromB64 && bytesLookLikePdf(fromB64)) return fromB64;
    return latin1StringToPdfBytes(value);
  }
  if (Array.isArray(value)) {
    for (const item of value) {
      const found = walkForPdfBytes(item, depth + 1);
      if (found) return found;
    }
    return null;
  }
  if (typeof Blob !== "undefined" && value instanceof Blob) {
    return null;
  }
  const rec = asRecord(value);
  if (!rec) return null;
  for (const key of ["statusMessage", "statusInfo", "body", "content", "output", "response", "data", "details", "Details"]) {
    const found = walkForPdfBytes(rec[key], depth + 1);
    if (found) return found;
  }
  for (const item of Object.values(rec)) {
    const found = walkForPdfBytes(item, depth + 1);
    if (found) return found;
  }
  return null;
}

function fileFromInvokeBinaryDownload(result: unknown, fileName: string, fallback: File): File {
  if (typeof File !== "undefined" && result instanceof File) return result;
  if (typeof Blob !== "undefined" && result instanceof Blob) {
    return new File([result], fileName, { type: fallback.type || result.type });
  }
  const pdfBytes = walkForPdfBytes(result) || walkForBinaryBytes(result);
  if (pdfBytes) {
    const type = bytesLookLikePdf(pdfBytes) ? "application/pdf" : fallback.type || "application/octet-stream";
    return new File([pdfBytes], fileName, { type });
  }
  return fileFromCrmFilesGet(result, fileName, fallback);
}

async function downloadWorkdriveViaSdkHttp(fileId: string, fileName: string, fallback: File): Promise<File | null> {
  await initZohoWidget();
  const httpGet = getSdk()?.CRM?.HTTP?.get;
  if (!httpGet) return null;
  const url = `${zohoApiBase()}/workdrive/api/v1/download/${encodeURIComponent(fileId)}`;
  try {
    const result = await withInvokeTimeout(
      Promise.resolve(httpGet({ url })),
      "HTTP.get workdrive download",
      AZURE_UPLOAD_TIMEOUT_MS,
    );
    const file = fileFromInvokeBinaryDownload(result, fileName, fallback);
    return file.size > 0 ? file : null;
  } catch (error) {
    console.warn("HTTP.get WorkDrive download failed", error);
    return null;
  }
}

async function downloadWorkdriveViaDevApi(fileId: string, fileName: string): Promise<File | null> {
  if (!import.meta.env.DEV) return null;
  try {
    const res = await fetch(`/api/workdrive/download/${encodeURIComponent(fileId)}`);
    if (!res.ok) return null;
    const blob = await res.blob();
    if (!blob.size) return null;
    return new File([blob], fileName, { type: blob.type || "application/pdf" });
  } catch (error) {
    console.warn("Dev WorkDrive download failed", error);
    return null;
  }
}

/** WorkDrive / CRM file id from Deal `WD_File_ID` (plain id, URL, or lookup object). */
export function workdriveFileIdFromDealRecord(record: Record<string, unknown> | null | undefined): string {
  const raw = record?.WD_File_ID ?? record?.wd_file_id;
  if (raw == null) return "";
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    if (!trimmed) return "";
    const fromUrl =
      trimmed.match(/\/file\/([a-z0-9]+)/i)?.[1] || trimmed.match(/\/download\/([a-z0-9]+)/i)?.[1];
    if (fromUrl) return fromUrl;
    return trimmed;
  }
  const rec = asRecord(raw);
  if (rec) return String(rec.id || rec.Id || rec.file_id || rec.file_Id || "").trim();
  return String(raw).trim();
}

function fileFromCrmFilesGet(result: unknown, fileName: string, fallback: File): File {
  if (typeof File !== "undefined" && result instanceof File) return result;
  if (typeof Blob !== "undefined" && result instanceof Blob) {
    return new File([result], fileName, { type: fallback.type || result.type });
  }
  const rec = asRecord(result);
  const details = asRecord(rec?.details) || asRecord(rec?.Details);
  const candidates: unknown[] = [
    result,
    rec?.body,
    rec?.statusMessage,
    rec?.output,
    rec?.content,
    rec?.file,
    details?.statusMessage,
    details?.output,
    details?.body,
    details?.content,
  ];
  for (const candidate of candidates) {
    if (typeof File !== "undefined" && candidate instanceof File) return candidate;
    if (typeof Blob !== "undefined" && candidate instanceof Blob) {
      return new File([candidate], fileName, { type: fallback.type || candidate.type });
    }
    if (typeof candidate === "string") {
      const bytes = decodeBase64AttachmentBytes(candidate) || decodePossiblyBase64(candidate);
      if (bytes) {
        const type = bytesLookLikePdf(bytes)
          ? "application/pdf"
          : fallback.type || "application/octet-stream";
        return new File([bytes], fileName, { type });
      }
    }
  }
  return fallback;
}

async function uploadPickerToCrmFiles(file: File): Promise<{ fileId: string; fileName: string }> {
  const fileName = claimFileAzureName(file);
  await initZohoWidget();
  try {
    const result = await invokeConnection(zohoConnectionName(), {
      url: `${zohoApiBase()}/crm/v2/files`,
      method: "POST",
      type: "POST",
      files: file,
      timeoutMs: AZURE_UPLOAD_TIMEOUT_MS,
    });
    const fileId = extractCrmUploadedFileId(result);
    if (fileId) return { fileId, fileName };
  } catch (error) {
    console.warn("zdbconnection POST /crm/v2/files failed; trying HTTP.post", error);
  }
  const httpPost = getSdk()?.CRM?.HTTP?.post;
  if (httpPost) {
    try {
      const result = await withWriteTimeout(
        Promise.resolve(
          httpPost({
            url: `${zohoApiBase()}/crm/v2/files`,
            body: {
              FILE: {
                fileParam: "file",
                file,
              },
            },
          }),
        ),
        "CRM HTTP.post /crm/v2/files",
      );
      const fileId = extractCrmUploadedFileId(result);
      if (fileId) return { fileId, fileName };
    } catch (error) {
      console.warn("ZOHO.CRM.HTTP.post /crm/v2/files failed", error);
    }
  }
  throw new Error(`${fileName} could not be uploaded to CRM files.`);
}

async function readClaimFileUpload(claimFileId: string, fallbackName: string): Promise<{ fileId: string; fileName: string }> {
  const record = await getCrmModuleRecord("Claim_Files", claimFileId);
  const meta = extractFileUploadMeta(record);
  if (meta?.fileId) return { fileId: meta.fileId, fileName: meta.fileName || fallbackName };
  throw new Error("Claim_Files.File_Upload did not return file_Id.");
}

/** Same hop as CRM: invokeurl GET /crm/v3/files?id= via zcrm / zdbconnection (Bearer is correct here). */
async function downloadCrmV3File(fileId: string, fileName: string, fallback: File): Promise<File> {
  const result = await invokeConnection(zohoConnectionName(), {
    url: `${zohoApiBase()}/crm/v3/files?id=${encodeURIComponent(fileId)}`,
    method: "GET",
    detailed: true,
    timeoutMs: AZURE_UPLOAD_TIMEOUT_MS,
  });
  return fileFromCrmFilesGet(result, fileName, fallback);
}

function walkAzureBlobUrl(value: unknown, depth = 0): string {
  if (value == null || depth > 6) return "";
  if (typeof value === "string") {
    const match = value.match(/https:\/\/[^\s"'<>]+\.blob\.core\.windows\.net\/[^\s"'<>?]+/i);
    return match ? stripAzureQuery(match[0]) : "";
  }
  if (Array.isArray(value)) {
    for (const item of value) {
      const found = walkAzureBlobUrl(item, depth + 1);
      if (found) return found;
    }
    return "";
  }
  const rec = asRecord(value);
  if (!rec) return "";
  for (const key of ["url", "fileUrl", "file_url", "file_address", "address", "location", "href"]) {
    const found = walkAzureBlobUrl(rec[key], depth + 1);
    if (found) return found;
  }
  return walkAzureBlobUrl(rec.data ?? rec.body ?? rec.details ?? rec.Details ?? rec.result, depth + 1);
}

function helperUploadLooksOk(result: unknown): boolean {
  if (pickAzureHelperError(result)) return false;
  const rec = asRecord(result);
  if (!rec) return false;
  if (walkAzureBlobUrl(result)) return true;
  const blob = compactJson(result);
  if (/Failed to upload file to Azure|file upload \(['"](?:content|file|getFile)['"]\)|url.+filename must be provided|Only http and https URLs are supported/i.test(blob)) {
    return false;
  }
  if (rec.ok === true) return true;
  return /uploaded to azure|upload(?:ed)? successfully/i.test(blob);
}

/**
 * zoho-helper POST /api/v1/upload-to-azure (helper docs + packed config.js).
 * Official widget hop is ZOHO.CRM.HTTP.post (multipart field `content`).
 * CONNECTION.invoke `url` is reserved — never put a download URL on the parameters object.
 */
async function tryHelperUploadToAzure(
  file: File,
  fileName: string,
  destUrl: string,
): Promise<{ url: string } | { error: unknown }> {
  const helperUrl = AZURE_HELPER_UPLOAD_URL;
  await initZohoWidget();
  let lastError: unknown;

  const fromResult = (result: unknown): string | null => {
    const found = walkAzureBlobUrl(result);
    if (found) return found;
    if (helperUploadLooksOk(result)) return destUrl;
    const helperErr = pickAzureHelperError(result);
    if (helperErr) lastError = Object.assign(new Error(helperErr), { azureHelper: true, zoho: result });
    return null;
  };

  const httpPost = getSdk()?.CRM?.HTTP?.post;
  if (httpPost) {
    try {
      const result = await withInvokeTimeout(
        Promise.resolve(
          httpPost({
            url: helperUrl,
            params: { filename: fileName },
            parameters: { filename: fileName },
            headers: {},
            body: {
              FILE: {
                fileParam: "content",
                file,
              },
            },
          }),
        ),
        "HTTP.post helper content",
        AZURE_UPLOAD_TIMEOUT_MS,
      );
      const uploaded = fromResult(result);
      if (uploaded) {
        console.log("Azure helper HTTP.post content", { file: fileName, size: file.size });
        return { url: uploaded };
      }
    } catch (error) {
      lastError = error;
      console.warn("ZOHO.CRM.HTTP.post helper content failed", redactSecrets(error));
    }
  }

  const helperInvokes: Array<{ label: string; request: ConnectionRequest }> = [
    {
      label: "helper-content",
      request: {
        url: helperUrl,
        method: "POST",
        type: "POST",
        param_type: 1,
        parameters: { filename: fileName },
        files: { content: file },
        detailed: true,
        timeoutMs: AZURE_UPLOAD_TIMEOUT_MS,
      },
    },
    {
      label: "helper-getFile",
      request: {
        url: helperUrl,
        method: "POST",
        type: "POST",
        param_type: 1,
        parameters: { filename: fileName },
        files: file,
        detailed: true,
        timeoutMs: AZURE_UPLOAD_TIMEOUT_MS,
      },
    },
  ];

  for (const hop of helperInvokes) {
    try {
      const result = await invokeConnection(zohoConnectionName(), hop.request);
      const uploaded = fromResult(result);
      if (uploaded) {
        console.log("Azure helper POST", { file: fileName, size: file.size, via: hop.label });
        return { url: uploaded };
      }
    } catch (error) {
      lastError = error;
      console.warn(`zdbconnection ${hop.label} failed`, redactSecrets(error));
    }
  }

  return {
    error:
      lastError ||
      Object.assign(new Error("Either a file upload ('content') or a 'url' with 'filename' must be provided"), {
        azureHelper: true,
      }),
  };
}

function httpAzureLooksOk(result: unknown): boolean {
  if (pickAzureHelperError(result)) return false;
  const rec = asRecord(result);
  const details = asRecord(rec?.details) || asRecord(rec?.Details);
  const httpCode = Number(details?.CODE ?? details?.code ?? rec?.statusCode ?? rec?.status ?? 0);
  if (httpCode === 201 || httpCode === 200) return true;
  const blob = compactJson(result);
  return /<Status>Created<\/Status>|\bCreated\b/i.test(blob) && !/<Error[\s>]/i.test(blob);
}

/**
 * ZOHO.CRM.HTTP.put — Zoho servers, not iframe fetch, not zdbconnection Bearer.
 * Same headers as helper uploadToAzure. SAS stays on the query and is never logged.
 */
async function tryHttpPutAzure(file: File, putUrl: string): Promise<boolean> {
  const httpPut = getSdk()?.CRM?.HTTP?.put;
  if (!httpPut) return false;
  const headers = azureBlobPutHeaders();
  const bodies: unknown[] = [
    { FILE: { fileParam: "file", file } },
    file,
  ];
  for (const body of bodies) {
    try {
      const result = await withInvokeTimeout(
        Promise.resolve(
          httpPut({
            url: putUrl,
            headers,
            body,
          }),
        ),
        "HTTP.put Azure blob",
        AZURE_UPLOAD_TIMEOUT_MS,
      );
      if (httpAzureLooksOk(result) || helperUploadLooksOk(result)) {
        console.log("Azure HTTP.put", { file: file.name, size: file.size, via: "http-put-201" });
        return true;
      }
      const rec = asRecord(result);
      const details = asRecord(rec?.details) || asRecord(rec?.Details);
      const httpCode = Number(details?.CODE ?? details?.code ?? rec?.statusCode ?? 0);
      if (httpCode === 403 || azureAuthFailedFromBody(httpCode, compactJson(result))) {
        throw azurePutAuthError(httpCode || 403);
      }
    } catch (error) {
      if (asRecord(error)?.azureBlobPut === true) throw error;
      console.warn("ZOHO.CRM.HTTP.put Azure blob failed", redactSecrets(error));
    }
  }
  return false;
}

/**
 * Helper POST first (docs). If that cannot deliver the file, HTTP.put the blob
 * with BlockBlob / x-ms-date / x-ms-version 2022-11-02. Never zdbconnection PUT.
 */
export async function tryUploadToAzure(file: File, claimNumber: string): Promise<AzureUploadResult> {
  if (!file) throw azureUploadError("attachment", "No file was provided.");
  const fileName = claimFileAzureName(file);
  const claim = String(claimNumber || "").trim();
  if (!claim) throw azureUploadError(fileName, "Missing claim number.");
  if (file.size > MAX_AZURE_FILE_BYTES) {
    throw azureUploadError(fileName, "File is larger than 15 MB.");
  }
  let byClaim = azureUploadCache.get(file);
  if (!byClaim) {
    byClaim = new Map();
    azureUploadCache.set(file, byClaim);
  }
  const cached = byClaim.get(claim);
  if (cached) return cached;
  const settings = await loadAzureBlobSettings();
  const destUrl = claimFileAzureAddress(settings.account, settings.container, claim, fileName);
  const destPath = claimFileAzurePath(claim, fileName);
  const claimDestUrl = `https://${settings.account}.blob.core.windows.net/${settings.container}/${claim}/other_files/${encodeURIComponent(fileName)}`;
  const pending = (async () => {
    const helper = await tryHelperUploadToAzure(file, fileName, destUrl);
    if ("url" in helper) return { url: stripAzureQuery(helper.url), path: destPath };
    if (settings.sasToken) {
      const targets = [
        { url: destUrl, path: destPath },
        { url: claimDestUrl, path: `${claim}/other_files/${fileName}` },
      ];
      for (const target of targets) {
        const ok = await tryHttpPutAzure(file, azureBlobPutUrl(target.url, settings.sasToken));
        if (ok) return { url: target.url, path: target.path };
      }
    }
    throw mapAzureUploadError(fileName, helper.error);
  })().catch((error) => {
    byClaim?.delete(claim);
    if (asRecord(error)?.azureOrgVarsMissing === true) throw error;
    throw mapAzureUploadError(fileName, error);
  });
  byClaim.set(claim, pending);
  return pending;
}

function fileCreatedTimeCandidates(fileDate: string): string[] {
  const day = String(fileDate || "").trim();
  if (!day) return [];
  const unique = new Set([day, `${day}T00:00:00`, `${day}T00:00:00+00:00`]);
  return [...unique];
}

export type ClaimFileInput = {
  file: File;
  correspondenceType: string;
  fileDate: string;
  fileType: string;
  claimNumber: string;
};

function claimFileMetadataFields(
  item: ClaimFileInput,
  fileName: string,
  options: { updatedBy?: string },
): Record<string, unknown> {
  const times = fileCreatedTimeCandidates(item.fileDate);
  const fields: Record<string, unknown> = {
    Name: fileName,
    Correspondence_Type: item.correspondenceType,
    file_type: item.fileType,
  };
  if (options.updatedBy) fields.Updated_By = options.updatedBy;
  if (times[0]) fields.File_Created_Time = times[0];
  return fields;
}

async function createClaimFileWithUpload(
  item: ClaimFileInput,
  options: { updatedBy?: string } = {},
): Promise<{ claimFileId: string; fileId: string; fileName: string }> {
  const fileName = claimFileAzureName(item.file);
  const metadata = claimFileMetadataFields(item, fileName, options);
  let uploaded: { fileId: string; fileName: string } | null = null;
  try {
    uploaded = await uploadPickerToCrmFiles(item.file);
  } catch (error) {
    console.warn("CRM /crm/v2/files upload failed; trying insertRecord File_Upload", error);
  }

  const fileUploadShapes: Record<string, unknown>[] = [];
  if (uploaded?.fileId) {
    fileUploadShapes.push({ File_Upload: [{ file_id: uploaded.fileId }] });
    fileUploadShapes.push({ File_Upload: [{ file_Id: uploaded.fileId }] });
  }
  fileUploadShapes.push({ File_Upload: item.file });

  let claimFileId = "";
  let lastError: unknown;
  for (const shape of fileUploadShapes) {
    try {
      const created = await insertCrmRecordWithFallbacks("Claim_Files", [{ ...metadata, ...shape }]);
      claimFileId = extractCreatedId(created);
      if (claimFileId) break;
    } catch (error) {
      lastError = error;
    }
  }

  if (!claimFileId) {
    const created = await insertCrmRecordWithFallbacks("Claim_Files", [metadata]);
    claimFileId = extractCreatedId(created);
  }
  if (!claimFileId) {
    throw lastError || new Error("Claim_Files insert did not return an id.");
  }

  if (uploaded?.fileId) {
    try {
      await updateCrmRecord("Claim_Files", claimFileId, { File_Upload: [{ file_id: uploaded.fileId }] });
    } catch (error) {
      console.warn("Claim_Files File_Upload update failed", error);
    }
  }

  let meta: { fileId: string; fileName: string } | null = null;
  try {
    meta = await readClaimFileUpload(claimFileId, uploaded?.fileName || fileName);
  } catch {
    meta = null;
  }
  if (!meta?.fileId) {
    const attach = await attachCrmFile("Claim_Files", claimFileId, item.file, { timeoutMs: AZURE_UPLOAD_TIMEOUT_MS });
    if (!attach.ok && !attach.skipped) {
      console.warn("ZOHO.CRM.API.attachFile Claim_Files failed", attach.error);
    }
    try {
      meta = await readClaimFileUpload(claimFileId, uploaded?.fileName || fileName);
    } catch (error) {
      if (uploaded?.fileId) {
        meta = { fileId: uploaded.fileId, fileName: uploaded.fileName || fileName };
      } else {
        throw error;
      }
    }
  }
  if (!meta?.fileId) throw new Error("Claim_Files.File_Upload did not return file_Id.");
  console.log("Claim_Files File_Upload", { claimFileId, fileName: meta.fileName, hasFileId: true });
  return { claimFileId, fileId: meta.fileId, fileName: meta.fileName };
}

/**
 * Claim_Files first, then zoho-helper multipart `content` or Azure PUT
 * (x-ms-blob-type / x-ms-date / x-ms-version 2022-11-02). No new Deluge.
 */
export async function createClaimFileAndLink(
  dealId: string,
  item: ClaimFileInput,
  options: { updatedBy?: string } = {},
): Promise<{ claimFileId: string; fileAddress: string; filePath: string }> {
  const parent = String(dealId || "").trim();
  if (!parent || !item?.file) throw new Error("Missing Deal id or file.");
  const fileName = claimFileAzureName(item.file);
  if (item.file.size > MAX_AZURE_FILE_BYTES) {
    throw azureUploadError(fileName, "File is larger than 15 MB.");
  }

  const created = await createClaimFileWithUpload(item, options);

  let azure: AzureUploadResult;
  try {
    azure = await tryUploadToAzure(item.file, item.claimNumber);
  } catch (firstError) {
    try {
      console.log("CRM files GET", { fileName: created.fileName, hasFileId: Boolean(created.fileId) });
      const putFile = await downloadCrmV3File(created.fileId, created.fileName || fileName, item.file);
      azure = await tryUploadToAzure(putFile, item.claimNumber);
    } catch (retryError) {
      console.warn("Azure upload retry after CRM files GET failed", redactSecrets(retryError));
      throw mapAzureUploadError(fileName, firstError);
    }
  }

  const fileAddress = stripAzureQuery(azure.url);
  if (!fileAddress || !/blob\.core\.windows\.net/i.test(fileAddress)) {
    throw azureUploadError(fileName);
  }

  try {
    await updateCrmRecord("Claim_Files", created.claimFileId, {
      file_address: fileAddress,
      file_path: azure.path,
    });
  } catch (error) {
    console.warn("Claim_Files file_address update failed", error);
    throw azureUploadError(fileName, formatUnknownError(error));
  }

  await insertCrmRecordWithFallbacks("Claim_Files_X_Claims", [
    { Claim_Numbers: lookupRef(parent), Attached_Files: lookupRef(created.claimFileId) },
    { Name: `${parent}-${created.claimFileId}`, Claim_Numbers: parent, Attached_Files: created.claimFileId },
  ]);
  return { claimFileId: created.claimFileId, fileAddress, filePath: azure.path };
}

export type SyncQueueCheck = {
  inQueue: string[];
  skipped: boolean;
};

/** Optional payment-queue gate. 4s timeout / CORS skips submit block — never blocks Deal update. */
export async function checkClaimsInSyncQueue(claimNumbers: string[]): Promise<SyncQueueCheck> {
  const numbers = (claimNumbers || []).map((value) => String(value || "").trim()).filter(Boolean);
  if (!numbers.length) return { inQueue: [], skipped: false };
  const response = await fetchHelper("https://zoho-helper.condata.com/api/v2/claims/is-in-sync-queue", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ claimNumbers: numbers }),
  });
  if (!response) return { inQueue: [], skipped: true };
  try {
    const data = parseMaybeJson(await response.text());
    const rec = asRecord(data);
    const raw = rec?.inQueue ?? rec?.in_queue ?? asRecord(rec?.responseText)?.inQueue;
    const list = Array.isArray(raw)
      ? raw.map((item) => String(item))
      : typeof raw === "string"
        ? raw.split(/[,%]/).map((item) => item.trim()).filter(Boolean)
        : [];
    return { inQueue: list, skipped: false };
  } catch (error) {
    markHelperFailed();
    console.warn("Payment queue check skipped (CORS or network)", error);
    return { inQueue: [], skipped: true };
  }
}
