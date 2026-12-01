const STORAGE_KEY = "carrierApiOverride";

export const APP_VERSION = typeof __APP_VERSION__ !== "undefined" ? __APP_VERSION__ : "0.0.0";

/** GitHub Pages: do not print OAuth/token diagnostics to the console or UI. */
export function quietOAuthLogs(): boolean {
  return skipZdbConnection();
}
export const DEFAULT_GRAPH_MAILBOX = "correspondence@condata.com";
export const DEFAULT_GRAPH_CONNECTION = "";
/** CRM Organization Variable API name (Setup → Developer Space → Variables). */
export const GRAPH_ORG_VARIABLE = "graph";
/** CRM Organization Variables for Zoho OAuth (refresh token → bearer → Deal PUT). */
export const ZOHO_CLIENT_ID_ORG_VARIABLE = "ZOHO_CLIENT_ID";
export const ZOHO_CLIENT_SECRET_ORG_VARIABLE = "ZOHO_CLIENT_SECRET";
export const ZOHO_REFRESH_TOKEN_ORG_VARIABLE = "ZOHO_REFRESH_TOKEN";
/** UI labels without underscores — getOrgVariable aliases. */
export const ZOHO_CLIENT_ID_ORG_VARIABLE_ALIASES = ["ZOHOCLIENT_ID"];
export const ZOHO_CLIENT_SECRET_ORG_VARIABLE_ALIASES = ["ZOHOCLIENT_SECRET"];
export const ZOHO_REFRESH_TOKEN_ORG_VARIABLE_ALIASES = ["ZOHOREFRESHTOKEN"];
/** Optional JSON fallback if the three SingleLine variables are unreadable. */
export const ZOHO_OAUTH_ORG_VARIABLE = "zoho";
/** Existing CRM REST function that returns Zoho_token_parameters. */
export const GETAPPCONFIG_FUNCTION_NAME = "getappconfigvariable";
export const GETAPPCONFIG_VARIABLE_NAME = "Zoho_token_parameters";
export const GETAPPCONFIG_FUNCTION_URL =
  "https://www.zohoapis.com/crm/v7/functions/getappconfigvariable/actions/execute";
export const GETAPPCONFIG_ZAPIKEY = "1003.48d19c43accd531998fb80ad6346a1c6.2066c78a100fe329b7c9eeb3ba668a54";
/** CRM REST function: WorkDrive PDFs → Graph fileAttachment payloads (standalone.getClaimPdfFiles). */
export const GET_CLAIM_PDF_FILES_FUNCTION_NAME = "getclaimpdffiles";
export const GET_CLAIM_PDF_FILES_FUNCTION_URL =
  "https://www.zohoapis.com/crm/v7/functions/getclaimpdffiles/actions/execute";
/** Azure Blob account, container, and SAS — same getOrgVariable hop as `graph`. */
export const AZURE_ACCOUNT_ORG_VARIABLE = "myAzureAccount";
export const AZURE_CONTAINER_ORG_VARIABLE = "myAzureContainer";
export const AZURE_SAS_ORG_VARIABLE = "sasToken";
/** Matches zoho-helper `uploadToAzure` when org variables are absent. */
export const DEFAULT_AZURE_ACCOUNT = "prodzohofiles";
export const DEFAULT_AZURE_CONTAINER = "claim-files";
export const AZURE_BLOB_API_VERSION = "2022-11-02";
export const AZURE_HELPER_UPLOAD_URL = "https://zoho-helper.condata.com/api/v1/upload-to-azure";
export const DEFAULT_ZOHO_CONNECTION = "zdbconnection";
/** WorkDrive file/download hops (claim PDF from Deal `WD_File_ID`). */
export const DEFAULT_ZOHO_WORKDRIVE_CONNECTION = "zworkdrive";
export const DEFAULT_ZOHO_API = "https://www.zohoapis.com";
/** Same ZDB host as Filed Claims Extract. */
export const ZDB_API_BASE = "https://prod-zoho-data-backend.azurewebsites.net";
export const ZDB_EMAIL_ORG_VARIABLE = "email";
export const ZDB_PASSWORD_ORG_VARIABLE = "password";
export const DEFAULT_ORG_ID = "796073821";
export const DEFAULT_CANVAS_ID = "5540654000130215213";
export const DEFAULT_CRM_UI = "https://crm.zoho.com";
/** Carrier Responses web tab in this CRM org (cloud). */
export const DEFAULT_CARRIER_WEB_TAB = "WebTab29";

function trimSlash(value: string): string {
  return value.replace(/\/+$/, "");
}

function isMixedContentBase(value: string): boolean {
  return typeof location !== "undefined" && location.protocol === "https:" && value.startsWith("http://");
}

function writeStorage(storage: Storage, key: string, value: string) {
  try {
    storage.setItem(key, value);
  } catch {
    /* ignore private-mode failures */
  }
}

function windowConfig(key: keyof Window): string {
  if (typeof window === "undefined") return "";
  const value = window[key];
  return typeof value === "string" ? value.trim() : "";
}

export type PagesZohoOauthBootstrap = {
  client_id: string;
  client_secret: string;
  refresh_token: string;
  accounts_url?: string;
  api_url?: string;
  grant_type?: string;
  access_token?: string;
  access_token_expires_at?: number;
  access_token_issued_at?: number;
};

/** Pages publish injects OAuth from build .env when CRM getOrgVariable is unavailable. */
export type PagesCrmUserBootstrap = {
  email: string;
  name: string;
  status?: string;
  role?: string;
};

export type PagesGraphOauthBootstrap = {
  tenant_id: string;
  client_id: string;
  client_secret: string;
  scope: string;
  grant_type: string;
  access_token?: string;
  access_token_expires_at?: number;
  access_token_issued_at?: number;
  mailbox?: string;
};

export function readPagesGraphOauthBootstrap(): PagesGraphOauthBootstrap | null {
  if (typeof window === "undefined") return null;
  const raw = window.__CARRIER_GRAPH_OAUTH__;
  if (!raw || typeof raw !== "object") return null;
  const tenant_id = String((raw as PagesGraphOauthBootstrap).tenant_id || "").trim();
  const client_id = String((raw as PagesGraphOauthBootstrap).client_id || "").trim();
  const client_secret = String((raw as PagesGraphOauthBootstrap).client_secret || "").trim();
  const access_token = String((raw as PagesGraphOauthBootstrap).access_token || "").trim();
  if (!tenant_id || !client_id) return null;
  if (!access_token && !client_secret) return null;
  const access_token_expires_at = Number((raw as PagesGraphOauthBootstrap).access_token_expires_at || 0);
  return {
    tenant_id,
    client_id,
    client_secret,
    scope: String((raw as PagesGraphOauthBootstrap).scope || "https://graph.microsoft.com/.default").trim(),
    grant_type: String((raw as PagesGraphOauthBootstrap).grant_type || "client_credentials").trim(),
    ...(access_token ? { access_token, access_token_expires_at } : {}),
    mailbox: String((raw as PagesGraphOauthBootstrap).mailbox || getGraphMailbox()).trim(),
  };
}

export function pagesPublishedGraphReady(): boolean {
  const boot = readPagesGraphOauthBootstrap();
  return Boolean(boot?.access_token && Number(boot.access_token_expires_at || 0) > Date.now() + 15_000);
}

export function readPagesCrmUsersBootstrap(): PagesCrmUserBootstrap[] {
  if (typeof window === "undefined") return [];
  const raw = window.__CARRIER_CRM_USERS__;
  if (!Array.isArray(raw)) return [];
  return raw
    .map((row) => {
      const rec = row as PagesCrmUserBootstrap;
      const email = String(rec.email || "").trim();
      if (!email) return null;
      return {
        email,
        name: String(rec.name || "").trim(),
        status: String(rec.status || "").trim(),
        role: String(rec.role || "").trim(),
      };
    })
    .filter((row): row is PagesCrmUserBootstrap => Boolean(row));
}

export function readPagesZohoOauthBootstrap(): PagesZohoOauthBootstrap | null {
  if (typeof window === "undefined") return null;
  const raw = window.__CARRIER_ZOHO_OAUTH__;
  if (!raw || typeof raw !== "object") return null;
  const client_id = String((raw as PagesZohoOauthBootstrap).client_id || "").trim();
  const client_secret = String((raw as PagesZohoOauthBootstrap).client_secret || "").trim();
  const refresh_token = String((raw as PagesZohoOauthBootstrap).refresh_token || "").trim();
  if (!client_id || !client_secret || !refresh_token) return null;
  const access_token = String((raw as PagesZohoOauthBootstrap).access_token || "").trim();
  const access_token_expires_at = Number((raw as PagesZohoOauthBootstrap).access_token_expires_at || 0);
  const access_token_issued_at = Number((raw as PagesZohoOauthBootstrap).access_token_issued_at || 0);
  return {
    client_id,
    client_secret,
    refresh_token,
    accounts_url: String((raw as PagesZohoOauthBootstrap).accounts_url || "https://accounts.zoho.com").trim(),
    api_url: String((raw as PagesZohoOauthBootstrap).api_url || DEFAULT_ZOHO_API).trim(),
    grant_type: String((raw as PagesZohoOauthBootstrap).grant_type || "refresh_token").trim(),
    ...(access_token ? { access_token, access_token_expires_at, access_token_issued_at } : {}),
  };
}

export function getGraphMailbox(): string {
  return windowConfig("__CARRIER_GRAPH_MAILBOX__") || DEFAULT_GRAPH_MAILBOX;
}

export function graphConnectionName(): string {
  return windowConfig("__CARRIER_GRAPH_CONNECTION__") || DEFAULT_GRAPH_CONNECTION;
}

/** CRM standalone function API name for Graph (external hosting). Set in Pages config.js only. */
export function graphProxyFunctionName(): string {
  return windowConfig("__CARRIER_GRAPH_FUNCTION__");
}

export function zohoConnectionName(): string {
  return windowConfig("__CARRIER_ZOHO_CONNECTION__") || DEFAULT_ZOHO_CONNECTION;
}

export function workdriveConnectionName(): string {
  return windowConfig("__CARRIER_ZOHO_WORKDRIVE_CONNECTION__") || DEFAULT_ZOHO_WORKDRIVE_CONNECTION;
}

export function zohoApiBase(): string {
  return trimSlash(windowConfig("__CARRIER_ZOHO_API__") || DEFAULT_ZOHO_API);
}

export function zohoOrgId(): string {
  return windowConfig("__CARRIER_ZOHO_ORG_ID__") || DEFAULT_ORG_ID;
}

export function zohoCanvasId(): string {
  return windowConfig("__CARRIER_ZOHO_CANVAS_ID__") || DEFAULT_CANVAS_ID;
}

export function zohoCrmUiUrl(): string {
  return trimSlash(windowConfig("__CARRIER_ZOHO_CRM_UI__") || DEFAULT_CRM_UI);
}

/** Optional server CRM proxy URL (not used on GitHub Pages — CRM uses Zoho SDK in iframe). */
export function pagesApiBase(): string {
  return trimSlash(windowConfig("__CARRIER_PAGES_API__") || "");
}

/** External widget hosting: never CONNECTION.invoke(zdbconnection); Graph via Deluge proxy only. */
export function skipZdbConnection(): boolean {
  if (graphProxyFunctionName()) return true;
  if (windowConfig("__CARRIER_SKIP_ZDBCONNECTION__")) return true;
  const mode = windowConfig("__CARRIER_WIDGET_MODE__");
  if (/^(pages|external|github)$/i.test(mode)) return true;
  if (typeof location !== "undefined" && /\.github\.io$/i.test(location.hostname)) return true;
  return false;
}

export const EXTERNAL_GRAPH_SETUP_BANNER =
  "Mail could not load from Microsoft Graph. On external hosting use standalone CRM function carrier_graph_proxy and org variable graph (tenant_id, client_id, client_secret, scope, grant_type). Do not use zdbconnection for Graph.";

const ZIP_GRAPH_SETUP_BANNER =
  "Mail could not load from Microsoft Graph. Allow login.microsoftonline.com and graph.microsoft.com on connection zdbconnection (or their HTTP connector).";

/** User-facing Graph setup line (never mentions zdbconnection on GitHub Pages / graph proxy). */
export function graphInboxSetupBanner(): string {
  return skipZdbConnection() ? EXTERNAL_GRAPH_SETUP_BANNER : ZIP_GRAPH_SETUP_BANNER;
}

/** Zoho appends `user_id` on the hosted web tab when configured — read from the query string only. */
export function readWidgetUserId(): string {
  if (typeof window === "undefined") return "";
  try {
    const fromSdk = window._zdksdk?.getContext?.()?.QueryParams;
    const sdkId = fromSdk && (fromSdk.user_id || fromSdk.userId || fromSdk.zuid);
    if (sdkId) return String(sdkId).trim();
  } catch {
    /* ignore */
  }
  try {
    return (
      new URLSearchParams(window.location.search).get("user_id") ||
      new URLSearchParams(window.location.search).get("userId") ||
      ""
    ).trim();
  } catch {
    return "";
  }
}

export function dealCanvasUrl(dealId: string | null | undefined): string | null {
  if (!dealId) return null;
  return `${zohoCrmUiUrl()}/crm/org${zohoOrgId()}/tab/Potentials/${dealId}/canvas/${zohoCanvasId()}`;
}

export function dealSearchUrl(claimNumber: string): string {
  const word = String(claimNumber || "").trim();
  return `${zohoCrmUiUrl()}/crm/org${zohoOrgId()}/search?searchword=${encodeURIComponent(word)}`;
}

/** Deal/claim ids are 10 + 5 or 6 digits (1032824 or 10132120). Prefer the longer match. */
const CLAIM_DEEP_LINK_RE = /^10\d{5,6}$/;

export function extractClaimNumber(value: unknown): string {
  const match = String(value || "").match(/\b10\d{5,6}\b/);
  return match && CLAIM_DEEP_LINK_RE.test(match[0]) ? match[0] : "";
}

function claimFromSearchParams(params: URLSearchParams): string {
  for (const key of ["claim", "claimNumber", "Claim", "claim_number", "Deal_Name", "deal_name", "DealName", "Deal Name"]) {
    const found = extractClaimNumber(params.get(key) || "");
    if (found) return found;
  }
  const nestedHash = String(params.get("hash") || "").replace(/^[#?]/, "");
  if (!nestedHash) return "";
  const nested = extractClaimNumber(nestedHash);
  if (nested) return nested;
  try {
    const inner = new URLSearchParams(nestedHash);
    for (const key of ["claim", "claimNumber", "Claim", "claim_number", "Deal_Name", "deal_name", "DealName"]) {
      const found = extractClaimNumber(inner.get(key) || "");
      if (found) return found;
    }
  } catch {
    /* ignore */
  }
  return "";
}

/** Claim number from ?claim= / ?claimNumber= or #claim= on a CRM/widget URL. */
export function readClaimDeepLink(search = "", hash = ""): string {
  const fromParams = (raw: string) => {
    const text = String(raw || "").replace(/^[#?]/, "");
    if (!text) return "";
    try {
      return claimFromSearchParams(new URLSearchParams(text));
    } catch {
      return "";
    }
  };
  return fromParams(hash) || fromParams(search);
}

export function readClaimFromHref(href: string): string {
  const text = String(href || "").trim();
  if (!text) return "";
  try {
    const url = new URL(text, typeof window !== "undefined" ? window.location.href : "https://crm.zoho.com");
    return readClaimDeepLink(url.search, url.hash) || claimFromSearchParams(url.searchParams);
  } catch {
    return "";
  }
}

export function readClaimFromParamMap(params: Record<string, unknown> | null | undefined): string {
  if (!params) return "";
  for (const key of ["claim", "claimNumber", "Claim", "claim_number", "Deal_Name", "deal_name", "DealName"]) {
    const found = extractClaimNumber(params[key]);
    if (found) return found;
  }
  return "";
}
export function readDealIdFromHref(href: string): string {
  const text = String(href || "").trim();
  if (!text) return "";
  const match =
    text.match(/\/tab\/Potentials\/(\d{10,})(?:\/|$|\?|#)/i) ||
    text.match(/\/Potentials\/(\d{10,})(?:\/|$|\?|#)/i) ||
    text.match(/[?&](?:recordId|RecordID|entityId|EntityId|id)=(\d{10,})/i);
  return match ? match[1] : "";
}

function isZohoCloudHref(href: string): boolean {
  return /(?:^|[/.])(zoho\.com|zwidgets\.com|zohopublic\.com|zohousercontent\.com)(?:[/:]|$)/i.test(href);
}

export function widgetMode(): string {
  return windowConfig("__CARRIER_WIDGET_MODE__");
}

/** Related-list zip only. Stays on the Deal and filters by Deal_Name. */
export function isRelatedListWidget(): boolean {
  return widgetMode() === "related_list";
}

export function carrierWebTab(): string {
  return windowConfig("__CARRIER_WEB_TAB__") || DEFAULT_CARRIER_WEB_TAB;
}

/**
 * Carrier Responses web tab only. Never WebTab28. Never ?query (Zoho Invalid URL).
 * Example: https://crm.zoho.com/crm/org796073821/tab/WebTab29
 */
export function carrierResponsesTabUrl(): string {
  return `${zohoCrmUiUrl()}/crm/org${zohoOrgId()}/tab/${carrierWebTab()}`;
}

/**
 * Cloud Deal-record link. Zoho rejects ?query on /tab/WebTab29 (Invalid URL).
 */
export function carrierResponsesClaimUrl(claimNumber: string, _dealId?: string | null): string {
  const claim = extractClaimNumber(claimNumber) || String(claimNumber || "").trim();
  return claim ? `${carrierResponsesTabUrl()}#claim=${encodeURIComponent(claim)}` : carrierResponsesTabUrl();
}

const CLAIM_HANDOFF_KEY = "carrierResponses_webTabClaim";
const CLAIM_HANDOFF_MS = 120_000;

export function handoffClaimToWebTab(claim: string) {
  const value = extractClaimNumber(claim);
  if (!value || typeof localStorage === "undefined") return;
  try {
    localStorage.setItem(CLAIM_HANDOFF_KEY, JSON.stringify({ claim: value, t: Date.now() }));
  } catch {
    /* ignore */
  }
  rememberClaimDeepLink(value);
}

export function takeHandoffClaim(): string {
  if (typeof localStorage === "undefined") return "";
  try {
    const raw = localStorage.getItem(CLAIM_HANDOFF_KEY);
    if (!raw) return "";
    const rec = JSON.parse(raw) as { claim?: string; t?: number };
    const claim = extractClaimNumber(rec?.claim || "");
    const age = Date.now() - Number(rec?.t || 0);
    if (!claim || age > CLAIM_HANDOFF_MS) {
      localStorage.removeItem(CLAIM_HANDOFF_KEY);
      return "";
    }
    localStorage.removeItem(CLAIM_HANDOFF_KEY);
    rememberClaimDeepLink(claim);
    return claim;
  } catch {
    return "";
  }
}

export function zohoCloudWidgetHref(href: string): string {
  const text = String(href || "").trim();
  return isZohoCloudHref(text) ? text : "";
}

const CLAIM_SESSION_KEY = "carrierResponses_claim";

export function rememberClaimDeepLink(claim: string) {
  const value = extractClaimNumber(claim);
  if (!value || typeof sessionStorage === "undefined") return;
  try {
    sessionStorage.setItem(CLAIM_SESSION_KEY, value);
  } catch {
    /* ignore */
  }
}

export function forgetClaimDeepLink() {
  if (typeof sessionStorage === "undefined") return;
  try {
    sessionStorage.removeItem(CLAIM_SESSION_KEY);
  } catch {
    /* ignore */
  }
}

export function recalledClaimDeepLink(): string {
  if (typeof sessionStorage === "undefined") return "";
  try {
    return extractClaimNumber(sessionStorage.getItem(CLAIM_SESSION_KEY) || "");
  } catch {
    return "";
  }
}

export const BULK_UPDATER_FORM_URL =
  "https://creatorapp.zoho.com/zohoadmin_condata/stage-bulk-updater/#Form:Updater_Form?Claims=";

export function bulkUpdaterUrl(claimNumbers: string[]): string {
  const claims = claimNumbers.map((number) => String(number || "").trim()).filter(Boolean).join(",");
  return `${BULK_UPDATER_FORM_URL}${claims}`;
}

function usableOverride(value?: string | null): string {
  const trimmed = trimSlash(String(value || "").trim());
  if (!trimmed) return "";
  if (isMixedContentBase(trimmed)) return "";
  return trimmed;
}

export function getOptionalApiBase(): string {
  if (!import.meta.env.DEV || typeof window === "undefined") return "";
  return usableOverride(window.__CARRIER_API_BASE__);
}

/** Local Vite only. The widget zip never uses an Express origin. */
export function listApiBases(): string[] {
  if (!import.meta.env.DEV) return [];
  const primary = getOptionalApiBase();
  return primary ? [primary] : [];
}

export function getPreferredApiBase(): string {
  return getOptionalApiBase();
}

export function setPreferredApiBase(value: string) {
  const trimmed = trimSlash(value.trim());
  try {
    if (trimmed) window.localStorage.setItem(STORAGE_KEY, trimmed);
    else window.localStorage.removeItem(STORAGE_KEY);
  } catch {
    /* ignore */
  }
  if (trimmed) writeStorage(window.sessionStorage, STORAGE_KEY, trimmed);
}

/** Local Vite only: talk to Express through the dev proxy. Widget zip never uses Express. */
export function usesExpressFirst(): boolean {
  return Boolean(import.meta.env.DEV);
}

export function usesExpressOverride(): boolean {
  return usesExpressFirst();
}

export function hasExpressFallback(): boolean {
  return Boolean(import.meta.env.DEV);
}

export function getApiBase(): string {
  if (usesExpressFirst()) return "";
  return getOptionalApiBase();
}

export function apiUrl(path: string, base = getApiBase()): string {
  const normalized = path.startsWith("/") ? path : `/${path}`;
  return base ? `${base}${normalized}` : normalized;
}

export function rememberApiBase(base: string) {
  const trimmed = usableOverride(base);
  if (trimmed) writeStorage(window.sessionStorage, STORAGE_KEY, trimmed);
}
