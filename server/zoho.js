import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

dotenv.config({ path: path.join(path.dirname(fileURLToPath(import.meta.url)), "..", ".env") });

const DEFAULT_ACCOUNTS = [
  "https://accounts.zoho.com",
  "https://accounts.zoho.eu",
  "https://accounts.zoho.in",
  "https://accounts.zoho.com.au",
];

const DEFAULT_API_BY_ACCOUNTS = {
  "https://accounts.zoho.com": "https://www.zohoapis.com",
  "https://accounts.zoho.eu": "https://www.zohoapis.eu",
  "https://accounts.zoho.in": "https://www.zohoapis.in",
  "https://accounts.zoho.com.au": "https://www.zohoapis.com.au",
};

const ORG_ID = process.env.ZOHO_ORG_ID || "796073821";
const CANVAS_ID = process.env.ZOHO_CANVAS_ID || "5540654000130215213";
const CRM_UI_URL = (process.env.ZOHO_CRM_UI_URL || "https://crm.zoho.com").replace(/\/$/, "");

const DEAL_CACHE_MS = 10 * 60 * 1000;
const dealCache = new Map();

let tokenCache = {
  accessToken: null,
  apiUrl: "",
  accountsUrl: "",
  expiresAt: 0,
};

let tokenError = null;

function uniqueUrls(urls) {
  const seen = new Set();
  const result = [];
  for (const url of urls) {
    const normalized = String(url || "").trim().replace(/\/$/, "");
    if (!normalized || seen.has(normalized)) continue;
    seen.add(normalized);
    result.push(normalized);
  }
  return result;
}

function accountsCandidates() {
  return uniqueUrls([process.env.ZOHO_ACCOUNTS_URL, ...DEFAULT_ACCOUNTS]);
}

function apiUrlForAccounts(accountsUrl, tokenApiDomain) {
  const configured = String(process.env.ZOHO_API_URL || "").trim().replace(/\/$/, "");
  const fromToken = String(tokenApiDomain || "").trim().replace(/\/$/, "");
  const mapped = DEFAULT_API_BY_ACCOUNTS[accountsUrl] || "";
  return fromToken || configured || mapped || "https://www.zohoapis.com";
}

function zohoErrorMessage(data, fallback) {
  if (!data || typeof data !== "object") return fallback;
  return (
    data.error_description ||
    data.message ||
    data.error ||
    data.status ||
    fallback
  );
}

export function zohoConfigured() {
  return Boolean(process.env.ZOHO_CLIENT_ID && process.env.ZOHO_CLIENT_SECRET && process.env.ZOHO_REFRESH_TOKEN);
}

export function dealCanvasUrl(dealId) {
  if (!dealId) return null;
  return `${CRM_UI_URL}/crm/org${ORG_ID}/tab/Potentials/${dealId}/canvas/${CANVAS_ID}`;
}

async function requestAccessToken(accountsUrl) {
  const body = new URLSearchParams({
    client_id: process.env.ZOHO_CLIENT_ID,
    client_secret: process.env.ZOHO_CLIENT_SECRET,
    refresh_token: process.env.ZOHO_REFRESH_TOKEN,
    grant_type: "refresh_token",
  });
  const res = await fetch(`${accountsUrl}/oauth/v2/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body,
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok || !data.access_token) {
    const error = new Error(zohoErrorMessage(data, `Zoho token refresh failed (${res.status}) at ${accountsUrl}`));
    error.status = res.status;
    error.accountsUrl = accountsUrl;
    error.code = data.error || "ZOHO_TOKEN";
    throw error;
  }
  return data;
}

export async function getZohoAccessToken() {
  if (!zohoConfigured()) {
    const error = new Error("Zoho CRM credentials are missing on the server.");
    error.status = 500;
    error.code = "ZOHO_CONFIG";
    throw error;
  }
  if (tokenCache.accessToken && Date.now() < tokenCache.expiresAt) {
    return tokenCache;
  }

  const failures = [];
  for (const accountsUrl of accountsCandidates()) {
    try {
      const data = await requestAccessToken(accountsUrl);
      tokenCache = {
        accessToken: data.access_token,
        apiUrl: apiUrlForAccounts(accountsUrl, data.api_domain),
        accountsUrl,
        expiresAt: Date.now() + Math.max(30, Number(data.expires_in || 3600) - 90) * 1000,
      };
      tokenError = null;
      return tokenCache;
    } catch (err) {
      failures.push(`${accountsUrl}: ${err.message}`);
    }
  }

  tokenError = failures[0] || "Zoho token refresh failed.";
  const error = new Error(tokenError);
  error.status = 502;
  error.code = "ZOHO_TOKEN";
  error.details = { tried: failures };
  throw error;
}

async function zohoGet(path, searchParams) {
  const auth = await getZohoAccessToken();
  const url = new URL(path.startsWith("http") ? path : `${auth.apiUrl}${path}`);
  if (searchParams) {
    for (const [key, value] of Object.entries(searchParams)) {
      if (value != null && value !== "") url.searchParams.set(key, value);
    }
  }
  const res = await fetch(url, {
    headers: { Authorization: `Zoho-oauthtoken ${auth.accessToken}` },
  });
  const data = await res.json().catch(() => ({}));
  if (res.status === 401) {
    tokenCache = { accessToken: null, apiUrl: "", accountsUrl: "", expiresAt: 0 };
  }
  return { ok: res.ok, status: res.status, data };
}

function dealName(record) {
  return String(record?.Deal_Name || record?.deal_name || "");
}

function dealIdOf(record) {
  return record?.id ? String(record.id) : null;
}

function scoreDeal(claimNumber, record) {
  const name = dealName(record).trim();
  if (!name) return 0;
  if (name === claimNumber) return 100;
  if (name.startsWith(`${claimNumber} `) || name.startsWith(`${claimNumber}-`) || name.startsWith(`${claimNumber} -`)) {
    return 90;
  }
  if (name.startsWith(claimNumber)) return 80;
  const bounded = new RegExp(`(^|[^0-9])${claimNumber}([^0-9]|$)`);
  if (bounded.test(name)) return 60;
  if (name.includes(claimNumber)) return 40;
  return 0;
}

function pickBestDeal(claimNumber, records) {
  let best = null;
  let bestScore = 0;
  for (const record of records || []) {
    const score = scoreDeal(claimNumber, record);
    if (score > bestScore) {
      best = record;
      bestScore = score;
    }
  }
  return bestScore > 0 ? best : null;
}

async function searchDealsForClaim(claimNumber) {
  const cached = dealCache.get(claimNumber);
  if (cached && Date.now() - cached.at < DEAL_CACHE_MS) return cached.record;

  const searches = [
    { criteria: `(Deal_Name:equals:${claimNumber})` },
    { criteria: `(Deal_Name:starts_with:${claimNumber})` },
    { word: claimNumber },
  ];

  for (const version of ["v6", "v2"]) {
    for (const params of searches) {
      const { ok, data } = await zohoGet(`/crm/${version}/Deals/search`, {
        ...params,
        per_page: "10",
      });
      if (!ok) continue;
      const match = pickBestDeal(claimNumber, data.data || []);
      if (match) {
        dealCache.set(claimNumber, { record: match, at: Date.now() });
        return match;
      }
    }
  }

  dealCache.set(claimNumber, { record: null, at: Date.now() });
  return null;
}

async function searchDealsBatch(claimNumbers) {
  if (!claimNumbers.length) return new Map();
  const likes = claimNumbers.map((number) => `Deal_Name like '${number}%'`).join(" or ");
  const query = `select id, Deal_Name, AI_Status_suggestion from Deals where ${likes} limit ${Math.min(200, claimNumbers.length * 5)}`;
  const auth = await getZohoAccessToken();
  for (const version of ["v6", "v2"]) {
    const res = await fetch(`${auth.apiUrl}/crm/${version}/coql`, {
      method: "POST",
      headers: {
        Authorization: `Zoho-oauthtoken ${auth.accessToken}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ select_query: query }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok || !Array.isArray(data.data)) continue;
    const byClaim = new Map();
    for (const number of claimNumbers) {
      const match = pickBestDeal(number, data.data);
      if (match) byClaim.set(number, match);
    }
    return byClaim;
  }
  return null;
}

function dealAiStatusSuggestion(record) {
  const raw = record?.AI_Status_suggestion ?? record?.ai_status_suggestion;
  if (raw == null || raw === "") return null;
  if (typeof raw === "string" || typeof raw === "number") return String(raw).trim() || null;
  if (raw && typeof raw === "object") {
    return String(raw.name || raw.Name || raw.display_value || raw.displayValue || raw.value || "").trim() || null;
  }
  return null;
}

function toClaimResult(number, record) {
  const id = dealIdOf(record);
  return {
    number,
    dealId: id,
    dealName: record ? dealName(record) || null : null,
    aiStatusSuggestion: dealAiStatusSuggestion(record),
    url: dealCanvasUrl(id),
  };
}

export async function resolveClaims(claimNumbers) {
  const unique = [...new Set((claimNumbers || []).map((value) => String(value).trim()).filter(isFiniteNumber))];
  if (!unique.length) return [];
  if (!zohoConfigured()) {
    return unique.map((number) => toClaimResult(number, null));
  }

  try {
    await getZohoAccessToken();
  } catch {
    return unique.map((number) => toClaimResult(number, null));
  }

  const results = new Map();
  const missing = [];
  for (const number of unique) {
    const cached = dealCache.get(number);
    if (cached && Date.now() - cached.at < DEAL_CACHE_MS) {
      results.set(number, cached.record);
    } else {
      missing.push(number);
    }
  }

  if (missing.length) {
    const batch = await searchDealsBatch(missing).catch(() => null);
    const stillMissing = [];
    for (const number of missing) {
      if (batch?.has(number)) {
        const record = batch.get(number);
        dealCache.set(number, { record, at: Date.now() });
        results.set(number, record);
      } else {
        stillMissing.push(number);
      }
    }
    if (stillMissing.length) {
      const found = await Promise.all(stillMissing.map((number) => searchDealsForClaim(number)));
      stillMissing.forEach((number, index) => results.set(number, found[index] || null));
    }
  }

  return unique.map((number) => toClaimResult(number, results.get(number) || null));
}

function isFiniteNumber(value) {
  return /^10\d{5,6}$/.test(value);
}

export function zohoStatus() {
  return {
    configured: zohoConfigured(),
    tokenCached: Boolean(tokenCache.accessToken && Date.now() < tokenCache.expiresAt),
    accountsUrl: tokenCache.accountsUrl || null,
    lastError: tokenError,
  };
}
