/**
 * GitHub Pages / standalone widget: server-side Zoho token + CRM forward.
 * Secrets live in env only (never in the static Pages bundle).
 */
import { getZohoAccessToken, zohoConfigured } from "./zoho.js";

function trimSlash(value) {
  return String(value || "").replace(/\/+$/, "");
}

function crmUrl(pathOrUrl, apiUrl) {
  const raw = String(pathOrUrl || "").trim();
  if (!raw) throw new Error("Missing CRM path.");
  if (/^https?:\/\//i.test(raw)) return raw;
  const base = trimSlash(apiUrl || "https://www.zohoapis.com");
  return raw.startsWith("/") ? `${base}${raw}` : `${base}/${raw}`;
}

export async function pagesHealth() {
  if (!zohoConfigured()) {
    return { configured: false, tokenReady: false };
  }
  try {
    const auth = await getZohoAccessToken();
    return {
      configured: true,
      tokenReady: Boolean(auth.accessToken),
      apiUrl: auth.apiUrl || "",
      expiresInSec: auth.expiresAt ? Math.max(0, Math.floor((auth.expiresAt - Date.now()) / 1000)) : 0,
    };
  } catch {
    return { configured: true, tokenReady: false };
  }
}

export async function forwardCrmRequest(body) {
  if (!body || typeof body !== "object") {
    const error = new Error("Invalid CRM proxy body.");
    error.status = 400;
    throw error;
  }
  const method = String(body.method || "GET").toUpperCase();
  const auth = await getZohoAccessToken();
  const url = crmUrl(body.url || body.path, auth.apiUrl);
  const headers = {
    Authorization: `Zoho-oauthtoken ${auth.accessToken}`,
    ...(body.headers && typeof body.headers === "object" ? body.headers : {}),
  };
  let fetchBody;
  if (method !== "GET" && method !== "HEAD") {
    if (body.json != null) {
      headers["Content-Type"] = headers["Content-Type"] || "application/json";
      fetchBody = JSON.stringify(body.json);
    } else if (body.rawBody != null) {
      fetchBody = body.rawBody;
    } else if (body.form != null && typeof body.form === "object") {
      headers["Content-Type"] = "application/x-www-form-urlencoded";
      fetchBody = new URLSearchParams(body.form).toString();
    }
  }
  const res = await fetch(url, { method, headers, body: fetchBody });
  const text = await res.text();
  let data;
  try {
    data = text ? JSON.parse(text) : null;
  } catch {
    data = text;
  }
  return { ok: res.ok, status: res.status, data };
}