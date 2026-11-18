/**
 * Test a short Range download of the inbound .eml. No secrets, no body dump.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const FILE = "8eyl84193812780be4c01ad341f3bb715a03c";

async function zohoToken() {
  const accounts = (process.env.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com").replace(/\/+$/, "");
  const res = await fetch(`${accounts}/oauth/v2/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      refresh_token: process.env.ZOHO_REFRESH_TOKEN || "",
      client_id: process.env.ZOHO_CLIENT_ID || "",
      client_secret: process.env.ZOHO_CLIENT_SECRET || "",
      grant_type: "refresh_token",
    }),
  });
  const data = await res.json();
  if (!res.ok || !data.access_token) throw new Error(`zoho_token status=${res.status}`);
  return data.access_token;
}

const token = await zohoToken();
const headers = { Authorization: `Zoho-oauthtoken ${token}` };
const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");

for (const url of [
  `${api}/workdrive/api/v1/files/${FILE}`,
  `https://workdrive.zoho.com/api/v1/files/${FILE}`,
]) {
  const started = Date.now();
  const res = await fetch(url, { headers });
  const text = await res.text();
  const rec = (() => {
    try {
      return JSON.parse(text);
    } catch {
      return {};
    }
  })();
  const attrs = rec.data?.attributes || rec.attributes || {};
  const downloadUrl = String(attrs.download_url || attrs.download_url_w_filename || "");
  const previewUrl = String(attrs.preview_url || attrs.thumbnail_url || "");
  console.log("meta", res.status, Date.now() - started, url.includes("zohoapis") ? "zohoapis" : "workdrive", {
    type: attrs.type || attrs.extn || attrs.kind || "",
    size: attrs.storage_info?.size_in_bytes || attrs.size || "",
    downloadHost: downloadUrl ? new URL(downloadUrl, "https://workdrive.zoho.com").host : "",
    previewHost: previewUrl ? new URL(previewUrl, "https://workdrive.zoho.com").host : "",
    keys: Object.keys(attrs).filter((key) => /url|preview|download|permalink|link/i.test(key)).join(","),
  });
}

for (const size of [65536, 131072, 262144]) {
  const started = Date.now();
  const res = await fetch(`${api}/workdrive/api/v1/download/${FILE}`, {
    headers: { ...headers, Range: `bytes=0-${size - 1}` },
  });
  const text = await res.text();
  const html = /Content-Type:\s*text\/html/i.test(text);
  const from = /(?:^|\n)From:\s*.+/i.test(text);
  console.log("range", size, res.status, Date.now() - started, {
    bytes: text.length,
    eml: /^(from:|subject:|mime-version:|received:)/im.test(text.slice(0, 400)),
    from,
    htmlPart: html,
  });
}
