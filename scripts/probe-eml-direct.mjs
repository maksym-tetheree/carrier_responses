/**
 * See if the WorkDrive download_url can be fetched without a Zoho viewer.
 * Prints hosts/status only — no secrets, no email body.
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
const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
const meta = await fetch(`${api}/workdrive/api/v1/files/${FILE}`, {
  headers: { Authorization: `Zoho-oauthtoken ${token}` },
}).then((r) => r.json());
const attrs = meta.data?.attributes || {};
const download = String(attrs.download_url || "");
console.log("download_host", download ? new URL(download).host : "", "has_query", download.includes("?"));

const auth = { Authorization: `Zoho-oauthtoken ${token}` };
for (const path of [
  `/workdrive/api/v1/preview/${FILE}`,
  `/workdrive/api/v1/files/${FILE}/preview`,
  `/workdrive/api/v1/files/${FILE}/content`,
  `/workdrive/api/v1/files/${FILE}/download`,
]) {
  const started = Date.now();
  const res = await fetch(`${api}${path}`, { headers: { ...auth, Range: "bytes=0-65535" } });
  const text = await res.text();
  console.log("api", path, {
    status: res.status,
    ms: Date.now() - started,
    bytes: text.length,
    eml: /^(from:|subject:|mime-version:|received:)/im.test(text.slice(0, 400)),
    html: /<html|text\/html/i.test(text.slice(0, 800)),
    json: text.trim().startsWith("{"),
    head: text.replace(/\s+/g, " ").trim().slice(0, 90),
  });
}
const previewKeys = Object.keys(attrs).filter((key) => /preview|content|html|text|conv/i.test(key));
console.log("attr_preview_keys", previewKeys.join(","));
if (attrs.preview_url) console.log("preview_host", new URL(String(attrs.preview_url), "https://workdrive.zoho.com").host);
