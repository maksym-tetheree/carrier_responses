/**
 * Probe Send Email claim PDF: Deal WD_File_ID + WorkDrive download bytes.
 * Usage: node scripts/probe-send-email-claim-pdf.mjs [claimNumber]
 */
import dotenv from "dotenv";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const claim = String(process.argv[2] || "1046944").trim();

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

function apiBase() {
  return (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
}

function workdriveIdFromField(raw) {
  if (raw == null) return "";
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    if (!trimmed) return "";
    return (
      trimmed.match(/\/file\/([a-z0-9]+)/i)?.[1] ||
      trimmed.match(/\/download\/([a-z0-9]+)/i)?.[1] ||
      trimmed
    );
  }
  if (typeof raw === "object" && raw) {
    return String(raw.id || raw.Id || raw.file_id || "").trim();
  }
  return String(raw).trim();
}

function isPdf(buf) {
  return buf.length > 4 && buf[0] === 0x25 && buf[1] === 0x50 && buf[2] === 0x44 && buf[3] === 0x46;
}

async function tryDownload(token, label, url) {
  const started = Date.now();
  const res = await fetch(url, {
    headers: {
      Authorization: `Zoho-oauthtoken ${token}`,
      Accept: "application/pdf, application/octet-stream, */*",
    },
  });
  const ab = await res.arrayBuffer();
  const buf = new Uint8Array(ab);
  console.log(label, {
    status: res.status,
    ms: Date.now() - started,
    bytes: buf.length,
    pdf: isPdf(buf),
    head: Buffer.from(buf.slice(0, 24)).toString("latin1").replace(/[^\x20-\x7e]/g, "."),
    ctype: res.headers.get("content-type") || "",
  });
  return { ok: res.ok, buf, pdf: isPdf(buf) };
}

const token = await zohoToken();
const api = apiBase();

const coql = await fetch(`${api}/crm/v2/coql`, {
  method: "POST",
  headers: {
    Authorization: `Zoho-oauthtoken ${token}`,
    "Content-Type": "application/json",
  },
  body: JSON.stringify({
    select_query: `select id, Deal_Name, WD_File_ID from Deals where Deal_Name = '${claim.replace(/'/g, "''")}' limit 1`,
  }),
}).then((r) => r.json());

const deal = (coql.data || [])[0] || coql?.data?.data?.[0];
if (!deal?.id) {
  const search = await fetch(
    `${api}/crm/v2/Deals/search?criteria=${encodeURIComponent(`(Deal_Name:equals:${claim})`)}&fields=id,Deal_Name,WD_File_ID`,
    { headers: { Authorization: `Zoho-oauthtoken ${token}` } },
  ).then((r) => r.json());
  const row = (search.data || [])[0];
  if (!row?.id) {
    console.log("deal_not_found", claim, JSON.stringify(coql).slice(0, 200), JSON.stringify(search).slice(0, 200));
    process.exit(1);
  }
  Object.assign(deal || {}, row);
}

console.log("deal", { id: deal.id, name: deal.Deal_Name, WD_File_ID: deal.WD_File_ID });

const wdRaw = deal.WD_File_ID;
const fileId = workdriveIdFromField(wdRaw);
console.log("parsed_file_id", fileId ? `${fileId.slice(0, 8)}… len=${fileId.length}` : "(empty)");

if (!fileId) {
  console.log("no WD_File_ID on deal");
  process.exit(2);
}

const meta = await fetch(`${api}/workdrive/api/v1/files/${fileId}`, {
  headers: { Authorization: `Zoho-oauthtoken ${token}` },
}).then((r) => r.json());
const attrs = meta?.data?.attributes || meta?.attributes || {};
const name = attrs.name || attrs.file_name || `${claim}.pdf`;
const downloadUrl = String(attrs.download_url || attrs.download_url_w_filename || "").trim();
console.log("workdrive_meta", {
  name,
  has_download_url: Boolean(downloadUrl),
  download_host: downloadUrl ? new URL(downloadUrl).host : "",
  type: attrs.type || attrs.extension || "",
});

const attempts = [];
if (downloadUrl.startsWith("http")) attempts.push(["direct", downloadUrl]);
attempts.push(["zohoapis_download", `${api}/workdrive/api/v1/download/${fileId}`]);
attempts.push(["workdrive_download", `https://workdrive.zoho.com/api/v1/download/${fileId}`]);
attempts.push(["crm_v3_files", `${api}/crm/v3/files?id=${encodeURIComponent(fileId)}`]);

let winner = null;
for (const [label, url] of attempts) {
  const result = await tryDownload(token, label, url);
  if (result.pdf && result.buf.length > 0) {
    winner = { label, buf: result.buf, name };
    break;
  }
}

if (!winner) {
  console.log("FAIL no pdf bytes from any hop");
  process.exit(3);
}

const devPort = process.env.PORT || "3001";
const devUrl = `https://127.0.0.1:${devPort}/api/workdrive/download/${encodeURIComponent(fileId)}`;
try {
  const devRes = await fetch(devUrl, { headers: { Accept: "application/pdf" } });
  const devBuf = new Uint8Array(await devRes.arrayBuffer());
  console.log("dev_api", {
    status: devRes.status,
    bytes: devBuf.length,
    pdf: isPdf(devBuf),
    header: devRes.headers.get("x-claim-pdf-bytes"),
  });
  if (!devRes.ok || !isPdf(devBuf)) {
    console.log("WARN dev_api not ready (start npm run dev:server to verify local widget path)");
  }
} catch (error) {
  console.log("dev_api_skip", error instanceof Error ? error.message : String(error));
}

const size = Number(attrs.storage_info?.size_in_bytes ?? attrs.size ?? winner.buf.length);
if (size > 262144) {
  const CHUNK = 262144;
  const rangeParts = [];
  const rangeUrl = `${api}/workdrive/api/v1/download/${fileId}`;
  const auth = { Authorization: `Zoho-oauthtoken ${token}` };
  for (let start = 0; start < size; start += CHUNK) {
    const end = Math.min(start + CHUNK - 1, size - 1);
    const r = await fetch(rangeUrl, {
      headers: { ...auth, Range: `bytes=${start}-${end}` },
    });
    rangeParts.push(new Uint8Array(await r.arrayBuffer()));
  }
  const merged = new Uint8Array(size);
  let at = 0;
  for (const part of rangeParts) {
    merged.set(part, at);
    at += part.length;
  }
  console.log("range_assembled", {
    chunks: rangeParts.length,
    bytes: merged.length,
    pdf: isPdf(merged),
  });
}

const outDir = path.join(root, ".tmp-probe-pdf");
fs.mkdirSync(outDir, { recursive: true });
const outPath = path.join(outDir, `${claim}-${winner.name.replace(/[^\w.-]+/g, "_")}`);
fs.writeFileSync(outPath, winner.buf);
console.log("OK", { via: winner.label, path: outPath, bytes: winner.buf.length });
