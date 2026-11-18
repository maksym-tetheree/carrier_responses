/**
 * Diagnose why Email History rows for claim 1004819 do not appear.
 * Prints counts, API names, subjects only. No tokens, secrets, or bodies.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const GRAPH = "https://graph.microsoft.com/v1.0";
const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";
const CLAIM = "1004819";
const HISTORY_SUBJECTS = [
  "Follow-Up on Claim Acknowledgement - Thread ID: 1004837,1004819 - Thread ID: 442222",
  "New claim activity - Thread ID: 16872",
];

function isClaimShaped(value) {
  return /^10\d{5,6}$/.test(String(value || "").trim());
}

function threadIdsFromText(value) {
  const text = String(value == null ? "" : typeof value === "object" ? JSON.stringify(value) : value);
  const ids = [];
  const seen = new Set();
  const add = (raw) => {
    const id = String(raw || "").trim();
    if (!id || seen.has(id) || isClaimShaped(id)) return;
    seen.add(id);
    ids.push(id);
  };
  for (const match of text.matchAll(/Thread[\s_]*ID\s*[:#"=-]?\s*"?(\d+(?:\s*,\s*\d+)*)/gi)) {
    for (const part of String(match[1] || "").split(/\s*,\s*/)) add(part);
  }
  if (/^\d{4,10}$/.test(text.trim())) add(text.trim());
  return ids;
}

function firstThreadId(subject) {
  return (String(subject || "").match(/Thread\s*ID\s*[:#-]?\s*(\d+)/i) || [])[1] || "";
}

function messageMatchesClaim(message, claim, threadIds = []) {
  if (!message?.id) return false;
  if (/^\s*carrier email results\b/i.test(String(message.subject || ""))) return false;
  const hay = `${message.subject || ""} ${message.bodyPreview || ""}`;
  if (claim && new RegExp(`\\b${claim}\\b`).test(hay)) return true;
  const other = [...hay.matchAll(/\b10\d{5,6}\b/g)].map((m) => m[0]).filter((n) => n !== claim);
  if (claim && other.length) return false;
  const wanted = new Set(threadIds.map((id) => String(id || "").trim()).filter(Boolean));
  return threadIdsFromText(message.subject).some((id) => wanted.has(id));
}

async function graphToken() {
  const tenantId = process.env.GRAPH_TENANT_ID;
  const clientId = process.env.GRAPH_CLIENT_ID;
  const clientSecret = process.env.GRAPH_CLIENT_SECRET;
  if (!tenantId || !clientId || !clientSecret) throw new Error("GRAPH credentials missing");
  const res = await fetch(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: clientId,
      client_secret: clientSecret,
      scope: process.env.GRAPH_SCOPE || "https://graph.microsoft.com/.default",
      grant_type: process.env.GRAPH_GRANT_TYPE || "client_credentials",
    }),
  });
  const data = await res.json();
  if (!res.ok || !data.access_token) throw new Error(`graph_token status=${res.status} code=${data.error || "unknown"}`);
  return data.access_token;
}

async function graphGet(token, url) {
  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${token}`, ConsistencyLevel: "eventual" },
  });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, value: Array.isArray(data?.value) ? data.value : [], error: data?.error?.code || "" };
}

function mailboxPath() {
  return `/users/${encodeURIComponent(mailbox)}`;
}

async function searchMessages(token, folder, query) {
  const folderPath = folder ? `/mailFolders/${folder}` : "";
  const url = `${GRAPH}${mailboxPath()}${folderPath}/messages?$top=25&$select=id,subject,from,receivedDateTime,parentFolderId,bodyPreview&$search="${String(query).replace(/"/g, "")}"`;
  return graphGet(token, url);
}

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
  if (!res.ok || !data.access_token) {
    throw new Error(`zoho_token status=${res.status} code=${data.error || data.error_description || "unknown"}`);
  }
  return data.access_token;
}

async function zohoGet(token, pathOrUrl, extra = {}) {
  const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
  const url = pathOrUrl.startsWith("http") ? pathOrUrl : `${api}${pathOrUrl}`;
  const res = await fetch(url, {
    headers: { Authorization: `Zoho-oauthtoken ${token}`, ...extra.headers },
  });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, data };
}

async function zohoPost(token, path, body) {
  const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
  const res = await fetch(`${api}${path}`, {
    method: "POST",
    headers: { Authorization: `Zoho-oauthtoken ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, data };
}

function summarizeSubject(value) {
  return String(value || "").replace(/\s+/g, " ").trim().slice(0, 120);
}

function recordKeys(record) {
  return Object.keys(record || {})
    .filter((key) => !["Created_By", "Modified_By", "Owner", "$approval", "$currency_symbol"].includes(key))
    .slice(0, 40)
    .join(",");
}

console.log("=== unit: Email History subjects ===");
const extracted = HISTORY_SUBJECTS.flatMap((subject) => threadIdsFromText(subject));
console.log(`extracted_thread_ids=${extracted.join(",") || "(none)"}`);
console.log(`legacy_first_ids=${HISTORY_SUBJECTS.map((subject) => firstThreadId(subject)).join(",")}`);
if (extracted.join(",") !== "442222,16872") {
  console.error("FAIL extract Email History thread ids");
  process.exitCode = 1;
} else {
  console.log("PASS extract Email History thread ids");
}

const fakeWanted = extracted;
const keepFollowUp = messageMatchesClaim(
  { id: "a", subject: "Follow-Up on Claim Acknowledgement - Thread ID: 442222" },
  CLAIM,
  fakeWanted,
);
const keepActivity = messageMatchesClaim({ id: "b", subject: "New claim activity - Thread ID: 16872" }, CLAIM, fakeWanted);
const dropOther = messageMatchesClaim({ id: "c", subject: "Escalation - Claim 996567 - Thread ID: 624777" }, CLAIM, fakeWanted);
console.log(`unit keep follow-up=${keepFollowUp} activity=${keepActivity} drop-other=${!dropOther}`);
if (!keepFollowUp || !keepActivity || dropOther) {
  console.error("FAIL unit filter for 1004819");
  process.exitCode = 1;
} else {
  console.log("PASS unit filter for 1004819");
}

console.log("=== graph ===");
const gToken = await graphToken();
const queries = [
  ["claim", CLAIM],
  ["thread442222", "Thread ID: 442222"],
  ["thread16872", "Thread ID: 16872"],
  ["followup", "Follow-Up on Claim Acknowledgement"],
  ["activity", "New claim activity"],
];
const folders = ["sentitems", "inbox", "archive", ""];
for (const [label, query] of queries) {
  for (const folder of folders) {
    const result = await searchMessages(gToken, folder, query);
    const subjects = result.value.map((m) => summarizeSubject(m.subject));
    const kept = result.value.filter((m) => messageMatchesClaim(m, CLAIM, fakeWanted));
    console.log(
      `graph folder=${folder || "all"} q=${label} status=${result.status} n=${result.value.length} kept=${kept.length} err=${result.error || "none"}`,
    );
    if (subjects.length) console.log(`  subjects=${subjects.join(" | ")}`);
  }
}

console.log("=== zoho ===");
try {
  const zToken = await zohoToken();
  const modules = await zohoGet(zToken, "/crm/v2/settings/modules");
  const moduleRows = Array.isArray(modules.data?.modules) ? modules.data.modules : [];
  const emailish = moduleRows
    .filter((row) => /email|claim/i.test(`${row.api_name || ""} ${row.plural_label || ""} ${row.module_name || ""}`))
    .map((row) => `${row.api_name}|${row.plural_label || row.module_name}`)
    .slice(0, 40);
  console.log(`zoho modules status=${modules.status} emailish=${emailish.join(",") || "(none)"}`);

  const related = await zohoGet(zToken, "/crm/v2/settings/related_lists?module=Deals");
  const lists = Array.isArray(related.data?.related_lists) ? related.data.related_lists : [];
  const threadLists = lists
    .filter((row) => /email|claim/i.test(`${row.api_name || ""} ${row.display_label || ""} ${row.name || ""}`))
    .map((row) => `${row.api_name}|${row.display_label}|mod=${row.module?.api_name || ""}`);
  console.log(`zoho deal related_lists status=${related.status} n=${lists.length} emailish=${threadLists.join(",") || "(none)"}`);

  const dealSearch = await zohoGet(zToken, `/crm/v2/Deals/search?criteria=${encodeURIComponent(`(Deal_Name:equals:${CLAIM})`)}`);
  const deals = Array.isArray(dealSearch.data?.data) ? dealSearch.data.data : [];
  const dealId = String(deals[0]?.id || "");
  console.log(`zoho deal search status=${dealSearch.status} n=${deals.length} hasId=${dealId ? "yes" : "no"}`);

  const relatedNames = [
    ...new Set([
      ...lists
        .filter((row) => /email|histor|claim\s*email/i.test(`${row.api_name || ""} ${row.display_label || ""}`))
        .map((row) => row.api_name)
        .filter(Boolean),
      "Email_History",
      "EmailHistory",
      "Claim_Emails",
    ]),
  ];
  for (const name of relatedNames) {
    if (!dealId) break;
    const rows = await zohoGet(zToken, `/crm/v2/Deals/${encodeURIComponent(dealId)}/${encodeURIComponent(name)}?per_page=20`);
    const data = Array.isArray(rows.data?.data) ? rows.data.data : [];
    const ids = data.flatMap((row) => threadIdsFromText(row));
    console.log(
      `zoho related ${name} status=${rows.status} n=${data.length} threads=${ids.join(",") || "(none)"} keys=${data[0] ? recordKeys(data[0]) : ""}`,
    );
    for (const row of data.slice(0, 5)) {
      console.log(`  subject=${summarizeSubject(row.Subject || row.Name || row.Claim_Email_Name || "")}`);
    }
  }

  const moduleNames = [
    ...new Set([
      ...moduleRows
        .filter((row) => /email\s*histor|Email_History|EmailHistory/i.test(`${row.api_name || ""} ${row.plural_label || ""}`))
        .map((row) => row.api_name),
      "Email_History",
      "EmailHistory",
    ]),
  ];
  for (const name of moduleNames) {
    const word = await zohoGet(zToken, `/crm/v2/${encodeURIComponent(name)}/search?word=${encodeURIComponent(CLAIM)}`);
    const data = Array.isArray(word.data?.data) ? word.data.data : [];
    const ids = data.flatMap((row) => threadIdsFromText(row));
    console.log(
      `zoho search ${name} word status=${word.status} n=${data.length} threads=${ids.join(",") || "(none)"} keys=${data[0] ? recordKeys(data[0]) : ""}`,
    );
    for (const row of data.slice(0, 5)) {
      console.log(`  subject=${summarizeSubject(row.Subject || row.Name || "")}`);
    }
    const coql = await zohoPost(zToken, "/crm/v2/coql", {
      select_query: `select id, Name, Subject from ${name} where Subject like '%${CLAIM}%' limit 10`,
    });
    const coqlData = Array.isArray(coql.data?.data) ? coql.data.data : [];
    console.log(`zoho coql ${name} status=${coql.status} n=${coqlData.length} msg=${coql.data?.message || coql.data?.code || ""}`);
  }
} catch (error) {
  console.error(`zoho probe failed: ${error instanceof Error ? error.message : "unknown"}`);
  process.exitCode = 1;
}
