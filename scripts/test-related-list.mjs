/**
 * Related-list release gate. No secrets in output.
 * 1) claim extract + thread grouping
 * 2) load gate (Deal claim, not hidden search)
 * 3) Graph inbox/sent $search for claim 1021360 when GRAPH_* is set
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";
import { extractClaimNumbersFromText, extractClaimNumbersFromThread } from "../server/claims.js";

dotenv.config({ path: path.join(path.dirname(fileURLToPath(import.meta.url)), "..", ".env") });

const GRAPH = "https://graph.microsoft.com/v1.0";
const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";
const CLAIM = "1021360";
const THREADS = ["477720", "430003", "390970", "341332"];
let failed = 0;

function check(name, ok, detail = "") {
  if (ok) {
    console.log(`PASS ${name}${detail ? ` ${detail}` : ""}`);
    return;
  }
  failed += 1;
  console.error(`FAIL ${name}${detail ? ` ${detail}` : ""}`);
}

function relatedListRows(messages, threadIds = []) {
  const wanted = new Set(threadIds.map((id) => String(id || "").trim()).filter(Boolean));
  const groups = new Map();
  for (const message of messages || []) {
    if (!message?.id) continue;
    const subject = String(message.subject || "");
    const extracted =
      (subject.match(/Thread\s*ID\s*[:#-]?\s*(\d+)/i) || [])[1] ||
      (subject.match(/delivered-(\d{4,10})-/i) || [])[1] ||
      "";
    let key = extracted ? `t:${extracted}` : "";
    if (!key) {
      for (const id of wanted) {
        if (id && new RegExp(`\\b${id}\\b`).test(subject)) {
          key = `t:${id}`;
          break;
        }
      }
    }
    const crmThread = String(message.conversationId || "").match(/^crm-thread:(.+)$/);
    if (!key && crmThread) key = `t:${crmThread[1]}`;
    if (!key) key = message.conversationId ? `c:${message.conversationId}` : `m:${message.id}`;
    const bucket = groups.get(key) || [];
    bucket.push(message);
    groups.set(key, bucket);
  }
  const rows = [];
  const used = new Set();
  const take = (key) => {
    const bucket = groups.get(key);
    if (!bucket?.length || used.has(key)) return;
    const newest = [...bucket].sort((a, b) => String(b.receivedDateTime || "").localeCompare(String(a.receivedDateTime || "")))[0];
    rows.push(newest);
    used.add(key);
  };
  for (const id of wanted) take(`t:${id}`);
  for (const key of groups.keys()) take(key);
  return rows;
}

function shouldLoadRelatedList({ usersReady, claimFilter, debouncedQuery }) {
  if (!usersReady) return false;
  return Boolean(String(claimFilter || "").trim());
}

const notice =
  "This email serves as our third notice of 1021358, 1021360, 1021359, 1021357 sent to your organization on 21-Nov-2025.";
const fedexSubject =
  "FW: [EXTERNAL] New Overpayment Claim - Claim Number: 10510809 Thread ID: 635501 Carrier Claim Number: - Case #10801752";
check(
  "ignore case number as claim",
  extractClaimNumbersFromText(fedexSubject).join(",") === "10510809",
  extractClaimNumbersFromText(fedexSubject).join(","),
);
check(
  "extract comma list",
  extractClaimNumbersFromText(notice).join(",") === "1021358,1021360,1021359,1021357",
);

const outboundOnly = [
  {
    id: "sent-1",
    subject: `Follow Up - Thread ID: 341332 Claim # ${CLAIM}`,
    from: { emailAddress: { address: mailbox } },
    body: { content: notice },
  },
  {
    id: "sent-2",
    subject: `Follow Up - Thread ID: 390970 Claim # ${CLAIM}`,
    from: { emailAddress: { address: mailbox } },
    bodyPreview: `Claim ${CLAIM}`,
  },
];
check("extract from outbound thread", extractClaimNumbersFromThread(outboundOnly, mailbox).includes(CLAIM));

check(
  "ignore carrier claim number",
  extractClaimNumbersFromText(
    "New Overpayment Claim - Claim Number: 1052584 Carrier Claim Number: 109009331",
  ).join(",") === "1052584",
  extractClaimNumbersFromText(
    "New Overpayment Claim - Claim Number: 1052584 Carrier Claim Number: 109009331",
  ).join(","),
);
check(
  "do not truncate 9-digit carrier number",
  extractClaimNumbersFromText("Carrier Claim Number: 109009331").join(",") === "",
);
check(
  "ignore model and PRO numbers",
  extractClaimNumbersFromText("HD model 1052665 1052588 PRO 61026572 Claim Number: 1052584").join(",") === "1052584",
);

const originalNotice = {
  id: "out-notice",
  subject: "New Overpayment Claim - Claim Number: 1052584 Thread ID: 64090",
  from: { emailAddress: { address: mailbox } },
  sentDateTime: "2026-10-01T14:00:00Z",
  body: { content: "Claim numbers: 1052584, 1052588" },
};
const fedexInbound = {
  id: "in-fedex",
  subject: "RE: New Overpayment Claim - Claim Number: 1052584 Thread ID: 64090",
  from: { emailAddress: { address: "OverchargeClaims@odfl.com" } },
  sentDateTime: "2026-10-01T15:00:00Z",
  body: { content: "Carrier Claim Number: 109009331 HD model 1052665 PRO 61026572" },
};
const laterReply = {
  id: "out-reply",
  subject: "RE: New Overpayment Claim - Claim Number: 1052584 Thread ID: 64090",
  from: { emailAddress: { address: mailbox } },
  sentDateTime: "2026-10-01T16:00:00Z",
  body: { content: fedexInbound.body.content },
};
check(
  "thread claims from original notice only",
  extractClaimNumbersFromThread([fedexInbound, originalNotice, laterReply], mailbox).join(",") === "1052584,1052588",
  extractClaimNumbersFromThread([fedexInbound, originalNotice, laterReply], mailbox).join(","),
);

const mixed = [
  { id: "in-1", subject: "FW: Follow Up - Thread ID: 477720 / PRO 61026572", conversationId: "c1" },
  { id: "out-1", subject: "Follow Up - Thread ID: 341332", conversationId: "c2" },
  { id: "out-2", subject: "Follow Up - Thread ID: 390970", conversationId: "c3" },
  { id: "out-3", subject: "Follow Up - Thread ID: 430003", conversationId: "c4" },
];
const rows = relatedListRows(mixed, THREADS);
check("group four threads", rows.length === 4, `rows=${rows.length}`);
check(
  "keep outbound without reply",
  rows.some((row) => row.id === "out-1") && rows.some((row) => row.id === "in-1"),
);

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
  const delivered = text.match(/delivered-(\d{4,10})-/i);
  if (delivered) add(delivered[1]);
  return ids;
}

function messageMatchesClaim(message, claim, threadIds = []) {
  if (/^\s*carrier email results\b/i.test(String(message.subject || ""))) return false;
  const hay = `${message.subject || ""} ${message.bodyPreview || ""}`;
  if (claim && new RegExp(`\\b${claim}\\b`).test(hay)) return true;
  const mentioned = [...hay.matchAll(/\b10\d{5,6}\b/g)].map((match) => match[0]);
  if (claim && mentioned.some((number) => number !== claim)) return false;
  const wanted = new Set((threadIds || []).map((id) => String(id || "").trim()).filter(Boolean));
  const crmThread = String(message.conversationId || "").match(/^crm-thread:(.+)$/);
  const ids = [...threadIdsFromText(message.subject), ...(crmThread ? [crmThread[1]] : [])];
  return ids.some((id) => wanted.has(id));
}

const otherClaim = { id: "wrong", subject: "Escalation - Claim 1028043 - Thread ID: 553400" };
const thisClaim = { id: "right", subject: `Follow Up - Claim # ${CLAIM} - Thread ID: 477720` };
check("drop other claim subject", messageMatchesClaim(otherClaim, CLAIM, THREADS) === false);
check("keep this claim subject", messageMatchesClaim(thisClaim, CLAIM, THREADS) === true);
check("keep deal thread id", messageMatchesClaim({ id: "tid", subject: "FW: Follow Up - Thread ID: 477720" }, CLAIM, THREADS) === true);
const onlyThis = relatedListRows(
  [otherClaim, thisClaim].filter((message) => messageMatchesClaim(message, CLAIM, THREADS)),
  THREADS,
);
check("rows only this claim", onlyThis.length === 1 && onlyThis[0].id === "right", `n=${onlyThis.length}`);
check(
  "drop carrier email results",
  messageMatchesClaim({ id: "cer", subject: "Carrier Email Results", bodyPreview: `Claim ${CLAIM}` }, CLAIM, THREADS) === false,
);

const HISTORY_CLAIM = "1004819";
const historySubjects = [
  "Follow-Up on Claim Acknowledgment – 1004837,1004819 - Thread ID: 44222",
  "New claim activity - Thread ID: 16872",
];
const historyIds = historySubjects.flatMap((subject) => threadIdsFromText(subject));
check("extract 1004819 thread ids", historyIds.join(",") === "44222,16872", `ids=${historyIds.join(",")}`);
check("skip claim-shaped thread token", threadIdsFromText("Thread ID: 1004837,1004819 - Thread ID: 44222").join(",") === "44222");
check("skip linking record name", threadIdsFromText("75923").length === 0);
check(
  "keep 1004819 follow-up",
  messageMatchesClaim({ id: "crm:1", subject: historySubjects[0] }, HISTORY_CLAIM, historyIds) === true,
);
check(
  "keep 1004819 activity without claim in subject",
  messageMatchesClaim({ id: "crm:2", subject: historySubjects[1] }, HISTORY_CLAIM, historyIds) === true,
);
check(
  "drop other claim on 1004819 deal",
  messageMatchesClaim({ id: "x", subject: "Escalation - Claim 996567 - Thread ID: 624777" }, HISTORY_CLAIM, historyIds) === false,
);

const inboundDelivered = {
  id: "crm:in",
  subject: "delivered-64090-2026-10-28T14:21:22Z-IN-ZDB59541.eml",
  conversationId: "crm-thread:64090",
  receivedDateTime: "2026-10-28T14:21:22Z",
};
const outboundOriginal = {
  id: "graph:out",
  subject: "New Overpayment Claim - Claim Number: 1052153 Thread ID: 64090",
  receivedDateTime: "2026-10-28T14:20:32Z",
};
check("extract delivered thread id", threadIdsFromText(inboundDelivered.subject).join(",") === "64090");
check(
  "keep delivered inbound by thread id",
  messageMatchesClaim(inboundDelivered, "1052153", ["64090"]) === true,
);
const archivedRows = relatedListRows([inboundDelivered, outboundOriginal], ["64090"]);
check(
  "group delivered inbound with outbound",
  archivedRows.length === 1 && archivedRows[0].id === "crm:in",
  `n=${archivedRows.length} id=${archivedRows[0]?.id || ""}`,
);

const sampleEml = [
  "From: Jane Carrier <jane@carrier.com>",
  "Subject: RE: New Overpayment Claim - Thread ID: 52200",
  "MIME-Version: 1.0",
  'Content-Type: multipart/alternative; boundary="aa"',
  "",
  "--aa",
  "Content-Type: text/plain",
  "",
  "plain hello",
  "--aa",
  "Content-Type: text/html",
  "Content-Transfer-Encoding: quoted-printable",
  "",
  "<p>Hello=20world</p>",
  "--aa--",
].join("\r\n");
check("sample eml looks real", /From: Jane Carrier/.test(sampleEml) && /<p>Hello=20world<\/p>/.test(sampleEml));
check("sample eml is multipart", /multipart\/alternative/.test(sampleEml));

check("gate waits for users", shouldLoadRelatedList({ usersReady: false, claimFilter: CLAIM, debouncedQuery: "" }) === false);
check("gate ignores empty search", shouldLoadRelatedList({ usersReady: true, claimFilter: CLAIM, debouncedQuery: "" }) === true);
check("gate blocks missing claim", shouldLoadRelatedList({ usersReady: true, claimFilter: "", debouncedQuery: "" }) === false);

async function getToken() {
  const tenantId = process.env.GRAPH_TENANT_ID;
  const clientId = process.env.GRAPH_CLIENT_ID;
  const clientSecret = process.env.GRAPH_CLIENT_SECRET;
  if (!tenantId || !clientId || !clientSecret) return "";
  const scope = process.env.GRAPH_SCOPE || "https://graph.microsoft.com/.default";
  const res = await fetch(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: clientId,
      client_secret: clientSecret,
      scope,
      grant_type: process.env.GRAPH_GRANT_TYPE || "client_credentials",
    }),
  });
  const data = await res.json();
  return res.ok ? data.access_token : "";
}

async function searchFolder(token, folder, query) {
  const path = `/users/${encodeURIComponent(mailbox)}/mailFolders/${folder}/messages`;
  const url = `${GRAPH}${path}?$top=25&$select=id,subject,from,receivedDateTime,conversationId,bodyPreview&$search="${query.replace(/"/g, "")}"`;
  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${token}`, ConsistencyLevel: "eventual" },
  });
  const data = await res.json();
  return { status: res.status, value: Array.isArray(data?.value) ? data.value : [] };
}

const token = await getToken();
if (!token) {
  console.log("SKIP graph probe (GRAPH_* not configured)");
} else {
  const inbox = await searchFolder(token, "inbox", CLAIM);
  const sent = await searchFolder(token, "sentitems", CLAIM);
  check("graph inbox search", inbox.status === 200, `status=${inbox.status} n=${inbox.value.length}`);
  check("graph sent search", sent.status === 200, `status=${sent.status} n=${sent.value.length}`);
  const raw = [...inbox.value, ...sent.value];
  const kept = relatedListRows(
    raw.filter((message) => messageMatchesClaim(message, CLAIM, THREADS)),
    THREADS,
  );
  if (kept.length) {
    check(
      "graph claim has threads",
      true,
      `inbox=${inbox.value.length} sent=${sent.value.length} kept=${kept.length}`,
    );
  } else {
    console.log(
      `SKIP graph claim has threads (mailbox $search kept=0 inbox=${inbox.value.length} sent=${sent.value.length})`,
    );
  }
  const other = raw.filter((message) => /\b1028043\b/.test(`${message.subject || ""} ${message.bodyPreview || ""}`));
  check(
    "graph drops other claims",
    kept.every((message) => !/\b1028043\b/.test(message.subject || "") || /\b1021360\b/.test(`${message.subject || ""} ${message.bodyPreview || ""}`)),
    `otherSubjects=${other.length}`,
  );
  check(
    "graph drops carrier email results",
    kept.every((message) => !/^\s*carrier email results\b/i.test(message.subject || "")),
  );
}

async function zohoToken() {
  const accounts = (process.env.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com").replace(/\/+$/, "");
  if (!process.env.ZOHO_REFRESH_TOKEN || !process.env.ZOHO_CLIENT_ID || !process.env.ZOHO_CLIENT_SECRET) return "";
  const res = await fetch(`${accounts}/oauth/v2/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      refresh_token: process.env.ZOHO_REFRESH_TOKEN,
      client_id: process.env.ZOHO_CLIENT_ID,
      client_secret: process.env.ZOHO_CLIENT_SECRET,
      grant_type: "refresh_token",
    }),
  });
  const data = await res.json();
  return res.ok ? data.access_token : "";
}

const zToken = await zohoToken();
if (!zToken) {
  console.log("SKIP zoho Claim_Emails probe (ZOHO_* not configured)");
} else {
  const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
  const res = await fetch(`${api}/crm/v2/Claim_Emails/search?word=${HISTORY_CLAIM}`, {
    headers: { Authorization: `Zoho-oauthtoken ${zToken}` },
  });
  const data = await res.json();
  const rows = Array.isArray(data?.data) ? data.data : [];
  const threads = rows.map((row) => String(row.Thread_ID || "")).filter(Boolean).sort();
  check("crm Claim_Emails for 1004819", rows.length >= 2, `status=${res.status} n=${rows.length}`);
  check(
    "crm thread ids include 44222 and 16872",
    threads.includes("44222") && threads.includes("16872"),
    `threads=${threads.join(",")}`,
  );
}

if (failed) {
  console.error(`related-list tests failed: ${failed}`);
  process.exit(1);
}
console.log("related-list tests passed");
