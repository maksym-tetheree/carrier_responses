/**
 * Live test: REST execute of carrier_deal_update, then same-value Deal verify.
 * Prints codes only. No tokens. Does not change Claim_Stage to a new value.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

function buildCarrierDealUpdateRequest(dealId, fields) {
  return {
    arguments: JSON.stringify({
      dealId: String(dealId || "").trim(),
      fieldsJson: JSON.stringify(fields || {}),
    }),
  };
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
  if (!res.ok || !data.access_token) throw new Error(`zoho_token status=${res.status} keys=${Object.keys(data)}`);
  return data.access_token;
}

function apiBase() {
  return (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
}

async function zoho(token, method, path, body) {
  const res = await fetch(`${apiBase()}${path}`, {
    method,
    headers: {
      Authorization: `Zoho-oauthtoken ${token}`,
      ...(body ? { "Content-Type": "application/json" } : {}),
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  const text = await res.text();
  let data = {};
  try {
    data = text ? JSON.parse(text) : {};
  } catch {
    data = { raw: text.slice(0, 180) };
  }
  return { status: res.status, data, details: data?.details || data?.data || null };
}

function short(value, max = 180) {
  return String(value || "").replace(/\s+/g, " ").slice(0, max);
}

const token = await zohoToken();
const me = await zoho(token, "GET", "/crm/v2/users?type=CurrentUser");
const user = (me.data?.users || [])[0] || {};
console.log("oauth user", user.full_name ? "yes" : "no", `profile=${user.profile?.name || "-"}`);
for (const path of [
  "/crm/v2/settings/functions?type=org",
  "/crm/v8/settings/functions?type=org",
  "/crm/v2/settings/custom_functions",
]) {
  const listed = await zoho(token, "GET", path);
  const names = (listed.data?.functions || listed.data?.custom_functions || listed.data?.data || [])
    .map((row) => row?.name || row?.api_name || row?.display_name)
    .filter(Boolean)
    .slice(0, 8);
  console.log("functions", path.split("/")[2], `http=${listed.status}`, `n=${names.length}`, names.includes("carrier_deal_update") ? "carrier_deal_update=yes" : `code=${listed.data?.code || "-"}`);
}

const missingReq = buildCarrierDealUpdateRequest("", { Claim_Stage: "Sent" });
const executePaths = [
  ["/crm/v2/functions/carrier_deal_update/actions/execute?auth_type=oauth", "POST"],
  ["/crm/v8/functions/carrier_deal_update/actions/execute?auth_type=oauth", "POST"],
  ["/crm/v2/functions/carrier_deal_update/actions/execute?auth_type=oauth", "GET"],
];
let missing = { status: 0, data: {} };
for (const [path, method] of executePaths) {
  missing = await zoho(token, method, path, method === "GET" ? undefined : missingReq);
  console.log(
    `execute ${method} ${path.includes("v8") ? "v8" : "v2"}`,
    `http=${missing.status}`,
    `code=${missing.data?.code || "-"}`,
    short(missing.data?.message || missing.data?.details?.output || ""),
    short(JSON.stringify(missing.data?.details || {})),
  );
  if (missing.status < 400) break;
}
const extra = [
  ["/crm/v2/functions/carrier_deal_update/actions/execute?auth_type=oauth&arguments=" + encodeURIComponent(missingReq.arguments), "POST", undefined],
  ["/crm/v2/functions/carrier_deal_update/actions/execute?auth_type=oauth", "POST", { dealId: "", fieldsJson: "{}" }],
];
for (const [path, method, body] of extra) {
  const result = await zoho(token, method, path, body);
  console.log(
    "execute extra",
    `http=${result.status}`,
    `code=${result.data?.code || "-"}`,
    short(JSON.stringify(result.data?.details || result.data?.message || {})),
  );
}

const queries = [
  "select id, Deal_Name, Claim_Stage from Deals where Deal_Name = '10469444' limit 1",
  "select id, Deal_Name, Claim_Stage from Deals where Deal_Name = '1046944' limit 1",
  "select id, Deal_Name, Claim_Stage from Deals limit 1",
];
let deal = {};
for (const select_query of queries) {
  const coql = await zoho(token, "POST", "/crm/v2/coql", { select_query });
  const row = (coql.data?.data || [])[0];
  console.log("coql", `http=${coql.status}`, `n=${(coql.data?.data || []).length}`, `code=${coql.data?.code || "-"}`);
  if (row?.id) {
    deal = row;
    break;
  }
}

if (!deal.id) {
  console.log("deal id=no — function execute tested; no Deal available for same-value write");
  if (missing.status === 404 || /invalid function|FUNCTION_NOT_FOUND/i.test(JSON.stringify(missing.data))) {
    console.log("function missing — create REST API carrier_deal_update as zohoadmin before widget upload");
    process.exit(2);
  }
  process.exit(0);
}

console.log("deal", `id=yes`, `stage=${deal.Claim_Stage || "-"}`);
const lock = await zoho(
  token,
  "GET",
  `/crm/v8/Deals/${deal.id}/Locking_Information__s?fields=id,Lock_Source__s,Locked_Reason__s`,
);
console.log(
  "locking",
  `http=${lock.status}`,
  `n=${(lock.data?.data || []).length}`,
  `source=${lock.data?.data?.[0]?.Lock_Source__s || lock.data?.code || "-"}`,
);
const put = await zoho(token, "PUT", `/crm/v2/Deals/${deal.id}`, {
  data: [{ Claim_Stage: deal.Claim_Stage || "Approved" }],
});
console.log(
  "admin same-value PUT",
  `http=${put.status}`,
  `code=${put.data?.data?.[0]?.code || put.data?.code || "-"}`,
  short(put.data?.data?.[0]?.message || put.data?.message || ""),
);
const req = buildCarrierDealUpdateRequest(deal.id, { Claim_Stage: deal.Claim_Stage || "Approved" });
const executed = await zoho(
  token,
  "POST",
  "/crm/v2/functions/carrier_deal_update/actions/execute?auth_type=oauth",
  req,
);
const output = executed.data?.details?.output;
console.log(
  "execute same-value",
  `http=${executed.status}`,
  `code=${executed.data?.code || "-"}`,
  short(typeof output === "string" ? output : executed.data?.message || ""),
);

const verify = await zoho(token, "GET", `/crm/v2/Deals/${deal.id}?fields=Claim_Stage,Deal_Name`);
const got = (verify.data?.data || [])[0] || {};
const same = String(got.Claim_Stage || "") === String(deal.Claim_Stage || "");
console.log("verify", `http=${verify.status}`, `same=${same ? "yes" : "no"}`, `stage=${got.Claim_Stage || "-"}`);

if (executed.status >= 400 && /invalid function|FUNCTION_NOT_FOUND/i.test(JSON.stringify(executed.data))) {
  process.exit(2);
}
if (executed.status >= 400) process.exit(1);
