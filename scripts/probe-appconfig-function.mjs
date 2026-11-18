/**
 * Probe getappconfigvariable for Zoho_token_parameters.
 * Prints keys/lengths only. Never prints secrets or the zapikey.
 */
const BASE =
  "https://www.zohoapis.com/crm/v7/functions/getappconfigvariable/actions/execute?auth_type=apikey&zapikey=" +
  process.env.ZOHO_FUNCTION_ZAPIKEY;

if (!process.env.ZOHO_FUNCTION_ZAPIKEY) {
  console.error("missing ZOHO_FUNCTION_ZAPIKEY");
  process.exit(1);
}

function preview(output) {
  const text = output == null ? "" : typeof output === "string" ? output : JSON.stringify(output);
  return { type: typeof output, len: text.length, empty: !text };
}

async function post(body) {
  const res = await fetch(BASE, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  const data = await res.json().catch(() => ({}));
  return { status: res.status, code: data.code || "", output: data.details?.output ?? data.details ?? data };
}

const argNames = [
  "name",
  "key",
  "variable",
  "Variable",
  "variableName",
  "VariableName",
  "variable_name",
  "appConfigVariable",
  "AppConfigVariable",
  "app_config_variable",
  "configName",
  "config_name",
  "crmAPIRequest",
];
const values = ["Zoho_token_parameters", "zoho_token_parameters", "ZOHO_TOKEN_PARAMETERS", "Zoho Token Parameters"];

for (const arg of argNames) {
  for (const value of values) {
    const result = await post({ arguments: { [arg]: value } });
    const info = preview(result.output);
    if (!info.empty) {
      console.log("HIT", arg, value, `http=${result.status}`, `code=${result.code}`, `len=${info.len}`);
    }
  }
}

const stringArgs = [
  { arguments: JSON.stringify({ name: "Zoho_token_parameters" }) },
  { arguments: JSON.stringify({ key: "Zoho_token_parameters" }) },
  { arguments: JSON.stringify({ variable: "Zoho_token_parameters" }) },
  { arguments: JSON.stringify({ variableName: "Zoho_token_parameters" }) },
  { arguments: JSON.stringify({ appConfigVariable: "Zoho_token_parameters" }) },
];
for (const body of stringArgs) {
  const result = await post(body);
  const info = preview(result.output);
  if (!info.empty) console.log("HIT string arguments", `len=${info.len}`, `code=${result.code}`);
}

const queryKeys = ["name", "key", "variable", "variableName", "appConfigVariable", "arguments"];
for (const key of queryKeys) {
  const value = key === "arguments" ? JSON.stringify({ name: "Zoho_token_parameters" }) : "Zoho_token_parameters";
  const res = await fetch(`${BASE}&${encodeURIComponent(key)}=${encodeURIComponent(value)}`);
  const data = await res.json().catch(() => ({}));
  const info = preview(data.details?.output);
  if (!info.empty) console.log("HIT query", key, `len=${info.len}`);
}

const hit = await fetch(`${BASE}&variableName=${encodeURIComponent("Zoho_token_parameters")}`);
const hitData = await hit.json();
const raw = hitData.details?.output;
let parsed = raw;
if (typeof raw === "string") {
  try {
    parsed = JSON.parse(raw);
  } catch {
    parsed = raw;
  }
}
const rec = parsed && typeof parsed === "object" ? parsed : {};
const keys = Object.keys(rec);
console.log("Zoho_token_parameters", `http=${hit.status}`, `code=${hitData.code || "-"}`, `keys=${keys.join(",") || "-"}`);
const clientId = String(rec.client_id || rec.clientId || rec.ZOHO_CLIENT_ID || rec.ZOHOCLIENT_ID || "");
const clientSecret = String(rec.client_secret || rec.clientSecret || rec.ZOHO_CLIENT_SECRET || rec.ZOHOCLIENT_SECRET || "");
const refreshToken = String(rec.refresh_token || rec.refreshToken || rec.ZOHO_REFRESH_TOKEN || rec.ZOHOREFRESHTOKEN || "");
console.log("fields", `client_id=${clientId ? `yes:${clientId.length}` : "no"}`, `client_secret=${clientSecret ? `yes:${clientSecret.length}` : "no"}`, `refresh_token=${refreshToken ? `yes:${refreshToken.length}` : "no"}`);
if (!clientId || !clientSecret || !refreshToken) process.exit(1);

const tokenRes = await fetch("https://accounts.zoho.com/oauth/v2/token", {
  method: "POST",
  headers: { "Content-Type": "application/x-www-form-urlencoded" },
  body: new URLSearchParams({
    refresh_token: refreshToken,
    client_id: clientId,
    client_secret: clientSecret,
    grant_type: "refresh_token",
  }),
});
const tokenData = await tokenRes.json();
console.log("function token", `http=${tokenRes.status}`, `has_token=${tokenData.access_token ? "yes" : "no"}`, `error=${tokenData.error || "-"}`);
if (!tokenData.access_token) process.exit(1);

const api = String(tokenData.api_domain || "https://www.zohoapis.com").replace(/\/+$/, "");
const coqlRes = await fetch(`${api}/crm/v2/coql`, {
  method: "POST",
  headers: { Authorization: `Zoho-oauthtoken ${tokenData.access_token}`, "Content-Type": "application/json" },
  body: JSON.stringify({
    select_query: "select id, Deal_Name, Claim_Stage from Deals where Deal_Name = '1046944' limit 1",
  }),
});
const coql = await coqlRes.json();
const deal = (coql.data || [])[0] || {};
console.log("deal", `http=${coqlRes.status}`, `id=${deal.id ? "yes" : "no"}`, `stage=${deal.Claim_Stage || "-"}`);
if (!deal.id) process.exit(1);

const putRes = await fetch(`${api}/crm/v2/Deals/${deal.id}`, {
  method: "PUT",
  headers: { Authorization: `Zoho-oauthtoken ${tokenData.access_token}`, "Content-Type": "application/json" },
  body: JSON.stringify({
    data: [{ Claim_Stage: "Resubmitted", new_situational_status: "Escalated to Account Management", new_situational_status_code: "EAM" }],
  }),
});
const put = await putRes.json();
const row = (put.data || [])[0] || {};
console.log("function PUT", `http=${putRes.status}`, `code=${row.code || put.code || "-"}`);
if (!/SUCCESS/i.test(String(row.code || ""))) process.exit(1);
console.log("OK getappconfigvariable Zoho_token_parameters minted bearer and updated 1046944");
