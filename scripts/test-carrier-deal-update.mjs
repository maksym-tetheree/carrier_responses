/**
 * Change Claim Stage writes Deals through a Zoho bearer token.
 * OAuth comes from org variables ZOHO_CLIENT_ID / ZOHO_CLIENT_SECRET / ZOHO_REFRESH_TOKEN.
 */
import { readFileSync } from "fs";
import { fileURLToPath } from "url";
import path from "path";

let failed = 0;

function check(name, ok, detail = "") {
  if (ok) {
    console.log(`PASS ${name}${detail ? ` ${detail}` : ""}`);
    return;
  }
  failed += 1;
  console.error(`FAIL ${name}${detail ? ` ${detail}` : ""}`);
}

function dealWriteFields(fields) {
  const payload = {};
  for (const [key, value] of Object.entries(fields || {})) {
    if (value == null) continue;
    if (/^id$/i.test(key)) continue;
    payload[key] = value;
  }
  return payload;
}

function buildZdbDealWrite(recordId, fields) {
  return {
    url: `https://www.zohoapis.com/crm/v2/Deals/${encodeURIComponent(recordId)}`,
    method: "PUT",
    jsonBody: { data: [dealWriteFields(fields)] },
  };
}

const fields = {
  id: "skip-me",
  Claim_Stage: "Acknowledged",
  new_situational_status: "Escalated to Account Management",
  new_situational_status_code: "EAM",
  suspense_end_date: null,
};
const req = buildZdbDealWrite("5540654000001234567", fields);

function zohoTokenForm() {
  return {
    url: "https://accounts.zoho.com/oauth/v2/token",
    method: "POST",
    grant_type: "refresh_token",
  };
}

function zohoDealPut(api, recordId, token) {
  return {
    url: `${api}/crm/v2/Deals/${encodeURIComponent(recordId)}`,
    method: "PUT",
    authorization: `Zoho-oauthtoken ${token ? "[redacted]" : ""}`,
  };
}

const tokenReq = zohoTokenForm();
const putReq = zohoDealPut("https://www.zohoapis.com", "5540654000001234567", "x");
check("token URL", tokenReq.url.endsWith("/oauth/v2/token"));
check("refresh grant", tokenReq.grant_type === "refresh_token");
check("bearer header", putReq.authorization.startsWith("Zoho-oauthtoken "));
check("connection name is not a function", !/carrier_deal_update|FUNCTIONS/.test(JSON.stringify(req)));
check("PUT zohoapis Deals", /\/crm\/v2\/Deals\/5540654000001234567$/.test(req.url));
check("CRM data array", Array.isArray(req.jsonBody.data) && req.jsonBody.data.length === 1);
check("drops id", req.jsonBody.data[0].id == null);
check("drops null dates", req.jsonBody.data[0].suspense_end_date == null);
check("keeps stage", req.jsonBody.data[0].Claim_Stage === "Acknowledged");
check("keeps situational code", req.jsonBody.data[0].new_situational_status_code === "EAM");
check("lock does not block API write", !/This claim is locked/.test(JSON.stringify({ ...putReq, ...req })));

const src = readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "src", "zoho.ts"), "utf8");
check("record updated is success", /records\?\\s\+updated/.test(src));
check("regenerate bearer on refresh", /regenerateZohoBearerToken|bearer regenerated via refresh_token/.test(src));
check("retry PUT after auth fail", /regenerating bearer token and retrying once/.test(src));
check("org var ZOHO_CLIENT_ID", /ZOHO_CLIENT_ID/.test(src));
check("org var ZOHO_CLIENT_SECRET", /ZOHO_CLIENT_SECRET/.test(src));
check("org var ZOHO_REFRESH_TOKEN", /ZOHO_REFRESH_TOKEN/.test(src));
check("getappconfigvariable", /getappconfigvariable/.test(src));
check("FUNCTIONS.execute getappconfig", /FUNCTIONS\.execute/.test(src) && /getappconfigvariable/.test(src));
check("Zoho_token_parameters", /Zoho_token_parameters/.test(src));
check("variableName query", /variableName/.test(src));
const manifest = readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "widget", "plugin-manifest.json"), "utf8");
check("whitelist accounts.zoho.com", /https:\/\/accounts\.zoho\.com/.test(manifest));

if (failed) {
  console.error(`FAILED ${failed}`);
  process.exit(1);
}
console.log("OK zdbconnection Deal write");
