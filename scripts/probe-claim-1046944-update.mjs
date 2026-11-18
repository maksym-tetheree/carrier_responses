/**
 * Bearer token first, then update locked-or-not Deal 1046944 via CRM API.
 * Prints codes only. No tokens.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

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
  console.log("token", `http=${res.status}`, `has_token=${data.access_token ? "yes" : "no"}`, `error=${data.error || "-"}`);
  if (!data.access_token) throw new Error("no access_token");
  return {
    token: data.access_token,
    api: String(data.api_domain || process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, ""),
  };
}

async function zoho(token, api, method, path, body) {
  const res = await fetch(`${api}${path}`, {
    method,
    headers: {
      Authorization: `Zoho-oauthtoken ${token}`,
      ...(body ? { "Content-Type": "application/json" } : {}),
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  return { status: res.status, data: await res.json().catch(() => ({})) };
}

const { token, api } = await zohoToken();
const coql = await zoho(token, api, "POST", "/crm/v2/coql", {
  select_query:
    "select id, Deal_Name, Claim_Stage, new_situational_status, new_situational_status_code, carrier_claim_number from Deals where Deal_Name = '1046944' limit 1",
});
const deal = (coql.data?.data || [])[0] || {};
console.log("deal", `http=${coql.status}`, `id=${deal.id ? "yes" : "no"}`, `stage=${deal.Claim_Stage || "-"}`, `sit=${deal.new_situational_status || "-"}`);
if (!deal.id) process.exit(1);

const lock = await zoho(token, api, "GET", `/crm/v8/Deals/${deal.id}/Locking_Information__s?fields=id,Lock_Source__s`);
console.log(
  "lock",
  `http=${lock.status}`,
  `n=${(lock.data?.data || []).length}`,
  `src=${lock.data?.data?.[0]?.Lock_Source__s || lock.data?.code || "-"}`,
);

const payload = {
  Claim_Stage: "Resubmitted",
  new_situational_status: "Escalated to Account Management",
  new_situational_status_code: "EAM",
  claim_situational_status_code: "EAM",
  claim_situational_status_code_definition: "Escalated to Account Management",
  in_suspense: true,
  resubmission_date: new Date().toISOString().slice(0, 10),
};
const put = await zoho(token, api, "PUT", `/crm/v2/Deals/${deal.id}`, { data: [payload] });
const row = put.data?.data?.[0] || {};
console.log(
  "bearer PUT",
  `http=${put.status}`,
  `code=${row.code || put.data?.code || "-"}`,
  `api=${row.details?.api_name || "-"}`,
  String(row.message || put.data?.message || "").slice(0, 120),
);
if (!/SUCCESS/i.test(String(row.code || ""))) process.exit(1);

const verify = await zoho(
  token,
  api,
  "GET",
  `/crm/v2/Deals/${deal.id}?fields=Claim_Stage,new_situational_status,new_situational_status_code`,
);
const got = (verify.data?.data || [])[0] || {};
const ok = String(got.Claim_Stage || "") === "Resubmitted";
console.log("verify", `http=${verify.status}`, `stage=${got.Claim_Stage || "-"}`, `sit=${got.new_situational_status || "-"}`, `ok=${ok ? "yes" : "no"}`);
if (!ok) process.exit(1);
console.log("OK locked-or-not Deal updated with bearer API");
