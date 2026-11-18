/**
 * Find Deals that have a situational value. No tokens.
 */
import dotenv from "dotenv";
dotenv.config({ path: ".env" });

async function token() {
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
  if (!data.access_token) throw new Error(`token ${res.status}`);
  return data.access_token;
}

const api = (process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
const tok = await token();
const queries = [
  "select id, Deal_Name, Claim_Stage, new_situational_status, claim_situational_status_code_definition from Deals where new_situational_status is not null limit 8",
  "select id, Deal_Name, Claim_Stage, claim_situational_status_code_definition from Deals where claim_situational_status_code_definition is not null limit 8",
];
for (const select_query of queries) {
  const res = await fetch(`${api}/crm/v2/coql`, {
    method: "POST",
    headers: { Authorization: `Zoho-oauthtoken ${tok}`, "Content-Type": "application/json" },
    body: JSON.stringify({ select_query }),
  });
  const data = await res.json();
  const rows = data.data || [];
  console.log(`coql status=${res.status} n=${rows.length} q=${select_query.slice(0, 60)}`);
  for (const row of rows.slice(0, 8)) {
    console.log(
      JSON.stringify({
        name: row.Deal_Name,
        stage: row.Claim_Stage,
        newsit: row.new_situational_status || "",
        sitdef: row.claim_situational_status_code_definition || "",
      }),
    );
  }
}
