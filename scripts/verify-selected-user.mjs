/**
 * Counts-only check that selected-user listMessages returns inbound. No secrets, bodies, or tokens.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";
import { listMessages } from "../server/graph.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, "..", ".env") });

const email = process.argv[2] || "blugo@condata.com";
const mailbox = process.env.GRAPH_MAILBOX || "correspondence@condata.com";

async function getToken() {
  const tenantId = process.env.GRAPH_TENANT_ID;
  const clientId = process.env.GRAPH_CLIENT_ID;
  const clientSecret = process.env.GRAPH_CLIENT_SECRET;
  const scope = process.env.GRAPH_SCOPE || "https://graph.microsoft.com/.default";
  const grantType = process.env.GRAPH_GRANT_TYPE || "client_credentials";
  if (!tenantId || !clientId || !clientSecret) throw new Error("GRAPH credentials missing");
  const res = await fetch(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: clientId,
      client_secret: clientSecret,
      scope,
      grant_type: grantType,
    }),
  });
  const data = await res.json();
  if (!res.ok || !data.access_token) throw new Error(`token_failed status=${res.status}`);
  return data.access_token;
}

const token = await getToken();
console.log("token=ok");
const page = await listMessages(token, mailbox, {
  folder: "inbox",
  recipient: email,
  top: 20,
});
const count = (page.value || []).length;
console.log(
  JSON.stringify({
    email,
    inboundCount: count,
    hasRows: count > 0 ? "yes" : "no",
    searchedEmails: page.searchedEmails || [],
  }),
);
if (!count) process.exit(2);
