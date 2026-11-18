/**
 * Counts-only page-2 check via listMessages. No secrets, tokens, bodies.
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";
import { listMessages } from "../server/graph.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, "..", ".env") });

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

const all1 = await listMessages(token, mailbox, { folder: "inbox", top: 20 });
const all2 = await listMessages(token, mailbox, {
  folder: "inbox",
  top: 20,
  nextLink: all1.nextLink,
  more: true,
});
console.log(
  JSON.stringify({
    case: "all_users_pages",
    page1: (all1.value || []).length,
    page1HasMore: Boolean(all1.hasMore),
    page2: (all2.value || []).length,
    page2HasMore: Boolean(all2.hasMore),
  }),
);

const g1 = await listMessages(token, mailbox, { folder: "inbox", recipient: "ggarcia@condata.com", top: 20 });
const g2 = await listMessages(token, mailbox, {
  folder: "inbox",
  recipient: "ggarcia@condata.com",
  top: 20,
  nextLink: g1.nextLink,
  more: true,
  leftover: g1.leftover,
});
const g1Ids = new Set((g1.value || []).map((m) => m.id));
const g2New = (g2.value || []).filter((m) => !g1Ids.has(m.id)).length;
console.log(
  JSON.stringify({
    case: "gustavo_pages",
    page1: (g1.value || []).length,
    page1HasMore: Boolean(g1.hasMore),
    page2: (g2.value || []).length,
    page2New: g2New,
    page2HasMore: Boolean(g2.hasMore),
  }),
);

const ok =
  (all1.value || []).length === 20 &&
  all1.hasMore &&
  (all2.value || []).length > 0 &&
  (g1.value || []).length === 20 &&
  g1.hasMore &&
  g2New > 0;
console.log(JSON.stringify({ page2_gate: ok ? "pass" : "fail" }));
if (!ok) process.exit(2);
