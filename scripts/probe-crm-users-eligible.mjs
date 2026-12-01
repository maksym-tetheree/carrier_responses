/**
 * No zdbconnection: refresh_token → Zoho-oauthtoken → GET /crm/v2/users (Zoho REST).
 * Prints counts and masked emails only (no tokens or secrets).
 * Run: node scripts/probe-crm-users-eligible.mjs
 */
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });

const ELIGIBLE = ["Carrier Management Manager", "Carrier Management Analyst"];
const norm = (role) => String(role || "").trim().replace(/\s+/g, " ").toLowerCase();
const isEligible = (role) => ELIGIBLE.some((item) => norm(item) === norm(role));
const maskEmail = (email) => {
  const e = String(email || "");
  const at = e.indexOf("@");
  if (at < 1) return "-";
  return `${e.slice(0, 2)}***${e.slice(at)}`;
};

const accounts = (process.env.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com").replace(/\/+$/, "");
const tokRes = await fetch(`${accounts}/oauth/v2/token`, {
  method: "POST",
  headers: { "Content-Type": "application/x-www-form-urlencoded" },
  body: new URLSearchParams({
    refresh_token: process.env.ZOHO_REFRESH_TOKEN || "",
    client_id: process.env.ZOHO_CLIENT_ID || "",
    client_secret: process.env.ZOHO_CLIENT_SECRET || "",
    grant_type: "refresh_token",
  }),
});
const tok = await tokRes.json();
const token = String(tok.access_token || "");
const api = String(tok.api_domain || process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
console.log(
  "access_token",
  `http=${tokRes.status}`,
  `minted=${token ? "yes" : "no"}`,
  `expires_in=${tok.expires_in || "-"}`,
  `error=${tok.error || "-"}`,
);
if (!token) process.exit(1);

const q = new URLSearchParams({
  type: "ActiveUsers",
  per_page: "200",
  $fields: "id,full_name,email,status,role",
});
const uRes = await fetch(`${api}/crm/v2/users?${q}`, {
  headers: { Authorization: `Zoho-oauthtoken ${token}` },
});
const uJson = await uRes.json();
const users = uJson.users || [];
const mapped = users.map((u) => ({
  name: u.full_name || u.Full_Name || "",
  email: u.email || "",
  role: (u.role && u.role.name) || (typeof u.role === "string" ? u.role : "") || "",
  status: u.status || "",
}));
const eligible = mapped.filter((u) => u.email && isEligible(u.role));
const noRole = mapped.filter((u) => u.email && !u.role).length;
console.log("crm_users", `http=${uRes.status}`, `active=${users.length}`, `eligible_roles=${eligible.length}`, `missing_role=${noRole}`);
for (const u of eligible.slice(0, 10)) {
  console.log(" eligible", u.name || "-", u.role, maskEmail(u.email));
}
if (eligible.length > 10) console.log(` ... +${eligible.length - 10} more`);
if (!eligible.length) process.exit(1);
console.log("OK crm users with eligible roles");