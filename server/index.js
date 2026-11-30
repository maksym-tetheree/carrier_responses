import cors from "cors";
import dotenv from "dotenv";
import express from "express";
import fs from "fs";
import http from "http";
import https from "https";
import path from "path";
import { fileURLToPath } from "url";
import { CERT_PATH, KEY_PATH, ensureLocalCerts } from "../scripts/ensure-local-certs.mjs";
import {
  getAttachment,
  getConversation,
  getFolder,
  getMessage,
  isInbound,
  isLikelyResponse,
  listAttachments,
  listFolders,
  listMailboxes,
  markRead,
  archiveMessage,
  unarchiveMessage,
} from "./graph.js";
import { discoverMailboxes, loadMailboxMessages } from "./discover.js";
import { extractClaimNumbersFromThread, pickOriginalOutbound } from "./claims.js";
import { forwardCrmRequest, pagesHealth } from "./pages-crm.js";
import { getZohoAccessToken, resolveClaims, zohoConfigured } from "./zoho.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, "..", ".env") });

const app = express();
const PORT = Number(process.env.PORT || 3001);
const HTTP_PORT = Number(process.env.HTTP_PORT || 3002);
const HOST = process.env.HOST || "127.0.0.1";
const VERSION = readVersion(); // package.json, shown in sidebar (re-read on health below)

let tokenCache = { accessToken: null, expiresAt: 0 };

const ZOHO_HOST =
  /(^|\.)(zoho\.[a-z.]+|zohostatic\.com|zohousercontent\.com|localzohostatic\.com|zohopublic\.com|zohocdn\.com|zwidgets\.com|zappsusercontent\.com|zohoapis\.[a-z.]+)$/i;
const TUNNEL_HOST =
  /(^|\.)(trycloudflare\.com|cfargotunnel\.com|ngrok-free\.app|ngrok\.io|ngrok\.app|loca\.lt)$/i;

function extraCorsOrigins() {
  return (process.env.CORS_ORIGIN || "")
    .split(",")
    .map((value) => value.trim())
    .filter(Boolean);
}

export function isAllowedOrigin(origin) {
  if (!origin) return true;
  if (extraCorsOrigins().includes("*") || extraCorsOrigins().includes(origin)) return true;
  try {
    const url = new URL(origin);
    const host = url.hostname.toLowerCase();
    if (url.protocol !== "http:" && url.protocol !== "https:") return false;
    return (
      host === "localhost" ||
      host === "127.0.0.1" ||
      host === "::1" ||
      host.endsWith(".github.io") ||
      ZOHO_HOST.test(host) ||
      TUNNEL_HOST.test(host)
    );
  } catch {
    return false;
  }
}

const corsOptions = {
  origin(origin, callback) {
    if (isAllowedOrigin(origin)) callback(null, origin || true);
    else callback(null, false);
  },
  methods: ["GET", "HEAD", "POST", "PUT", "PATCH", "DELETE", "OPTIONS"],
  allowedHeaders: ["Content-Type", "Authorization", "x-mailbox"],
  exposedHeaders: ["Content-Disposition"],
  credentials: false,
  optionsSuccessStatus: 204,
  maxAge: 86400,
};

function requestedTrue(value) {
  return String(value || "").toLowerCase() === "true";
}

function applyPrivateNetworkHeaders(req, res) {
  const origin = req.headers.origin;
  if (!origin || !isAllowedOrigin(origin)) return false;
  res.setHeader("Access-Control-Allow-Origin", origin);
  res.append("Vary", "Origin");
  if (requestedTrue(req.headers["access-control-request-private-network"])) {
    res.setHeader("Access-Control-Allow-Private-Network", "true");
  }
  if (requestedTrue(req.headers["access-control-request-local-network"])) {
    res.setHeader("Access-Control-Allow-Local-Network", "true");
  }
  return true;
}

app.use((req, res, next) => {
  const allowed = applyPrivateNetworkHeaders(req, res);
  if (req.method !== "OPTIONS") return next();
  if (req.headers.origin && !allowed) return res.status(403).end();
  res.setHeader("Access-Control-Allow-Methods", corsOptions.methods.join(","));
  res.setHeader(
    "Access-Control-Allow-Headers",
    req.headers["access-control-request-headers"] || "Content-Type, Authorization, x-mailbox",
  );
  res.setHeader("Access-Control-Max-Age", String(corsOptions.maxAge));
  if (requestedTrue(req.headers["access-control-request-private-network"])) {
    res.setHeader("Access-Control-Allow-Private-Network", "true");
  }
  if (requestedTrue(req.headers["access-control-request-local-network"])) {
    res.setHeader("Access-Control-Allow-Local-Network", "true");
  }
  return res.status(204).end();
});
app.use(cors(corsOptions));
app.use(express.json());

function readVersion() {
  try {
    const pkg = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "package.json"), "utf8"));
    return pkg.version || "0.0.0";
  } catch {
    return "0.0.0";
  }
}

function envConfig() {
  return {
    tenantId: process.env.GRAPH_TENANT_ID,
    clientId: process.env.GRAPH_CLIENT_ID,
    clientSecret: process.env.GRAPH_CLIENT_SECRET,
    scope: process.env.GRAPH_SCOPE || "https://graph.microsoft.com/.default",
    grantType: process.env.GRAPH_GRANT_TYPE || "client_credentials",
    mailbox: process.env.GRAPH_MAILBOX || "correspondence@condata.com",
  };
}

function resolveMailbox(req) {
  const header = req.headers["x-mailbox"];
  const query = req.query.mailbox;
  const mailbox = String(query || header || envConfig().mailbox || "").trim();
  return mailbox;
}

async function resolveMailboxes(req, token) {
  const requested = resolveMailbox(req);
  if (requested) return [requested];
  const discovered = await discoverMailboxes(token, envConfig().mailbox);
  if (!discovered.length) {
    const error = new Error("Microsoft Graph denied directory access, so no mailbox could be loaded. Grant application permissions Mail.Read and User.Read.All, then grant admin consent.");
    error.status = 502;
    error.code = "MAILBOX_NOT_FOUND";
    throw error;
  }
  return discovered;
}

async function requireMailbox(req, res, token) {
  try {
    const mailboxes = await resolveMailboxes(req, token);
    return mailboxes[0];
  } catch (err) {
    sendError(res, err);
    return null;
  }
}

async function getAccessToken() {
  if (tokenCache.accessToken && Date.now() < tokenCache.expiresAt) {
    return tokenCache.accessToken;
  }

  const { tenantId, clientId, clientSecret, scope, grantType } = envConfig();
  if (!tenantId || !clientId || !clientSecret) {
    const error = new Error("Graph API credentials are missing on the server.");
    error.status = 500;
    error.code = "CONFIG";
    throw error;
  }

  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope,
    grant_type: grantType,
  });

  const res = await fetch(
    `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body,
    },
  );

  const data = await res.json();
  if (!res.ok || !data.access_token) {
    const error = new Error(data.error_description || "Failed to obtain Graph access token.");
    error.status = res.status;
    error.graph = data;
    throw error;
  }

  tokenCache = {
    accessToken: data.access_token,
    expiresAt: Date.now() + Math.max(30, Number(data.expires_in || 3600) - 90) * 1000,
  };
  return tokenCache.accessToken;
}

function sendError(res, err) {
  const status = err.status || 500;
  res.status(status).json({
    error: err.message || "Unexpected server error",
    code: err.code || err.graph?.code || "GRAPH_ERROR",
    details: err.graph || undefined,
  });
}

/** GitHub Pages widget: OAuth refresh + CRM forward (secrets in server env only). */
app.get("/api/pages/health", async (_req, res) => {
  try {
    res.json(await pagesHealth());
  } catch (err) {
    sendError(res, err);
  }
});

app.post("/api/pages/crm", async (req, res) => {
  try {
    const result = await forwardCrmRequest(req.body);
    res.status(result.ok ? 200 : result.status || 502).json(result);
  } catch (err) {
    sendError(res, err);
  }
});

app.get("/api/health", async (_req, res) => {
  const cfg = envConfig();
  let mailbox = cfg.mailbox || null;
  try {
    const token = await getAccessToken();
    const mailboxes = await discoverMailboxes(token, cfg.mailbox);
    mailbox = mailboxes[0] || null;
    res.json({
      ok: true,
      version: readVersion(),
      mailbox,
      mailboxCount: mailboxes.length,
      configured: Boolean(cfg.tenantId && cfg.clientId && cfg.clientSecret),
      zohoConfigured: zohoConfigured(),
    });
  } catch {
    res.json({
      ok: true,
      version: readVersion(),
      mailbox,
      mailboxCount: mailbox ? 1 : 0,
      configured: Boolean(cfg.tenantId && cfg.clientId && cfg.clientSecret),
      zohoConfigured: zohoConfigured(),
    });
  }
});

/** Dev/local: WorkDrive PDF for Send Email `WD_File_ID` (same OAuth as CRM probes). */
app.get("/api/workdrive/download/:fileId", async (req, res) => {
  try {
    const fileId = String(req.params.fileId || "").trim();
    if (!fileId) {
      res.status(400).json({ error: "Missing file id." });
      return;
    }
    const { accessToken, apiUrl } = await getZohoAccessToken();
    const api = String(apiUrl || process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, "");
    const auth = { Authorization: `Zoho-oauthtoken ${accessToken}` };
    const metaRes = await fetch(`${api}/workdrive/api/v1/files/${encodeURIComponent(fileId)}`, { headers: auth });
    const meta = await metaRes.json().catch(() => ({}));
    const attrs = meta?.data?.attributes || {};
    const name = String(attrs.name || attrs.file_name || "claim.pdf").replace(/[^\w.\-]+/g, "_");
    const candidates = [
      String(attrs.download_url || attrs.download_url_w_filename || "").trim(),
      `${api}/workdrive/api/v1/download/${encodeURIComponent(fileId)}`,
    ].filter((url) => /^https?:\/\//i.test(url));
    for (const url of candidates) {
      const fileRes = await fetch(url, {
        headers: { ...auth, Accept: "application/pdf, application/octet-stream, */*" },
      });
      if (!fileRes.ok) continue;
      const buf = Buffer.from(await fileRes.arrayBuffer());
      if (buf.length < 8 || buf[0] !== 0x25 || buf[1] !== 0x50 || buf[2] !== 0x44 || buf[3] !== 0x46) continue;
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Disposition", `inline; filename="${name}"`);
      res.setHeader("X-Claim-Pdf-Bytes", String(buf.length));
      res.send(buf);
      return;
    }
    res.status(404).json({ error: "WorkDrive file is not a downloadable PDF." });
  } catch (err) {
    handleError(res, err);
  }
});

app.get("/api/mailboxes", async (req, res) => {
  try {
    const token = await getAccessToken();
    const data = await listMailboxes(token);
    res.json({
      value: (data.value || []).map((user) => ({
        id: user.id,
        displayName: user.displayName,
        mail: user.mail || user.userPrincipalName,
        userPrincipalName: user.userPrincipalName,
      })),
    });
  } catch (err) {
    sendError(res, err);
  }
});

app.get("/api/folders", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    const data = await listFolders(token, mailbox);
    res.json(data);
  } catch (err) {
    sendError(res, err);
  }
});

app.get("/api/messages", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailboxes = await resolveMailboxes(req, token);
    const view = String(req.query.view || "inbound");
    const folder = String(req.query.folder || (view === "sent" ? "sentitems" : "inbox"));
    const search = String(req.query.q || "");
    const userQuery = req.query.user;
    const recipient = Array.isArray(userQuery) ? userQuery.join(",") : String(userQuery || "").trim();
    const topRaw = Number(req.query.top);
    const top = topRaw === 10 || topRaw === 20 || topRaw === 50 ? topRaw : 20;
    const nextLink = String(req.query.next || "").trim();
    const more = String(req.query.more || "") === "1" || Boolean(nextLink);
    const listed = await loadMailboxMessages(token, mailboxes, {
      folder,
      search,
      top,
      recipient,
      nextLink,
      more,
    });
    let messages = listed.messages;
    const searchedEmails = listed.searchedEmails.length
      ? listed.searchedEmails
      : recipient
        ? recipient
            .split(/[,;\s]+/)
            .map((item) => item.trim().toLowerCase())
            .filter((item) => item.includes("@"))
        : [];

    if (view === "unread") {
      messages = messages.filter((message) => message.isRead === false && isInbound(message, message.mailbox));
    } else if (view === "responses") {
      messages = messages.filter((message) => isLikelyResponse(message, message.mailbox));
    } else if (view === "inbound" || view === "inbox" || folder === "archive") {
      messages = messages.filter((message) => isInbound(message, message.mailbox));
    }

    if (recipient) {
      console.log(
        `[messages] user=${recipient} searched=${searchedEmails.join(",") || "-"} view=${view} count=${messages.length}`,
      );
    }

    let folderMeta = null;
    try {
      folderMeta = await getFolder(token, mailboxes[0], folder);
    } catch {
      folderMeta = null;
    }

    res.json({
      value: messages,
      folder: folderMeta,
      mailboxes,
      searchedEmails,
      nextLink: listed.nextLink || null,
      leftover: listed.leftover || [],
      hasMore: Boolean(listed.hasMore),
    });
  } catch (err) {
    sendError(res, err);
  }
});

app.get("/api/messages/:id", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    const message = await getMessage(token, mailbox, req.params.id);
    res.json({ ...message, mailbox });
  } catch (err) {
    sendError(res, err);
  }
});

app.get("/api/messages/:id/attachments", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    const data = await listAttachments(token, mailbox, req.params.id);
    res.json(data);
  } catch (err) {
    sendError(res, err);
  }
});

app.get("/api/messages/:id/attachments/:attachmentId", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    const attachment = await getAttachment(token, mailbox, req.params.id, req.params.attachmentId);
    if (!attachment?.contentBytes) {
      res.status(404).json({ error: "Attachment content is not available." });
      return;
    }
    const buffer = Buffer.from(attachment.contentBytes, "base64");
    res.setHeader("Content-Type", attachment.contentType || "application/octet-stream");
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="${encodeURIComponent(attachment.name || "attachment")}"`,
    );
    res.send(buffer);
  } catch (err) {
    sendError(res, err);
  }
});

async function claimsForConversation(messages, mailbox) {
  const original = pickOriginalOutbound(messages, mailbox);
  const numbers = extractClaimNumbersFromThread(messages, mailbox);
  try {
    const claims = await resolveClaims(numbers);
    return {
      claims,
      originalMessageId: original?.id || null,
    };
  } catch {
    return {
      claims: numbers.map((number) => ({ number, dealId: null, dealName: null, url: null })),
      originalMessageId: original?.id || null,
    };
  }
}

app.get("/api/messages/:id/conversation", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    const message = await getMessage(token, mailbox, req.params.id);
    let conversation = [{ ...message, mailbox }];
    try {
      const data = await getConversation(
        token,
        mailbox,
        message.conversationId || "-",
        String(req.query.subject || message.subject || ""),
      );
      const merged = new Map();
      for (const item of data.value || []) {
        if (item?.id) merged.set(item.id, { ...item, mailbox });
      }
      const existing = merged.get(message.id);
      merged.set(
        message.id,
        existing
          ? {
              ...existing,
              ...message,
              mailbox,
              body: message.body || existing.body,
              uniqueBody: message.uniqueBody || existing.uniqueBody,
            }
          : { ...message, mailbox },
      );
      conversation = [...merged.values()];
    } catch {
      conversation = [{ ...message, mailbox }];
    }
    const { claims, originalMessageId } = await claimsForConversation(conversation, mailbox);
    res.json({ value: conversation, claims, originalMessageId, message: { ...message, mailbox } });
  } catch (err) {
    sendError(res, err);
  }
});

app.get("/api/conversations/:conversationId", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    const data = await getConversation(
      token,
      mailbox,
      req.params.conversationId,
      String(req.query.subject || ""),
    );
    const value = (data.value || []).map((message) => ({ ...message, mailbox }));
    const { claims, originalMessageId } = await claimsForConversation(value, mailbox);
    res.json({ value, claims, originalMessageId });
  } catch (err) {
    sendError(res, err);
  }
});

app.get("/api/messages/:id/claims", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    const message = await getMessage(token, mailbox, req.params.id);
    let conversation = [message];
    try {
      const data = await getConversation(
        token,
        mailbox,
        message.conversationId || "-",
        message.subject || "",
      );
      const merged = new Map();
      for (const item of data.value || []) {
        if (item?.id) merged.set(item.id, { ...item, mailbox });
      }
      const existing = merged.get(message.id);
      merged.set(
        message.id,
        existing
          ? {
              ...existing,
              ...message,
              mailbox,
              body: message.body || existing.body,
              uniqueBody: message.uniqueBody || existing.uniqueBody,
            }
          : { ...message, mailbox },
      );
      conversation = [...merged.values()];
    } catch {
      conversation = [{ ...message, mailbox }];
    }
    const { claims, originalMessageId } = await claimsForConversation(conversation, mailbox);
    res.json({ claims, originalMessageId });
  } catch (err) {
    sendError(res, err);
  }
});

app.patch("/api/messages/:id/read", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    const isRead = req.body?.isRead !== false;
    await markRead(token, mailbox, req.params.id, isRead);
    res.json({ ok: true, isRead });
  } catch (err) {
    sendError(res, err);
  }
});

app.post("/api/messages/:id/archive", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    await archiveMessage(token, mailbox, req.params.id);
    res.json({ ok: true });
  } catch (err) {
    sendError(res, err);
  }
});

app.post("/api/messages/:id/unarchive", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    await unarchiveMessage(token, mailbox, req.params.id);
    res.json({ ok: true });
  } catch (err) {
    sendError(res, err);
  }
});

const distDir = path.join(__dirname, "..", "dist");
if (fs.existsSync(distDir)) {
  app.use(express.static(distDir));
  app.get("*", (req, res, next) => {
    if (req.path.startsWith("/api")) return next();
    res.sendFile(path.join(distDir, "index.html"));
  });
}

function listenHttp() {
  const server = app.listen(PORT, HOST, () => {
    console.log(`Correspondance Inbox ${VERSION} listening on http://${HOST}:${PORT}`);
    console.log("HTTPS is off. Zoho CRM widgets on https://crm.zoho.com cannot call this HTTP API (mixed content).");
  });
  server.on("error", (err) => {
    console.error(`Failed to bind HTTP ${HOST}:${PORT}:`, err.message);
    process.exit(1);
  });
}

function listenTunnelHttp() {
  if (!HTTP_PORT || HTTP_PORT === PORT) return;
  const server = http.createServer(app);
  server.on("error", (err) => {
    console.error(`Failed to bind HTTP ${HOST}:${HTTP_PORT}:`, err.message);
  });
  server.listen(HTTP_PORT, HOST, () => {
    console.log(`Correspondance Inbox ${VERSION} also listening on http://${HOST}:${HTTP_PORT} (public tunnel target)`);
  });
}

function listenHttps(keyPath, certPath) {
  const server = https.createServer({ key: fs.readFileSync(keyPath), cert: fs.readFileSync(certPath) }, app);
  server.on("error", (err) => {
    console.error(`Failed to bind HTTPS ${HOST}:${PORT}:`, err.message);
    process.exit(1);
  });
  server.listen(PORT, HOST, () => {
    console.log(`Correspondance Inbox ${VERSION} listening on https://${HOST}:${PORT}`);
    console.log(`Trust ${certPath} so the Zoho widget can fetch mail:`);
    console.log(`  certutil -addstore -user Root "${certPath}"`);
    console.log("Then restart the browser. Mail fetch is browser → this API; do not use ZOHO.CRM.CONNECTION.invoke for localhost.");
  });
}

const httpsWanted = process.env.HTTPS !== "0" && process.env.HTTPS !== "false";
if (httpsWanted) {
  try {
    const keyPath = process.env.TLS_KEY_FILE || KEY_PATH;
    const certPath = process.env.TLS_CERT_FILE || CERT_PATH;
    if (!fs.existsSync(keyPath) || !fs.existsSync(certPath)) {
      ensureLocalCerts();
    }
    listenHttps(process.env.TLS_KEY_FILE || KEY_PATH, process.env.TLS_CERT_FILE || CERT_PATH);
    listenTunnelHttp();
  } catch (err) {
    console.error("Failed to start HTTPS:", err.message);
    listenHttp();
  }
} else {
  listenHttp();
}
