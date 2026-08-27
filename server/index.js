import cors from "cors";
import dotenv from "dotenv";
import express from "express";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import {
  getAttachment,
  getConversation,
  getFolder,
  getMessage,
  isInbound,
  isLikelyResponse,
  isRecipient,
  listAttachments,
  listFolders,
  listMailboxes,
  markRead,
} from "./graph.js";
import { discoverMailboxes, loadMailboxMessages } from "./discover.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, "..", ".env") });

const app = express();
const PORT = Number(process.env.PORT || 3001);
const VERSION = readVersion();

let tokenCache = { accessToken: null, expiresAt: 0 };

app.use(cors());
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

app.get("/api/health", async (_req, res) => {
  const cfg = envConfig();
  let mailbox = cfg.mailbox || null;
  try {
    const token = await getAccessToken();
    const mailboxes = await discoverMailboxes(token, cfg.mailbox);
    mailbox = mailboxes[0] || null;
    res.json({
      ok: true,
      version: VERSION,
      mailbox,
      mailboxCount: mailboxes.length,
      configured: Boolean(cfg.tenantId && cfg.clientId && cfg.clientSecret),
    });
  } catch {
    res.json({
      ok: true,
      version: VERSION,
      mailbox,
      mailboxCount: mailbox ? 1 : 0,
      configured: Boolean(cfg.tenantId && cfg.clientId && cfg.clientSecret),
    });
  }
});

app.get("/api/mailboxes", async (_req, res) => {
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
    const recipient = String(req.query.user || "").trim();
    let messages = await loadMailboxMessages(token, mailboxes, {
      folder,
      search,
      top: recipient ? 50 : 100,
      recipient,
    });

    if (recipient) {
      messages = messages.filter((message) => isRecipient(message, recipient));
    }

    if (view === "unread") {
      messages = messages.filter((message) => message.isRead === false && isInbound(message, message.mailbox));
    } else if (view === "responses") {
      messages = messages.filter((message) => isLikelyResponse(message, message.mailbox));
    } else if (view === "inbound" || view === "inbox") {
      messages = messages.filter((message) => isInbound(message, message.mailbox));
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
      nextLink: null,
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

app.get("/api/conversations/:conversationId", async (req, res) => {
  try {
    const token = await getAccessToken();
    const mailbox = await requireMailbox(req, res, token);
    if (!mailbox) return;
    const data = await getConversation(token, mailbox, req.params.conversationId);
    res.json({
      value: (data.value || []).map((message) => ({ ...message, mailbox })),
    });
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

const distDir = path.join(__dirname, "..", "dist");
if (fs.existsSync(distDir)) {
  app.use(express.static(distDir));
  app.get("*", (req, res, next) => {
    if (req.path.startsWith("/api")) return next();
    res.sendFile(path.join(distDir, "index.html"));
  });
}

app.listen(PORT, () => {
  console.log(`Correspondance Inbox ${VERSION} listening on http://127.0.0.1:${PORT}`);
});
