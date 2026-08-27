const GRAPH = "https://graph.microsoft.com/v1.0";

const MESSAGE_LIST_SELECT = [
  "id",
  "receivedDateTime",
  "sentDateTime",
  "subject",
  "bodyPreview",
  "from",
  "replyTo",
  "toRecipients",
  "ccRecipients",
  "bccRecipients",
  "isRead",
  "hasAttachments",
  "importance",
  "conversationId",
  "parentFolderId",
  "flag",
  "webLink",
  "isDraft",
  "categories",
].join(",");

const MESSAGE_DETAIL_SELECT = `${MESSAGE_LIST_SELECT},body,uniqueBody,internetMessageId`;

function encodeMailbox(mailbox) {
  return encodeURIComponent(mailbox);
}

export async function graphFetch(token, path, options = {}) {
  const url = path.startsWith("http") ? path : `${GRAPH}${path}`;
  const res = await fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${token}`,
      ConsistencyLevel: "eventual",
      ...(options.body ? { "Content-Type": "application/json" } : {}),
      ...options.headers,
    },
  });

  if (res.status === 204) {
    return null;
  }

  const text = await res.text();
  let data = null;
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = { raw: text };
    }
  }

  if (!res.ok) {
    const error = new Error(data?.error?.message || `Graph request failed (${res.status})`);
    error.status = res.status;
    error.graph = data?.error || data;
    throw error;
  }

  return data;
}

export async function listMailboxes(token) {
  try {
    return await graphFetch(
      token,
      "/users?$select=id,displayName,mail,userPrincipalName,accountEnabled&$top=100",
    );
  } catch (firstError) {
    try {
      return await graphFetch(
        token,
        "/users?$select=id,displayName,mail,userPrincipalName,accountEnabled&$top=100&$count=true",
      );
    } catch {
      throw firstError;
    }
  }
}

export async function listMailEnabledGroups(token) {
  return graphFetch(
    token,
    "/groups?$select=id,displayName,mail,mailEnabled,groupTypes&$top=100",
  );
}

export async function listVerifiedDomains(token) {
  try {
    return await graphFetch(token, "/organization?$select=verifiedDomains");
  } catch {
    return graphFetch(token, "/domains?$select=id,isDefault,isVerified");
  }
}

export async function listFolders(token, mailbox) {
  return graphFetch(
    token,
    `/users/${encodeMailbox(mailbox)}/mailFolders?$top=50&$select=id,displayName,unreadItemCount,totalItemCount,wellKnownName,parentFolderId`,
  );
}

export async function getFolder(token, mailbox, folderId) {
  const path =
    folderId === "inbox" ||
    folderId === "sentitems" ||
    folderId === "drafts" ||
    folderId === "deleteditems" ||
    folderId === "archive"
      ? `/users/${encodeMailbox(mailbox)}/mailFolders/${folderId}?$select=id,displayName,unreadItemCount,totalItemCount,wellKnownName`
      : `/users/${encodeMailbox(mailbox)}/mailFolders/${encodeURIComponent(folderId)}?$select=id,displayName,unreadItemCount,totalItemCount,wellKnownName`;
  return graphFetch(token, path);
}

export async function listMessages(token, mailbox, { folder = "inbox", search = "", top = 100, recipient = "" } = {}) {
  const base = `/users/${encodeMailbox(mailbox)}`;
  const folderPath = folder && folder !== "all" ? `/mailFolders/${encodeURIComponent(folder)}` : "";
  const recipientTerm = String(recipient || "").trim().replace(/"/g, "");
  const searchTerm = String(search || "").trim().replace(/"/g, "");
  const searchParts = [];
  if (recipientTerm) {
    searchParts.push(`(to:${recipientTerm} OR cc:${recipientTerm} OR bcc:${recipientTerm})`);
  }
  if (searchTerm) searchParts.push(searchTerm);
  const kql = searchParts.join(" AND ");

  if (kql) {
    try {
      const params = new URLSearchParams();
      params.set("$top", String(recipientTerm ? 50 : top));
      params.set("$select", MESSAGE_LIST_SELECT);
      params.set("$search", `"${kql}"`);
      const first = await graphFetch(token, `${base}${folderPath}/messages?${params}`);
      if (!recipientTerm) return first;
      const items = [...(first.value || [])];
      let nextLink = first["@odata.nextLink"];
      while (nextLink && items.length < 400) {
        const page = await graphFetch(token, nextLink);
        items.push(...(page.value || []));
        nextLink = page["@odata.nextLink"];
      }
      return { value: items };
    } catch (err) {
      if (!recipientTerm) throw err;
    }
  }

  const params = new URLSearchParams();
  params.set("$top", String(top));
  params.set("$select", MESSAGE_LIST_SELECT);
  params.set("$filter", "isDraft eq false");
  params.set("$orderby", "receivedDateTime desc");

  try {
    return await graphFetch(token, `${base}${folderPath}/messages?${params}`);
  } catch {
    const fallback = new URLSearchParams();
    fallback.set("$top", String(top));
    fallback.set("$select", MESSAGE_LIST_SELECT);
    fallback.set("$orderby", "receivedDateTime desc");
    return graphFetch(token, `${base}${folderPath}/messages?${fallback}`);
  }
}

export function recipientAddresses(message) {
  const lists = [message.toRecipients, message.ccRecipients, message.bccRecipients];
  const addresses = [];
  for (const list of lists) {
    for (const recipient of list || []) {
      const address = (recipient.emailAddress?.address || "").trim().toLowerCase();
      if (address) addresses.push(address);
    }
  }
  return addresses;
}

export function isRecipient(message, email) {
  const wanted = String(email || "").trim().toLowerCase();
  if (!wanted) return false;
  return recipientAddresses(message).includes(wanted);
}

export async function getMessage(token, mailbox, messageId) {
  return graphFetch(
    token,
    `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}?$select=${MESSAGE_DETAIL_SELECT}`,
  );
}

export async function getConversation(token, mailbox, conversationId) {
  const escaped = conversationId.replace(/'/g, "''");
  const params = new URLSearchParams();
  params.set("$select", MESSAGE_DETAIL_SELECT);
  params.set("$filter", `conversationId eq '${escaped}'`);
  params.set("$orderby", "receivedDateTime asc");
  params.set("$top", "40");
  return graphFetch(token, `/users/${encodeMailbox(mailbox)}/messages?${params}`);
}

export async function markRead(token, mailbox, messageId, isRead = true) {
  return graphFetch(
    token,
    `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}`,
    {
      method: "PATCH",
      body: JSON.stringify({ isRead }),
    },
  );
}

export async function listAttachments(token, mailbox, messageId) {
  return graphFetch(
    token,
    `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}/attachments?$select=id,name,contentType,size,isInline`,
  );
}

export async function getAttachment(token, mailbox, messageId, attachmentId) {
  return graphFetch(
    token,
    `/users/${encodeMailbox(mailbox)}/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`,
  );
}

export function isInbound(message, mailbox) {
  if (message.isDraft) return false;
  const from = (message.from?.emailAddress?.address || "").toLowerCase();
  const box = (mailbox || "").toLowerCase();
  if (from && box && from === box) return false;
  return true;
}

export function isLikelyResponse(message, mailbox) {
  if (!isInbound(message, mailbox)) return false;
  const subject = message.subject || "";
  return /^\s*(re|fw|fwd)\s*:/i.test(subject);
}
