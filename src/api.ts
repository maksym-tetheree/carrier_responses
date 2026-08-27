import type { GraphFolder, GraphMessage, HealthResponse, MailboxOption } from "./types";

function mailboxHeaders(mailbox: string): HeadersInit {
  return mailbox ? { "x-mailbox": mailbox } : {};
}

async function parseError(res: Response): Promise<string> {
  try {
    const data = await res.json();
    return data.error || data.details?.message || res.statusText;
  } catch {
    return res.statusText;
  }
}

async function request<T>(path: string, mailbox = "", init?: RequestInit): Promise<T> {
  const res = await fetch(path, {
    ...init,
    headers: {
      ...mailboxHeaders(mailbox),
      ...(init?.body ? { "Content-Type": "application/json" } : {}),
      ...init?.headers,
    },
  });
  if (!res.ok) {
    throw new Error(await parseError(res));
  }
  return res.json() as Promise<T>;
}

export function getHealth() {
  return request<HealthResponse>("/api/health");
}

export function getMailboxes() {
  return request<{ value: MailboxOption[] }>("/api/mailboxes");
}

export function getFolders(mailbox: string) {
  return request<{ value: GraphFolder[] }>("/api/folders", mailbox);
}

export function getMessages(view: string, query = "", user = "") {
  const params = new URLSearchParams({ view });
  if (query.trim()) params.set("q", query.trim());
  if (user.trim()) params.set("user", user.trim());
  if (view === "sent") params.set("folder", "sentitems");
  else params.set("folder", "inbox");
  return request<{ value: GraphMessage[]; folder: GraphFolder | null; mailboxes?: string[] }>(
    `/api/messages?${params}`,
  );
}

export function getMessage(mailbox: string, id: string) {
  return request<GraphMessage>(`/api/messages/${encodeURIComponent(id)}`, mailbox);
}

export function getConversation(mailbox: string, conversationId: string) {
  return request<{ value: GraphMessage[] }>(
    `/api/conversations/${encodeURIComponent(conversationId)}`,
    mailbox,
  );
}

export type AttachmentMeta = {
  id: string;
  name?: string;
  contentType?: string;
  size?: number;
  isInline?: boolean;
};

export function getAttachments(mailbox: string, messageId: string) {
  return request<{ value: AttachmentMeta[] }>(
    `/api/messages/${encodeURIComponent(messageId)}/attachments`,
    mailbox,
  );
}

export function attachmentUrl(mailbox: string, messageId: string, attachmentId: string) {
  return `/api/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}?mailbox=${encodeURIComponent(mailbox)}`;
}

export function markRead(mailbox: string, id: string, isRead = true) {
  return request<{ ok: boolean }>(`/api/messages/${encodeURIComponent(id)}/read`, mailbox, {
    method: "PATCH",
    body: JSON.stringify({ isRead }),
  });
}
