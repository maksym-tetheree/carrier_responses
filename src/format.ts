import type { Recipient } from "./types";

export function displayName(recipient?: Recipient | null): string {
  return recipient?.emailAddress?.name || recipient?.emailAddress?.address || "Unknown sender";
}

export function addressOf(recipient?: Recipient | null): string {
  return recipient?.emailAddress?.address || "";
}

export function recipientAddresses(message?: {
  toRecipients?: Recipient[];
  ccRecipients?: Recipient[];
  bccRecipients?: Recipient[];
} | null): string[] {
  const lists = [message?.toRecipients, message?.ccRecipients, message?.bccRecipients];
  const seen = new Set<string>();
  const addresses: string[] = [];
  for (const list of lists) {
    for (const recipient of list || []) {
      const address = addressOf(recipient).trim();
      if (!address) continue;
      const key = address.toLowerCase();
      if (seen.has(key)) continue;
      seen.add(key);
      addresses.push(address);
    }
  }
  return addresses;
}

export function isRecipient(message: Parameters<typeof recipientAddresses>[0], email: string): boolean {
  const wanted = email.trim().toLowerCase();
  if (!wanted) return false;
  return recipientAddresses(message).some((address) => address.toLowerCase() === wanted);
}

export type ReplyToUser = {
  address: string;
  label: string;
};

export function uniqueReplyToUsers(messages: { replyTo?: Recipient[] }[]): ReplyToUser[] {
  const users = new Map<string, ReplyToUser>();
  for (const message of messages) {
    for (const recipient of message.replyTo || []) {
      const address = addressOf(recipient).trim();
      if (!address) continue;
      const key = address.toLowerCase();
      if (users.has(key)) continue;
      const name = recipient.emailAddress?.name?.trim();
      users.set(key, {
        address,
        label: name && name.toLowerCase() !== key ? `${name} <${address}>` : address,
      });
    }
  }
  return [...users.values()].sort((a, b) => a.address.localeCompare(b.address));
}

export function initials(name: string): string {
  const parts = name.trim().split(/\s+/).filter(Boolean);
  if (!parts.length) return "?";
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return `${parts[0][0]}${parts[parts.length - 1][0]}`.toUpperCase();
}

export function formatRecipients(recipients?: Recipient[]): string {
  if (!recipients?.length) return "";
  return recipients.map((recipient) => displayName(recipient)).join(", ");
}

export function formatClock(iso?: string): string {
  if (!iso) return "";
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return "";
  return new Intl.DateTimeFormat(undefined, {
    hour: "numeric",
    minute: "2-digit",
  }).format(date);
}

export function formatListDate(iso?: string): string {
  if (!iso) return "";
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return "";
  const now = new Date();
  const sameDay =
    date.getFullYear() === now.getFullYear() &&
    date.getMonth() === now.getMonth() &&
    date.getDate() === now.getDate();
  if (sameDay) return formatClock(iso);
  const yesterday = new Date(now);
  yesterday.setDate(now.getDate() - 1);
  if (
    date.getFullYear() === yesterday.getFullYear() &&
    date.getMonth() === yesterday.getMonth() &&
    date.getDate() === yesterday.getDate()
  ) {
    return "Yesterday";
  }
  if (date.getFullYear() === now.getFullYear()) {
    return new Intl.DateTimeFormat(undefined, { month: "short", day: "numeric" }).format(date);
  }
  return new Intl.DateTimeFormat(undefined, {
    month: "short",
    day: "numeric",
    year: "numeric",
  }).format(date);
}

export function formatFullDate(iso?: string): string {
  if (!iso) return "";
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return "";
  return new Intl.DateTimeFormat(undefined, {
    weekday: "short",
    month: "short",
    day: "numeric",
    year: "numeric",
    hour: "numeric",
    minute: "2-digit",
  }).format(date);
}

export function senderColor(name: string): string {
  let hash = 0;
  for (const char of name) hash = (hash * 31 + char.charCodeAt(0)) | 0;
  const hues = [204, 168, 28, 352, 152, 262, 18];
  const hue = hues[Math.abs(hash) % hues.length];
  return `hsl(${hue} 32% 36%)`;
}

