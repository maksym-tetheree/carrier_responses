import type { GraphMessage, ItemBody, Recipient } from "./types";

export function displayName(recipient?: Recipient | null): string {
  return recipient?.emailAddress?.name || recipient?.emailAddress?.address || "Unknown sender";
}

export function addressOf(recipient?: Recipient | null): string {
  return recipient?.emailAddress?.address || "";
}

export function messageTime(message?: { receivedDateTime?: string; sentDateTime?: string } | null): number {
  return Date.parse(message?.receivedDateTime || message?.sentDateTime || "") || 0;
}

export function sortOldestFirst<T extends { receivedDateTime?: string; sentDateTime?: string }>(messages: T[]): T[] {
  return [...messages].sort((a, b) => messageTime(a) - messageTime(b));
}

export function sortNewestFirst<T extends { receivedDateTime?: string; sentDateTime?: string }>(messages: T[]): T[] {
  return [...messages].sort((a, b) => messageTime(b) - messageTime(a));
}

export function bodyTextLength(body?: ItemBody | null): number {
  if (!body?.content) return 0;
  return body.content
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/\s+/g, " ")
    .trim().length;
}

export function richestBody(item: Pick<GraphMessage, "body" | "uniqueBody" | "bodyPreview">, preferFull = false): ItemBody | undefined {
  const full = bodyTextLength(item.body);
  const unique = bodyTextLength(item.uniqueBody);
  if (preferFull) {
    if (full) return item.body;
    if (unique) return item.uniqueBody;
  } else {
    if (unique) return item.uniqueBody;
    if (full) return item.body;
  }
  const preview = item.bodyPreview?.trim();
  if (preview) return { contentType: "text", content: preview };
  return undefined;
}

export function isFromMailbox(
  message: { from?: Recipient; sender?: Recipient } | null | undefined,
  mailbox: string,
): boolean {
  const from = (addressOf(message?.from) || addressOf(message?.sender)).trim().toLowerCase();
  const box = mailbox.trim().toLowerCase();
  return Boolean(from && box && from === box);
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

export function uniqueComposeRecipients(
  messages: Array<{
    from?: Recipient;
    sender?: Recipient;
    toRecipients?: Recipient[];
    ccRecipients?: Recipient[];
  }>,
  mailbox = "",
): { to: string[]; cc: string[] } {
  const box = mailbox.trim().toLowerCase();
  const toSeen = new Set<string>();
  const ccSeen = new Set<string>();
  const to: string[] = [];
  const cc: string[] = [];
  const add = (recipient: Recipient | null | undefined, target: string[], seen: Set<string>) => {
    const address = addressOf(recipient).trim();
    if (!address || !address.includes("@")) return;
    const key = address.toLowerCase();
    if ((box && key === box) || toSeen.has(key) || ccSeen.has(key)) return;
    seen.add(key);
    target.push(address);
  };
  for (const message of messages || []) {
    add(message.from || message.sender, to, toSeen);
    for (const recipient of message.toRecipients || []) add(recipient, to, toSeen);
  }
  for (const message of messages || []) {
    for (const recipient of message.ccRecipients || []) add(recipient, cc, ccSeen);
  }
  return { to, cc };
}

export function formatRecipientAddresses(recipients?: Recipient[] | null): string {
  return (recipients || [])
    .map((recipient) => addressOf(recipient).trim())
    .filter(Boolean)
    .join(", ");
}

export function recipientsFromText(value: string): Recipient[] {
  return parseEmailList(value).map((address) => ({ emailAddress: { address } }));
}

function normalizeEmailToken(part: string): string {
  const trimmed = part.trim();
  if (!trimmed) return "";
  const angle = trimmed.match(/<([^<>@\s]+@[^<>]+)>/);
  const candidate = (angle ? angle[1] : trimmed.replace(/^<|>$/g, "")).trim().toLowerCase();
  return candidate.includes("@") ? candidate : "";
}

export function parseEmailList(value: string | string[] | null | undefined): string[] {
  const raw = Array.isArray(value) ? value.join(",") : String(value || "");
  const seen = new Set<string>();
  const emails: string[] = [];
  const push = (token: string) => {
    const email = normalizeEmailToken(token);
    if (!email || seen.has(email)) return;
    seen.add(email);
    emails.push(email);
  };
  const segments = raw.split(/[,;]+/).map((part) => part.trim()).filter(Boolean);
  if (segments.length) {
    for (const segment of segments) push(segment);
  }
  if (!emails.length) {
    for (const part of raw.split(/[\s]+/)) push(part);
  }
  return emails;
}

export function replyAllRecipients(
  message?: {
    from?: Recipient;
    sender?: Recipient;
    toRecipients?: Recipient[];
    ccRecipients?: Recipient[];
  } | null,
  mailbox = "",
): { to: Recipient[]; cc: Recipient[] } {
  const box = mailbox.trim().toLowerCase();
  const seen = new Set<string>();
  const to: Recipient[] = [];
  const cc: Recipient[] = [];
  const add = (recipient: Recipient | null | undefined, target: Recipient[]) => {
    const address = addressOf(recipient).trim();
    if (!address) return;
    const key = address.toLowerCase();
    if ((box && key === box) || seen.has(key)) return;
    seen.add(key);
    if (recipient) target.push(recipient);
  };
  add(message?.from || message?.sender, to);
  for (const recipient of message?.toRecipients || []) add(recipient, to);
  for (const recipient of message?.ccRecipients || []) add(recipient, cc);
  return { to, cc };
}

export function involvedAddresses(message?: {
  from?: Recipient;
  sender?: Recipient;
  replyTo?: Recipient[];
  toRecipients?: Recipient[];
  ccRecipients?: Recipient[];
  bccRecipients?: Recipient[];
} | null): string[] {
  const seen = new Set<string>();
  const addresses: string[] = [];
  const add = (recipient?: Recipient | null) => {
    const address = addressOf(recipient).trim();
    if (!address) return;
    const key = address.toLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    addresses.push(address);
  };
  add(message?.from);
  add(message?.sender);
  for (const list of [message?.replyTo, message?.toRecipients, message?.ccRecipients, message?.bccRecipients]) {
    for (const recipient of list || []) add(recipient);
  }
  return addresses;
}

export function messageInvolvesUser(
  message: Parameters<typeof involvedAddresses>[0],
  emails: string | string[],
): boolean {
  const wanted = new Set(parseEmailList(emails));
  if (!wanted.size) return false;
  return involvedAddresses(message).some((address) => wanted.has(address.toLowerCase()));
}

export function isRecipient(message: Parameters<typeof involvedAddresses>[0], email: string): boolean {
  return messageInvolvesUser(message, email);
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

export function formatRecipient(recipient?: Recipient | null): string {
  const address = addressOf(recipient).trim();
  const name = recipient?.emailAddress?.name?.trim() || "";
  if (name && address && name.toLowerCase() !== address.toLowerCase()) {
    return `${name} <${address}>`;
  }
  return address || name;
}

export function formatRecipients(recipients?: Recipient[]): string {
  if (!recipients?.length) return "";
  return recipients.map((recipient) => formatRecipient(recipient)).filter(Boolean).join(", ");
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

export type CidImage = {
  contentId?: string;
  name?: string;
  contentType?: string;
  contentBytes?: string;
};

const PLACEHOLDER_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" width="48" height="36" viewBox="0 0 48 36" role="img" aria-label="Image">' +
  '<rect x="0.75" y="0.75" width="46.5" height="34.5" rx="6" fill="#e8f1f8" stroke="#d4cfc4"/>' +
  '<rect x="12" y="9" width="24" height="18" rx="2.5" fill="none" stroke="#66707a" stroke-width="1.5"/>' +
  '<circle cx="18.5" cy="15" r="2.2" fill="#8a939c"/>' +
  '<path d="M14 24.5l6.5-7 5 5 3.5-2.5 5 4.5v2.5H14z" fill="#9aa3ab"/>' +
  "</svg>";

export const IMAGE_PLACEHOLDER = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(PLACEHOLDER_SVG)}`;

function normalizeCidKey(value: string): string {
  return value.trim().replace(/^<|>$/g, "").replace(/^cid:/i, "").trim().toLowerCase();
}

function cidKeysFor(image: CidImage): string[] {
  const keys = new Set<string>();
  const add = (raw?: string) => {
    if (!raw) return;
    const key = normalizeCidKey(raw);
    if (key) keys.add(key);
    try {
      const decoded = normalizeCidKey(decodeURIComponent(raw));
      if (decoded) keys.add(decoded);
    } catch {
      /* ignore */
    }
  };
  add(image.contentId);
  add(image.name);
  return [...keys];
}

export function attachmentToDataUrl(image: CidImage): string | undefined {
  const bytes = image.contentBytes?.replace(/\s+/g, "");
  if (!bytes) return undefined;
  const mime = (image.contentType || "image/png").split(";")[0].trim() || "image/png";
  return `data:${mime};base64,${bytes}`;
}

export function rewriteCidImages(html: string, images: CidImage[]): string {
  if (!html || !/cid:/i.test(html) || !images.length) return html;
  const byCid = new Map<string, string>();
  for (const image of images) {
    const dataUrl = attachmentToDataUrl(image);
    if (!dataUrl) continue;
    for (const key of cidKeysFor(image)) byCid.set(key, dataUrl);
  }
  if (!byCid.size) return html;

  const resolve = (raw: string): string | undefined => {
    const key = normalizeCidKey(raw.replace(/&quot;$/i, ""));
    if (byCid.has(key)) return byCid.get(key);
    try {
      const decoded = normalizeCidKey(decodeURIComponent(raw));
      if (byCid.has(decoded)) return byCid.get(decoded);
    } catch {
      /* ignore */
    }
    return undefined;
  };

  let out = html.replace(
    /(\s(?:src|href|background)\s*=\s*)(["']?)cid:([^"'>\s]+)\2/gi,
    (full, prefix: string, quote: string, cid: string) => {
      const url = resolve(cid);
      if (!url) return full;
      const q = quote || '"';
      return `${prefix}${q}${url}${q}`;
    },
  );
  out = out.replace(/url\(\s*(['"]?)cid:([^"')]+)\1\s*\)/gi, (full, quote: string, cid: string) => {
    const url = resolve(cid);
    if (!url) return full;
    const q = quote || '"';
    return `url(${q}${url}${q})`;
  });
  return out;
}

function readHtmlAttr(tag: string, name: string): string | undefined {
  const match = tag.match(new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`, "i"));
  return match ? match[1] ?? match[2] ?? match[3] : undefined;
}

function isTrackingPixel(tag: string): boolean {
  const width = Number.parseInt(readHtmlAttr(tag, "width") || "", 10);
  const height = Number.parseInt(readHtmlAttr(tag, "height") || "", 10);
  if (width > 0 && height > 0 && width <= 2 && height <= 2) return true;
  const style = readHtmlAttr(tag, "style") || "";
  return /width\s*:\s*[012](\.0+)?px/i.test(style) && /height\s*:\s*[012](\.0+)?px/i.test(style);
}

function hideImgTag(tag: string): string {
  if (/\bstyle\s*=/i.test(tag)) {
    return tag.replace(/\bstyle\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/i, (_full, double, single, bare) => {
      const current = double ?? single ?? bare ?? "";
      return `style="${current};display:none!important"`;
    });
  }
  return tag.replace(/^<img\b/i, '<img style="display:none!important"');
}

function setImgSrc(tag: string, src: string, placeholder: boolean): string {
  let next = /\bsrc\s*=/i.test(tag)
    ? tag.replace(/\bsrc\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/i, `src="${src}"`)
    : tag.replace(/^<img\b/i, `<img src="${src}"`);
  if (placeholder && !/\bdata-cr-placeholder\s*=/i.test(next)) {
    next = next.replace(/^<img\b/i, '<img data-cr-placeholder="1"');
  }
  return next;
}

function srcNeedsPlaceholder(src: string | undefined): boolean {
  if (src == null) return true;
  const value = src.trim();
  if (!value || value === "#" || /^about:/i.test(value)) return true;
  if (/^cid:/i.test(value)) return true;
  return false;
}

export function replaceUnresolvedImages(html: string): string {
  if (!html || !/<img\b/i.test(html)) return html;
  return html.replace(/<img\b[^>]*>/gi, (tag) => {
    if (/\bdata-cr-placeholder\s*=/i.test(tag)) return tag;
    if (isTrackingPixel(tag)) return hideImgTag(tag);
    const src = readHtmlAttr(tag, "src");
    if (!srcNeedsPlaceholder(src)) return tag;
    return setImgSrc(tag, IMAGE_PLACEHOLDER, true);
  });
}

function escapeHtml(value: string): string {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function signatureFromText(text: string): { html: string; text: string } {
  const body = String(text || "").replace(/\u00a0/g, " ").replace(/[ \t]+\n/g, "\n").trim();
  if (!body) return { html: "", text: "" };
  const dash = body.search(/\n--[ \t]*\n/);
  if (dash >= 0) {
    const extracted = body.slice(dash).trim();
    if (extracted.length >= 4) {
      return { html: `<div>${escapeHtml(extracted).replace(/\n/g, "<br>")}</div>`, text: extracted };
    }
  }
  const closing = body.search(
    /\n(?:best regards|kind regards|warm regards|regards|sincerely|thank you|thanks|best wishes|cordially)\b[^\n]*\n/i,
  );
  if (closing >= 0) {
    const extracted = body.slice(closing).trim();
    if (extracted.length >= 8 && extracted.length <= 2500) {
      return { html: `<div>${escapeHtml(extracted).replace(/\n/g, "<br>")}</div>`, text: extracted };
    }
  }
  return { html: "", text: "" };
}

/** Drop the Outlook From/Sent/To/Subject quote header Graph inserts on reply. */
export function stripOutlookReplyHeaders(html: string): string {
  const raw = String(html || "");
  if (!raw) return raw;
  if (typeof DOMParser !== "undefined") {
    try {
      const doc = new DOMParser().parseFromString(raw, "text/html");
      doc.querySelectorAll("#divRplyFwdMsg, [id*='RplyFwd']").forEach((node) => node.remove());
      for (const node of Array.from(doc.querySelectorAll("div, p, font, span"))) {
        const text = (node.textContent || "").replace(/\u00a0/g, " ").trim();
        if (/^From:\s+/i.test(text) && /Subject:\s+/i.test(text) && text.length < 800) {
          node.remove();
        }
      }
      const htmlOut = doc.body?.innerHTML || raw;
      return htmlOut.replace(
        /(?:<br\s*\/?>|\n)*From:\s*[^<\n]+(?:<br\s*\/?>|\n)(?:Sent:\s*[^<\n]+(?:<br\s*\/?>|\n))?(?:To:\s*[^<\n]+(?:<br\s*\/?>|\n))?(?:Cc:\s*[^<\n]+(?:<br\s*\/?>|\n))?(?:Subject:\s*[^<\n]+(?:<br\s*\/?>|\n)?)/i,
        "",
      );
    } catch {
      /* fall through */
    }
  }
  return raw.replace(
    /(?:^|\n)From:\s*[^\n]+\n(?:Sent:\s*[^\n]+\n)?(?:To:\s*[^\n]+\n)?(?:Cc:\s*[^\n]+\n)?(?:Subject:\s*[^\n]+\n?)/i,
    "\n",
  );
}

const NOTICE_TAIL_RE =
  /attached to this email are|claim number\s*:\s*10\d{5,6}|thread\s*id\s*:\s*\d+/i;

function isTinyImage(img: Element): boolean {
  const width = Number.parseInt(img.getAttribute("width") || "", 10);
  const height = Number.parseInt(img.getAttribute("height") || "", 10);
  if (width > 0 && height > 0 && width <= 2 && height <= 2) return true;
  const src = img.getAttribute("src") || "";
  return /^cid:$/i.test(src);
}

function collectSiblingsAfter(node: Node | null): string {
  if (!node) return "";
  const wrap = node.ownerDocument?.createElement("div");
  if (!wrap) return "";
  let sibling: ChildNode | null = node.nextSibling;
  while (sibling) {
    wrap.appendChild(sibling.cloneNode(true));
    sibling = sibling.nextSibling;
  }
  return wrap.innerHTML.trim();
}

function extractNoticeTail(doc: Document): { html: string; text: string } {
  const blocks = Array.from(doc.querySelectorAll("p, div, td, li, span"));
  let notice: Element | null = null;
  for (const block of blocks) {
    if (NOTICE_TAIL_RE.test(block.textContent || "")) notice = block;
  }
  if (!notice) return { html: "", text: "" };
  let html = collectSiblingsAfter(notice);
  if (!html) {
    let parent: Node | null = notice.parentElement;
    while (parent && parent !== doc.body && !(parent as Element).nextSibling) {
      parent = parent.parentElement;
    }
    html = collectSiblingsAfter(parent);
  }
  const text = html
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (html && (text || /<img\b/i.test(html))) return { html, text: text || " " };
  return { html: "", text: "" };
}

function extractBrandingImages(doc: Document): { html: string; text: string } {
  const images = Array.from(doc.querySelectorAll("img")).filter((img) => !isTinyImage(img) && img.getAttribute("src"));
  if (!images.length) return { html: "", text: "" };
  const wrap = doc.createElement("div");
  const seen = new Set<string>();
  for (const img of images) {
    const src = img.getAttribute("src") || "";
    if (seen.has(src)) continue;
    seen.add(src);
    wrap.appendChild(img.cloneNode(true));
  }
  return { html: wrap.innerHTML, text: " " };
}

/** Sign-off / branding from the original outbound, for Reply All. */
export function extractEmailSignature(html: string): { html: string; text: string } {
  const raw = String(html || "").trim();
  if (!raw) return { html: "", text: "" };
  if (typeof DOMParser !== "undefined") {
    try {
      const doc = new DOMParser().parseFromString(raw, "text/html");
      const node = doc.querySelector(
        "#Signature, #signature, [id*='Signature' i], [class*='Signature' i], [id*='signature' i]",
      );
      const nodeText = node?.textContent?.replace(/\u00a0/g, " ").replace(/\s+\n/g, "\n").trim() || "";
      if (node && (nodeText || node.querySelector("img"))) {
        return { html: node.outerHTML, text: nodeText || " " };
      }
      const rules = doc.querySelectorAll("hr");
      const lastRule = rules[rules.length - 1];
      if (lastRule) {
        const wrap = doc.createElement("div");
        let sibling: ChildNode | null = lastRule.nextSibling;
        while (sibling) {
          wrap.appendChild(sibling.cloneNode(true));
          sibling = sibling.nextSibling;
        }
        const afterText = (wrap.textContent || "").replace(/\u00a0/g, " ").trim();
        if (afterText.length >= 8 && afterText.length <= 2500) {
          return { html: wrap.innerHTML.trim(), text: afterText };
        }
      }
      const tail = extractNoticeTail(doc);
      const branding = extractBrandingImages(doc);
      if (tail.html || branding.html) {
        const htmlOut = `${branding.html}${tail.html}`;
        return { html: htmlOut, text: tail.text || branding.text };
      }
      const tables = Array.from(doc.querySelectorAll("table")).reverse();
      for (const table of tables) {
        const tableText = (table.textContent || "").replace(/\u00a0/g, " ").replace(/\s+\n/g, "\n").trim();
        if (
          tableText.length >= 10 &&
          tableText.length <= 800 &&
          (/@/.test(tableText) || /\d{3}[\s.-]?\d{3}/.test(tableText))
        ) {
          return { html: table.outerHTML, text: tableText };
        }
      }
      const bodyText = (doc.body?.innerText || "").replace(/\u00a0/g, " ");
      const fromText = signatureFromText(bodyText);
      if (fromText.text) return fromText;
    } catch {
      /* fall through */
    }
  }
  return signatureFromText(
    raw
      .replace(/<script[\s\S]*?<\/script>/gi, " ")
      .replace(/<style[\s\S]*?<\/style>/gi, " ")
      .replace(/<(br|p|div|tr|li|h[1-6])\b[^>]*>/gi, "\n")
      .replace(/<[^>]+>/g, " ")
      .replace(/&nbsp;/gi, " "),
  );
}

export function bindImageFallbacks(root: Document | ParentNode | null | undefined): void {
  if (!root) return;
  const images = root instanceof Document
    ? Array.from(root.images)
    : Array.from((root as Element).querySelectorAll("img"));
  for (const img of images) {
    if (img.getAttribute("data-cr-placeholder") === "1") continue;
    if (img.getAttribute("data-cr-bound") === "1") continue;
    img.setAttribute("data-cr-bound", "1");
    const swap = () => {
      if (img.getAttribute("data-cr-placeholder") === "1") return;
      img.setAttribute("data-cr-placeholder", "1");
      img.src = IMAGE_PLACEHOLDER;
    };
    img.addEventListener("error", swap);
    if (img.complete && img.naturalWidth === 0 && img.getAttribute("src")) swap();
  }
}

