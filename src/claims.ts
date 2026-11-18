import type { GraphMessage } from "./types";

const CLAIM_NUMBER_RE = /(?<!\d)10\d{5,6}(?!\d)/g;
const LABELED_CLAIM_TOKEN_RE = /(?<!\d)(?:10\d{5,6}|\d{7,8})(?!\d)/g;
const LABELED_LIST_RE = /(?<!carrier\s)claim\s+numbers?\s*[:#]?\s*([\d\s,;|/]+)/gi;
const CLAIM_PROSE_RE = /(?<!carrier\s)\bclaims?\s*(?:numbers?|no\.?|#)?\s*[:#]?\s*(10\d{5,6})(?!\d)/gi;
const COMMA_CLAIM_LIST_RE = /(?<!\d)10\d{5,6}(?:\s*,\s*10\d{5,6})+(?!\d)/g;
const THREAD_ID_RE = /thread\s*id\s*[:#-]?\s*\d+/gi;
const CASE_NUMBER_RE = /\bcase(?:\s*(?:numbers?|no\.?))?\s*[:#-]?\s*#?\s*\d+\b/gi;
const CARRIER_CLAIM_NUMBER_RE = /\bcarrier\s+claim\s+numbers?\s*[:#-]?\s*#?\s*[\d-]+\b/gi;
const NON_CLAIM_LABEL_RE = /\b(?:pro|tracking|trk|invoice|inv|model|bol|ref(?:erence)?)[\s#:.-]*\d+(?:\s+\d+)*/gi;
const LONG_DIGIT_RE = /\b\d{9,}\b/g;

function fromAddress(message: GraphMessage | null | undefined): string {
  return String(
    message?.from?.emailAddress?.address || message?.sender?.emailAddress?.address || "",
  )
    .trim()
    .toLowerCase();
}

function messageTime(message: GraphMessage | null | undefined): number {
  return Date.parse(message?.sentDateTime || message?.receivedDateTime || "") || 0;
}

export function htmlToText(html: string): string {
  return String(html || "")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<(br|p|div|tr|li|h[1-6]|blockquote)\b[^>]*>/gi, "\n")
    .replace(/<\/(p|div|tr|li|h[1-6]|blockquote)>/gi, "\n")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&#(\d+);/g, (_, code) => String.fromCharCode(Number(code)))
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&[a-z]+;/gi, " ")
    .replace(/\u00a0/g, " ")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{2,}/g, "\n")
    .replace(/[ \t]{2,}/g, " ")
    .trim();
}

function maskThreadIds(text: string): string {
  return String(text || "")
    .replace(THREAD_ID_RE, " ")
    .replace(CASE_NUMBER_RE, " ")
    .replace(CARRIER_CLAIM_NUMBER_RE, " ")
    .replace(NON_CLAIM_LABEL_RE, " ")
    .replace(LONG_DIGIT_RE, " ");
}

export function isClaimNumber(value: string): boolean {
  return /^10\d{5,6}$/.test(String(value || ""));
}

function addClaim(claims: string[], seen: Set<string>, value: string) {
  const number = String(value || "").trim();
  if (!isClaimNumber(number) || seen.has(number)) return;
  seen.add(number);
  claims.push(number);
}

export function extractClaimNumbersFromText(text: string, options?: { labeledOnly?: boolean }): string[] {
  const source = maskThreadIds(text);
  const claims: string[] = [];
  const seen = new Set<string>();

  COMMA_CLAIM_LIST_RE.lastIndex = 0;
  let grouped = COMMA_CLAIM_LIST_RE.exec(source);
  while (grouped) {
    for (const number of grouped[0].match(/10\d{5,6}/g) || []) addClaim(claims, seen, number);
    grouped = COMMA_CLAIM_LIST_RE.exec(source);
  }

  LABELED_LIST_RE.lastIndex = 0;
  let labeled = LABELED_LIST_RE.exec(source);
  while (labeled) {
    LABELED_CLAIM_TOKEN_RE.lastIndex = 0;
    for (const number of labeled[1].match(LABELED_CLAIM_TOKEN_RE) || []) addClaim(claims, seen, number);
    labeled = LABELED_LIST_RE.exec(source);
  }

  CLAIM_PROSE_RE.lastIndex = 0;
  let prose = CLAIM_PROSE_RE.exec(source);
  while (prose) {
    addClaim(claims, seen, prose[1]);
    prose = CLAIM_PROSE_RE.exec(source);
  }

  if (!options?.labeledOnly) {
    CLAIM_NUMBER_RE.lastIndex = 0;
    let loose = CLAIM_NUMBER_RE.exec(source);
    while (loose) {
      addClaim(claims, seen, loose[0]);
      loose = CLAIM_NUMBER_RE.exec(source);
    }
  }

  return claims;
}

export function originalBodyHtml(message: GraphMessage | null | undefined): string {
  return [message?.body?.content, message?.uniqueBody?.content, message?.bodyPreview]
    .map((part) => String(part || "").trim())
    .filter(Boolean)
    .join("\n");
}

export function pickOriginalOutbound(messages: GraphMessage[], mailbox: string): GraphMessage | null {
  const box = String(mailbox || "").trim().toLowerCase();
  const outbound = (messages || []).filter((message) => fromAddress(message) === box);
  if (!outbound.length) return null;
  return [...outbound].sort((a, b) => {
    const time = messageTime(a) - messageTime(b);
    if (time) return time;
    return extractClaimNumbers(b).length - extractClaimNumbers(a).length;
  })[0];
}

export function extractClaimNumbers(message: GraphMessage | null | undefined): string[] {
  if (!message) return [];
  const bodyText = htmlToText(originalBodyHtml(message));
  return extractClaimNumbersFromText(`${message.subject || ""}\n${bodyText}`);
}

export function extractClaimNumbersFromThread(messages: GraphMessage[], mailbox: string): string[] {
  const original = pickOriginalOutbound(messages, mailbox);
  if (original) return extractClaimNumbers(original);
  const claims: string[] = [];
  const seen = new Set<string>();
  for (const message of messages || []) {
    for (const number of extractClaimNumbersFromText(message.subject || "", { labeledOnly: true })) {
      addClaim(claims, seen, number);
    }
  }
  return claims;
}
