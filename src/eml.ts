import { rewriteCidImages, type CidImage } from "./format";

export type ParsedEml = {
  from: string;
  subject: string;
  html: string;
  text: string;
};

function headerValue(headers: string, name: string): string {
  const match = headers.match(new RegExp(`^${name}:\\s*(.*(?:\\r?\\n[ \\t].*)*)`, "im"));
  return match ? match[1].replace(/\r?\n[ \t]/g, " ").trim() : "";
}

function decodeRfc2047(value: string): string {
  return String(value || "").replace(/=\?([^?]+)\?([BQbq])\?([^?]+)\?=/g, (_, charset, enc, text) => {
    try {
      const bytes =
        String(enc).toUpperCase() === "B"
          ? Uint8Array.from(atob(String(text).replace(/\s+/g, "")), (ch) => ch.charCodeAt(0))
          : quotedPrintableBytes(String(text).replace(/_/g, " "));
      return new TextDecoder(String(charset || "utf-8")).decode(bytes);
    } catch {
      return text;
    }
  });
}

function quotedPrintableBytes(value: string): Uint8Array {
  const text = String(value || "").replace(/=\r?\n/g, "");
  const bytes: number[] = [];
  for (let index = 0; index < text.length; index += 1) {
    if (text[index] === "=" && /[0-9A-Fa-f]{2}/.test(text.slice(index + 1, index + 3))) {
      bytes.push(parseInt(text.slice(index + 1, index + 3), 16));
      index += 2;
    } else {
      bytes.push(text.charCodeAt(index) & 0xff);
    }
  }
  return new Uint8Array(bytes);
}

function decodeQuotedPrintable(value: string): string {
  try {
    return new TextDecoder("utf-8").decode(quotedPrintableBytes(value));
  } catch {
    return String(value || "");
  }
}

function decodeBase64Text(value: string): string {
  try {
    const bytes = Uint8Array.from(atob(String(value || "").replace(/\s+/g, "")), (ch) => ch.charCodeAt(0));
    return new TextDecoder("utf-8").decode(bytes);
  } catch {
    return "";
  }
}

function decodePartBody(raw: string, encoding: string): string {
  const enc = String(encoding || "").toLowerCase();
  if (enc.includes("base64")) return decodeBase64Text(raw);
  if (enc.includes("quoted-printable")) return decodeQuotedPrintable(raw);
  return raw;
}

function splitMimeParts(raw: string, boundary: string): string[] {
  if (!boundary) return [raw];
  const token = `--${boundary}`;
  return String(raw || "")
    .split(token)
    .map((part) => part.replace(/^\r?\n/, "").replace(/--\s*$/, ""))
    .filter((part) => part && !/^\s*--/.test(part));
}

type MimeNode = {
  from: string;
  subject: string;
  html: string;
  text: string;
  images: CidImage[];
};

function parseMimeTree(raw: string, depth = 0): MimeNode {
  const empty: MimeNode = { from: "", subject: "", html: "", text: "", images: [] };
  if (depth > 8 || !raw) return empty;
  const splitAt = raw.search(/\r?\n\r?\n/);
  const headers = splitAt >= 0 ? raw.slice(0, splitAt) : raw;
  const body = splitAt >= 0 ? raw.slice(splitAt).replace(/^\r?\n\r?\n/, "") : "";
  const contentType = headerValue(headers, "Content-Type");
  const encoding = headerValue(headers, "Content-Transfer-Encoding");
  const from = decodeRfc2047(headerValue(headers, "From"));
  const subject = decodeRfc2047(headerValue(headers, "Subject"));
  const contentId = headerValue(headers, "Content-ID").replace(/^<|>$/g, "");
  const name =
    (contentType.match(/name="?([^";\r\n]+)"?/i) || headerValue(headers, "Content-Disposition").match(/filename="?([^";\r\n]+)"?/i) || [])[1] ||
    "";
  const boundary = (contentType.match(/boundary="?([^";\r\n]+)"?/i) || [])[1] || "";
  if (/multipart\//i.test(contentType) && boundary) {
    const parts = splitMimeParts(body, boundary).map((part) => parseMimeTree(part, depth + 1));
    return {
      from: from || parts.find((part) => part.from)?.from || "",
      subject: subject || parts.find((part) => part.subject)?.subject || "",
      html: parts.find((part) => part.html)?.html || "",
      text: parts.find((part) => part.text)?.text || "",
      images: parts.flatMap((part) => part.images),
    };
  }
  if (/image\//i.test(contentType) && (contentId || name)) {
    const bytes = encoding.toLowerCase().includes("base64") ? String(body || "").replace(/\s+/g, "") : "";
    return {
      from,
      subject,
      html: "",
      text: "",
      images: bytes ? [{ contentId, name, contentType: contentType.split(";")[0].trim(), contentBytes: bytes }] : [],
    };
  }
  if (/text\/html/i.test(contentType)) {
    return { from, subject, html: decodePartBody(body, encoding), text: "", images: [] };
  }
  if (/text\/plain/i.test(contentType)) {
    return { from, subject, html: "", text: decodePartBody(body, encoding), images: [] };
  }
  return { from, subject, html: "", text: "", images: [] };
}

export function looksLikeEml(text: string): boolean {
  return /^(from:|subject:|mime-version:|return-path:|received:)/im.test(String(text || "").slice(0, 4000));
}

export function parseEmlMessage(raw: string): ParsedEml | null {
  if (!looksLikeEml(raw)) return null;
  const parsed = parseMimeTree(raw);
  const html = parsed.html
    ? rewriteCidImages(parsed.html, parsed.images)
    : parsed.text
      ? `<pre>${escapeHtml(parsed.text)}</pre>`
      : "";
  if (!html.trim() && !parsed.from && !parsed.subject) return null;
  return { from: parsed.from, subject: parsed.subject, html: html || `<p>${escapeHtml(parsed.subject || parsed.from)}</p>` };
}

function escapeHtml(value: string): string {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
