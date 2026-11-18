export const CONDATA_LOGO_URL =
  "https://files-accl.zohoexternal.com/public/workdrive-external/download/kyodl083c96305d5c4960a2fd74ec7b084522?x-cli-msg=%7B%22linkId%22%3A%222naFHQshVuG-SP09K%22%7D";

function escapeHtml(value: string): string {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/** Same split as Creator `userSignature.toList("<br>")` after newlines become `<br>`. */
export function parseCrmSignatureLines(raw: string): {
  name: string;
  title: string;
  office: string;
  mobile: string;
} {
  const withBreaks = String(raw || "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .replace(/\n/g, "<br>");
  const lines = withBreaks.split(/<br\s*\/?>/i).map((line) => line.trim());
  const name = lines[0] || "";
  const title = lines[1] || "";
  const phoneLine = lines[2] || "";
  let office = "";
  let mobile = "";
  if (phoneLine.includes("|")) {
    const phoneParts = phoneLine.split("|");
    office = String(phoneParts[0] || "")
      .replace(/o:/gi, "")
      .trim();
    mobile = String(phoneParts[1] || "")
      .replace(/m:/gi, "")
      .trim();
  }
  return { name, title, office, mobile };
}

/** Matches Zoho Creator `SignatureStyles(userSignature)`. */
export function buildCondataSignatureHtml(raw: string): string {
  const { name, title, office, mobile } = parseCrmSignatureLines(raw);
  return (
    "<div style='font-family:Arial, sans-serif; font-size:14px;'>" +
    "<b>" +
    escapeHtml(name) +
    "</b><br>" +
    "<span style='color:#e34b3b;'>" +
    escapeHtml(title) +
    "</span><br>" +
    escapeHtml(office) +
    " | " +
    escapeHtml(mobile) +
    "<br>" +
    "<a href='https://www.condata.com'>www.condata.com</a><br>" +
    "<img src='" +
    CONDATA_LOGO_URL +
    "' width='120'>" +
    "</div>"
  );
}
