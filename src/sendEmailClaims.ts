import { isClaimNumber } from "./claims";
import { carrierResponsesClaimUrl, dealCanvasUrl } from "./config";
import { formatFullDate } from "./format";
import { resolveClaims } from "./deals";
import {
  extractDealId,
  fetchCarrierOwnerForDeal,
  getDealForSendEmail,
  lookupId,
  workdriveFileIdFromDealRecord,
} from "./zoho";

export function carrierCodeFromLabel(label: string): string {
  const text = String(label || "").trim();
  const paren = text.match(/\((\d+)\)\s*$/);
  if (paren) return paren[1];
  const dash = text.match(/\s*-\s*(\d+)\s*$/);
  if (dash) return dash[1];
  return "";
}

function asRecord(value: unknown): Record<string, unknown> | null {
  return value && typeof value === "object" && !Array.isArray(value) ? (value as Record<string, unknown>) : null;
}

function lookupDisplayName(value: unknown): string {
  if (value == null) return "";
  if (typeof value === "string" || typeof value === "number") return String(value).trim();
  const rec = asRecord(value);
  return String(rec?.name || rec?.Name || rec?.full_name || rec?.display_value || "").trim();
}

function pickFieldText(record: Record<string, unknown>, keys: string[]): string {
  for (const key of keys) {
    const raw = record[key];
    if (raw == null || raw === "") continue;
    if (typeof raw === "string" || typeof raw === "number") return String(raw).trim();
    const text = lookupDisplayName(raw);
    if (text) return text;
  }
  return "";
}

function parseAmountUsd(record: Record<string, unknown>): number | null {
  for (const key of [
    "claim_total_open_amount_in_usd",
    "Claim_Total_Open_Amount_in_USD",
    "Open_Amount_USD",
    "Open_Amount",
    "Amount",
    "Claim_Amount",
    "Open_Amount1",
  ]) {
    const raw = record[key];
    if (raw == null || raw === "") continue;
    if (typeof raw === "number" && !Number.isNaN(raw)) return raw;
    const text = String(raw).trim();
    if (!text) continue;
    const n = Number(text.replace(/[^0-9.-]/g, ""));
    if (!Number.isNaN(n)) return n;
  }
  return null;
}

export function formatUsdAmount(amount: number | null | undefined): string {
  if (amount == null || Number.isNaN(amount)) return "—";
  return new Intl.NumberFormat("en-US", { style: "currency", currency: "USD" }).format(amount);
}

export function parseClaimNumbersInput(raw: string): string[] {
  const parts = String(raw || "")
    .split(/[\s,;]+/)
    .map((value) => value.trim())
    .filter(Boolean);
  return [...new Set(parts.filter(isClaimNumber))];
}

export type SendEmailClaimRow = {
  number: string;
  dealId: string | null;
  dealUrl: string;
  carrier: string;
  carrierKey: string;
  accountId: string;
  carrierCode: string;
  stage: string;
  claimDate: string;
  owner: string;
  openAmountUsd: number | null;
  /** WorkDrive file id from Deal `WD_File_ID` for default claim PDF attachment. */
  wdFileId?: string;
  error?: string;
};

function claimDateOf(record: Record<string, unknown>): string {
  for (const key of ["Claim_Date", "Closing_Date", "Created_Time"]) {
    const raw = record[key];
    if (raw == null || raw === "") continue;
    return formatFullDate(String(raw));
  }
  return "—";
}

function carrierFromRecord(record: Record<string, unknown>): {
  carrier: string;
  carrierKey: string;
  accountId: string;
  carrierCode: string;
} {
  const carrierLookup = record.Carrier ?? record.Carrier_Name ?? record.CrrName ?? record.Crr_Name;
  const accountId = lookupId(carrierLookup);
  const carrier =
    lookupDisplayName(carrierLookup) ||
    pickFieldText(record, ["Carrier_Name", "CrrName", "Carrier", "Crr_Name"]) ||
    lookupDisplayName(record.Account_Name) ||
    "—";
  const carrierCode = carrierCodeFromLabel(carrier);
  const carrierKey = (accountId || carrierCode || carrier).toLowerCase();
  return { carrier, carrierKey, accountId, carrierCode };
}

function rowFromRecord(number: string, record: Record<string, unknown> | null, error?: string): SendEmailClaimRow {
  const dealId = record ? extractDealId(record) || String(record.id || record.Id || "").trim() || null : null;
  const dealUrl = dealCanvasUrl(dealId) || carrierResponsesClaimUrl(number);
  if (!record) {
    return {
      number,
      dealId,
      dealUrl,
      carrier: "—",
      carrierKey: "",
      accountId: "",
      carrierCode: "",
      stage: "—",
      claimDate: "—",
      owner: "—",
      openAmountUsd: null,
      error: error || "Claim not found in CRM",
    };
  }
  const { carrier, carrierKey, accountId, carrierCode } = carrierFromRecord(record);
  return {
    number,
    dealId,
    dealUrl,
    carrier,
    carrierKey,
    accountId,
    carrierCode,
    stage: pickFieldText(record, ["Claim_Stage", "claim_stage"]) || "—",
    claimDate: claimDateOf(record),
    owner: "—",
    openAmountUsd: parseAmountUsd(record),
    wdFileId: workdriveFileIdFromDealRecord(record) || undefined,
    error,
  };
}

export function totalOpenAmountUsd(rows: SendEmailClaimRow[]): number {
  return rows.reduce((sum, row) => sum + (row.openAmountUsd ?? 0), 0);
}

export function singleCarrierLabel(rows: SendEmailClaimRow[]): string | null {
  const keys = [...new Set(rows.map((row) => row.carrierKey).filter(Boolean))];
  if (keys.length !== 1) return null;
  const match = rows.find((row) => row.carrierKey === keys[0]);
  return match?.carrier && match.carrier !== "—" ? match.carrier : null;
}

export function assertSingleCarrier(rows: SendEmailClaimRow[]): string | null {
  const withCarrier = rows.filter((row) => row.carrierKey && !row.error);
  const keys = [...new Set(withCarrier.map((row) => row.carrierKey))];
  if (keys.length > 1) {
    const names = [...new Set(withCarrier.map((row) => row.carrier))];
    return `Claims belong to multiple carriers (${names.join(", ")}). Send one carrier per email.`;
  }
  if (!keys.length && withCarrier.length) return "Carrier could not be determined for one or more claims.";
  return null;
}

/** Look up claims and enrich with Send Email table fields. */
export async function lookupSendEmailClaims(numbers: string[]): Promise<SendEmailClaimRow[]> {
  const unique = parseClaimNumbersInput(numbers.join(" "));
  if (!unique.length) return [];
  const links = await resolveClaims(unique, { refresh: true });
  const rows = await Promise.all(
    links.map(async (link) => {
      if (!link.dealId) return rowFromRecord(link.number, null, link.searchError || "Claim not found in CRM");
      try {
        const record = await getDealForSendEmail(link.dealId);
        const row = rowFromRecord(link.number, record, record ? undefined : link.searchError || "Could not load deal");
        if (record) {
          let owner = "—";
          try {
            owner = (await fetchCarrierOwnerForDeal(record)) || "—";
          } catch {
            owner = "—";
          }
          return { ...row, owner };
        }
        return row;
      } catch (error) {
        const message = error instanceof Error ? error.message : "Could not load deal";
        return rowFromRecord(link.number, null, message);
      }
    }),
  );
  return rows;
}

export function defaultSubject(rows: SendEmailClaimRow[], carrier: string): string {
  const numbers = rows.map((row) => row.number).join(", ");
  const name = carrier && carrier !== "—" ? carrier : singleCarrierLabel(rows) || "Carrier";
  return `Claim status follow-up | ${numbers} | ${name}`;
}

export function buildClaimSummaryCardHtml(rows: SendEmailClaimRow[]): string {
  const total = formatUsdAmount(totalOpenAmountUsd(rows));
  const lines = rows
    .map(
      (row) =>
        `<tr>
          <td style="padding:6px 10px;border-bottom:1px solid #e3ddd3;font-weight:600">${row.number}</td>
          <td style="padding:6px 10px;border-bottom:1px solid #e3ddd3">${row.stage}</td>
          <td style="padding:6px 10px;border-bottom:1px solid #e3ddd3;text-align:right">${formatUsdAmount(row.openAmountUsd)}</td>
        </tr>`,
    )
    .join("");
  return `<div style="margin:16px 0;padding:14px 16px;background:#f2f0eb;border:1px solid #e3ddd3;border-radius:8px;font-family:Calibri,Arial,sans-serif;font-size:11pt">
    <table style="width:100%;border-collapse:collapse">
      <thead>
        <tr>
          <th style="text-align:left;padding:6px 10px;color:#66707a;font-weight:600">Claim</th>
          <th style="text-align:left;padding:6px 10px;color:#66707a;font-weight:600">Stage</th>
          <th style="text-align:right;padding:6px 10px;color:#66707a;font-weight:600">Open amount</th>
        </tr>
      </thead>
      <tbody>${lines}</tbody>
      <tfoot>
        <tr>
          <td colspan="2" style="padding:10px 10px 4px;font-weight:650">Total</td>
          <td style="padding:10px 10px 4px;text-align:right;font-weight:700">${total} USD</td>
        </tr>
      </tfoot>
    </table>
  </div>`;
}

export const CLAIM_SUMMARY_MARKER = "[[CLAIM_SUMMARY_CARD]]";

function escapeHtmlLine(line: string): string {
  return line.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function plainBlockToHtml(text: string, marginTop = 0): string {
  const style = `font-family:Calibri,Arial,sans-serif;font-size:11pt${marginTop ? `;margin-top:${marginTop}px` : ""}`;
  return `<div style="${style}">${text
    .split("\n")
    .map(escapeHtmlLine)
    .join("<br>")}</div>`;
}

export function bodyPlainToSendHtml(bodyPlain: string, signatureHtml: string): string {
  const text = String(bodyPlain || "")
    .split(CLAIM_SUMMARY_MARKER)
    .join("")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
  const signature = String(signatureHtml || "").trim()
    ? `<div class="cr-reply-signature" style="margin-top:18px">${signatureHtml}</div>`
    : "";
  return `<html><body>${plainBlockToHtml(text)}${signature}</body></html>`;
}
