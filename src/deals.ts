import { dealCanvasUrl, dealSearchUrl } from "./config";
import { isClaimNumber } from "./claims";
import type { ClaimLink } from "./types";
import { extractDealId, getDeal, searchDeals, searchDealsCoql } from "./zoho";

const AI_STATUS_KEYS = ["AI_Status_suggestion", "ai_status_suggestion"] as const;

const DEAL_CACHE_MS = 10 * 60 * 1000;
const DEAL_ERROR_CACHE_MS = 30 * 1000;
const dealCache = new Map<string, { record: Record<string, unknown> | null; error?: string | null; at: number }>();

function dealName(record: Record<string, unknown> | null | undefined): string {
  return String(record?.Deal_Name || record?.deal_name || record?.Name || "");
}

function dealIdOf(record: Record<string, unknown> | null | undefined): string | null {
  if (!record) return null;
  const direct = record.id ?? record.Id ?? record.ID;
  if (direct != null && String(direct).trim()) return String(direct).trim();
  return extractDealId(record);
}

function asRecord(value: unknown): Record<string, unknown> | null {
  return value && typeof value === "object" && !Array.isArray(value) ? (value as Record<string, unknown>) : null;
}

function hasAiStatusField(record: Record<string, unknown> | null | undefined): boolean {
  if (!record) return false;
  return AI_STATUS_KEYS.some((key) => Object.prototype.hasOwnProperty.call(record, key));
}

function looksLikeFullDeal(record: Record<string, unknown> | null | undefined): boolean {
  if (!record) return false;
  return Object.keys(record).length > 5;
}

export function dealAiStatusSuggestion(record: Record<string, unknown> | null | undefined): string {
  if (!record) return "";
  let raw: unknown;
  for (const key of AI_STATUS_KEYS) {
    if (record[key] != null && record[key] !== "") {
      raw = record[key];
      break;
    }
    if (Object.prototype.hasOwnProperty.call(record, key)) raw = record[key];
  }
  if (raw == null || raw === "") return "";
  if (typeof raw === "string" || typeof raw === "number") return String(raw).trim();
  const rec = asRecord(raw);
  if (!rec) return "";
  return String(rec.name || rec.Name || rec.display_value || rec.displayValue || rec.value || "").trim();
}

export function formatAiSuggestedStatus(claims: ClaimLink[]): string {
  const rows = (claims || []).map((claim) => ({
    number: String(claim.number || "").trim(),
    value: String(claim.aiStatusSuggestion || "").trim(),
  }));
  const withValue = rows.filter((row) => row.value);
  if (rows.length <= 1) return withValue[0]?.value || "—";
  const unique = [...new Set(withValue.map((row) => row.value))];
  if (unique.length <= 1) return unique[0] || "—";
  return withValue.map((row) => `${row.number}: ${row.value}`).join(" · ");
}

function claimFieldOf(record: Record<string, unknown> | null | undefined): string {
  if (!record) return "";
  for (const key of ["Claim_Number", "claim_number", "ClaimNumber"]) {
    const raw = record[key];
    if (raw == null || raw === "") continue;
    if (typeof raw === "string" || typeof raw === "number") return String(raw).trim();
    if (typeof raw === "object") {
      const rec = raw as Record<string, unknown>;
      const text = String(rec.name || rec.Name || rec.display_value || rec.displayValue || rec.value || "").trim();
      if (text) return text;
    }
  }
  return "";
}

function scoreDeal(claimNumber: string, record: Record<string, unknown>): number {
  const name = dealName(record).trim();
  const claimField = claimFieldOf(record);
  if (claimField === claimNumber) return 100;
  if (name === claimNumber) return 100;
  if (name.startsWith(`${claimNumber} `) || name.startsWith(`${claimNumber}-`) || name.startsWith(`${claimNumber} -`)) {
    return 90;
  }
  if (name.startsWith(claimNumber)) return 80;
  const bounded = new RegExp(`(^|[^0-9])${claimNumber}([^0-9]|$)`);
  if (bounded.test(name)) return 60;
  if (name.includes(claimNumber)) return 40;
  return dealIdOf(record) ? 10 : 0;
}

function pickBestDeal(claimNumber: string, records: Record<string, unknown>[]): Record<string, unknown> | null {
  let best: Record<string, unknown> | null = null;
  let bestScore = 0;
  for (const record of records || []) {
    const score = scoreDeal(claimNumber, record);
    if (score > bestScore) {
      best = record;
      bestScore = score;
    }
  }
  return bestScore > 0 ? best : null;
}

function shortSearchError(error: unknown): string {
  const message = error instanceof Error ? error.message : typeof error === "string" ? error : "Deal search failed";
  return message.split("\n").map((line) => line.trim()).filter(Boolean)[0] || "Deal search failed";
}

async function searchDealsForClaim(
  claimNumber: string,
): Promise<{ record: Record<string, unknown> | null; error: string | null }> {
  const cached = dealCache.get(claimNumber);
  const ttl = cached?.error && !cached.record ? DEAL_ERROR_CACHE_MS : DEAL_CACHE_MS;
  if (cached && Date.now() - cached.at < ttl) return { record: cached.record, error: cached.error || null };

  const searches = [
    { Type: "criteria", Query: `(Deal_Name:equals:${claimNumber})` },
    { Type: "criteria", Query: `(Claim_Number:equals:${claimNumber})` },
    { Type: "criteria", Query: `(Deal_Name:starts_with:${claimNumber})` },
    { Type: "criteria", Query: `(Deal_Name:contains:${claimNumber})` },
    { Type: "word", Query: claimNumber },
  ];

  let lastError: string | null = null;
  for (const params of searches) {
    try {
      const records = await searchDeals(params);
      const exact = params.Type === "criteria" && params.Query.includes(":equals:")
        ? records.find((record) => dealIdOf(record)) || null
        : null;
      const match = exact || pickBestDeal(claimNumber, records);
      if (match && dealIdOf(match)) {
        dealCache.set(claimNumber, { record: match, error: null, at: Date.now() });
        console.log("[deals] matched", claimNumber, dealIdOf(match), dealName(match));
        return { record: match, error: null };
      }
    } catch (error) {
      lastError = shortSearchError(error);
      console.warn("Deal search failed", params, error);
    }
  }

  try {
    const records = await searchDealsCoql(claimNumber);
    const match = pickBestDeal(claimNumber, records) || records.find((record) => dealIdOf(record)) || null;
    if (match && dealIdOf(match)) {
      dealCache.set(claimNumber, { record: match, error: null, at: Date.now() });
      console.log("[deals] COQL matched", claimNumber, dealIdOf(match), dealName(match));
      return { record: match, error: null };
    }
  } catch (error) {
    lastError = shortSearchError(error);
    console.warn("COQL Deal search failed", claimNumber, error);
  }

  dealCache.set(claimNumber, { record: null, error: lastError, at: Date.now() });
  if (lastError) console.warn("[deals] no deal id for", claimNumber, lastError);
  else console.log("[deals] no Zoho Deal for", claimNumber, "— chip will open CRM search");
  return { record: null, error: lastError };
}

function toClaimResult(
  number: string,
  record: Record<string, unknown> | null,
  error?: string | null,
): ClaimLink {
  const id = dealIdOf(record);
  return {
    number,
    dealId: id,
    dealName: record ? dealName(record) || null : null,
    aiStatusSuggestion: dealAiStatusSuggestion(record) || null,
    url: dealCanvasUrl(id) || dealSearchUrl(number),
    searchError: id ? null : error || null,
  };
}

async function enrichAiStatus(record: Record<string, unknown> | null): Promise<Record<string, unknown> | null> {
  if (!record) return record;
  if (hasAiStatusField(record) || looksLikeFullDeal(record)) return record;
  const id = dealIdOf(record);
  if (!id) return record;
  const full = await getDeal(id);
  if (!full) return record;
  return { ...record, ...full };
}

export async function resolveClaims(
  claimNumbers: string[],
  options?: { refresh?: boolean },
): Promise<ClaimLink[]> {
  const unique = [...new Set((claimNumbers || []).map((value) => String(value).trim()).filter(isClaimNumber))];
  if (!unique.length) return [];

  const results = new Map<string, { record: Record<string, unknown> | null; error: string | null }>();
  const missing: string[] = [];
  for (const number of unique) {
    if (options?.refresh) dealCache.delete(number);
    const cached = dealCache.get(number);
    const ttl = cached?.error && !cached.record ? DEAL_ERROR_CACHE_MS : DEAL_CACHE_MS;
    if (cached && Date.now() - cached.at < ttl) {
      results.set(number, { record: cached.record, error: cached.error || null });
    } else {
      missing.push(number);
    }
  }

  if (missing.length) {
    const found = await Promise.all(missing.map((number) => searchDealsForClaim(number)));
    missing.forEach((number, index) => results.set(number, found[index] || { record: null, error: null }));
  }

  const enriched = await Promise.all(
    unique.map(async (number) => {
      const entry = results.get(number) || { record: null, error: null };
      const record = await enrichAiStatus(entry.record);
      if (record && record !== entry.record) {
        dealCache.set(number, { record, error: entry.error, at: Date.now() });
      }
      return toClaimResult(number, record, entry.error);
    }),
  );
  return enriched;
}
