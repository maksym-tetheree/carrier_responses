import { carrierCodeFromLabel, type SendEmailClaimRow } from "./sendEmailClaims";
import {
  fetchCarrierRelatedContacts,
  getDealForSendEmail,
  lookupId,
  searchCarriers,
  searchContacts,
} from "./zoho";

function asRecord(value: unknown): Record<string, unknown> | null {
  return value && typeof value === "object" && !Array.isArray(value) ? (value as Record<string, unknown>) : null;
}

function lookupDisplayName(value: unknown): string {
  if (value == null) return "";
  if (typeof value === "string" || typeof value === "number") return String(value).trim();
  const rec = asRecord(value);
  return String(rec?.name || rec?.Name || rec?.full_name || rec?.display_value || "").trim();
}

function contactEmail(record: Record<string, unknown>): string {
  for (const key of ["Email", "email", "Secondary_Email", "Other_Email"]) {
    const raw = record[key];
    if (typeof raw === "string" && raw.includes("@")) return raw.trim();
  }
  return "";
}

function contactRole(record: Record<string, unknown>): string {
  return (
    lookupDisplayName(record.Title) ||
    lookupDisplayName(record.Role) ||
    pickFieldText(record, ["Designation", "Department", "Contact_Role"]) ||
    "Contact"
  );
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

export type CarrierContactRow = {
  id: string;
  name: string;
  email: string;
  role: string;
  carrier: string;
};

export function stripCarrierCodeFromLabel(label: string): string {
  return String(label || "")
    .replace(/\s*-\s*\d+\s*$/, "")
    .replace(/\s*\(\d+\)\s*$/, "")
    .trim();
}

/** Carriers module record id from the Deal — never Accounts. */
function carrierIdFromDealRecord(record: Record<string, unknown>): string {
  for (const key of ["Carrier", "Carrier_Name", "CrrName", "Crr_Name", "Carrier_Lookup"]) {
    const id = lookupId(record[key]);
    if (id) return id;
  }
  return "";
}

async function findCarrierIdByCode(code: string): Promise<string> {
  const digits = String(code || "").trim();
  if (!digits) return "";
  const fields = [
    "Carrier_Number",
    "Carrier_ID",
    "Carrier_Code",
    "Crr_Number",
    "SCAC",
    "Customer_Number",
    "Carrier_No",
    "id_code",
  ];
  for (const field of fields) {
    const found = await searchCarriers({ Type: "criteria", Query: `(${field}:equals:${digits})` });
    const id = lookupId(found[0]);
    if (id) {
      console.log("[carrierContacts] matched Carriers by", field, digits, id);
      return id;
    }
  }
  return "";
}

async function findCarrierIdByName(name: string): Promise<string> {
  const label = String(name || "").trim();
  if (!label || label === "—") return "";
  const variants = [...new Set([label, stripCarrierCodeFromLabel(label)].filter(Boolean))];
  for (const candidate of variants) {
    const escaped = candidate.replace(/\\/g, "\\\\").replace(/,/g, "\\,");
    const found = await searchCarriers({ Type: "criteria", Query: `(Name:equals:${escaped})` });
    const id = lookupId(found[0]);
    if (id) return id;
    const byCarrierName = await searchCarriers({ Type: "criteria", Query: `(Carrier_Name:equals:${escaped})` });
    const id2 = lookupId(byCarrierName[0]);
    if (id2) return id2;
    const partial = await searchCarriers({ Type: "word", Query: candidate });
    const id3 = lookupId(partial[0]);
    if (id3) return id3;
  }
  return "";
}

async function resolveCarrierRecordId(rows: SendEmailClaimRow[]): Promise<{
  carrierId: string;
  carrierName: string;
  carrierCode: string;
}> {
  const primary = rows.find((row) => !row.error && row.dealId) || rows.find((row) => !row.error);
  if (!primary) return { carrierId: "", carrierName: "", carrierCode: "" };

  let carrierId = String(primary.accountId || "").trim();
  let carrierName = String(primary.carrier || "").trim();
  const carrierCode = String(primary.carrierCode || carrierCodeFromLabel(carrierName) || "").trim();

  if (primary.dealId) {
    const deal = await getDealForSendEmail(primary.dealId);
    if (deal) {
      const fromDeal = carrierIdFromDealRecord(deal);
      if (fromDeal) carrierId = fromDeal;
      if (!carrierName || carrierName === "—") {
        carrierName =
          lookupDisplayName(deal.Carrier) ||
          lookupDisplayName(deal.Carrier_Name) ||
          lookupDisplayName(deal.CrrName) ||
          lookupDisplayName(deal.Crr_Name) ||
          carrierName;
      }
    }
  }

  if (!carrierId && carrierCode) {
    carrierId = await findCarrierIdByCode(carrierCode);
  }
  if (!carrierId && carrierName) {
    carrierId = await findCarrierIdByName(carrierName);
  }

  return { carrierId, carrierName, carrierCode };
}

function mapContactRecords(records: Record<string, unknown>[], carrierName: string): CarrierContactRow[] {
  const seen = new Set<string>();
  const rows: CarrierContactRow[] = [];
  for (const record of records) {
    const email = contactEmail(record);
    if (!email) continue;
    const key = email.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    const id = String(record.id || record.Id || email).trim();
    const name =
      lookupDisplayName(record.Full_Name) ||
      [record.First_Name, record.Last_Name].map((value) => String(value || "").trim()).filter(Boolean).join(" ") ||
      lookupDisplayName(record.Name) ||
      email;
    rows.push({
      id,
      name,
      email,
      role: contactRole(record),
      carrier:
        lookupDisplayName(record.Carrier) ||
        lookupDisplayName(record.Carrier_Name) ||
        lookupDisplayName(record.Account_Name) ||
        carrierName,
    });
  }
  return rows.sort((a, b) => a.name.localeCompare(b.name));
}

async function searchContactsForCarrier(carrierId: string, carrierName: string): Promise<Record<string, unknown>[]> {
  const queries: { Type: string; Query: string }[] = [];
  if (carrierId) {
    queries.push({ Type: "criteria", Query: `(Carrier_Name.id:equals:${carrierId})` });
    queries.push({ Type: "criteria", Query: `(Carrier.id:equals:${carrierId})` });
    queries.push({ Type: "criteria", Query: `(Carrier_Name:equals:${carrierId})` });
  }
  const cleanName = stripCarrierCodeFromLabel(carrierName);
  if (cleanName) {
    queries.push({ Type: "criteria", Query: `(Carrier_Name:equals:${cleanName})` });
  }
  if (carrierName && carrierName !== cleanName) {
    queries.push({ Type: "criteria", Query: `(Carrier_Name:equals:${carrierName})` });
  }
  const seen = new Set<string>();
  const rows: Record<string, unknown>[] = [];
  for (const query of queries) {
    const found = await searchContacts(query);
    for (const record of found) {
      const id = String(record.id || record.Id || "").trim();
      const key = id || contactEmail(record);
      if (!key || seen.has(key)) continue;
      seen.add(key);
      rows.push(record);
    }
    if (rows.length) break;
  }
  return rows;
}

export type LoadCarrierContactsResult = {
  contacts: CarrierContactRow[];
  /** Carriers module record id (same value passed through legacy `accountId` field for UI). */
  accountId: string;
  carrierName: string;
  error?: string;
};

/** Resolve Carriers record from Deals, then load that carrier's related Contacts. */
export async function loadCarrierContactsForClaims(rows: SendEmailClaimRow[]): Promise<LoadCarrierContactsResult> {
  const resolved = await resolveCarrierRecordId(rows);
  const { carrierId, carrierName, carrierCode } = resolved;
  if (!carrierId) {
    const hint = carrierCode ? ` (code ${carrierCode})` : "";
    return {
      contacts: [],
      accountId: "",
      carrierName,
      error: `Could not resolve carrier id for ${carrierName || "this carrier"}${hint}.`,
    };
  }

  let records = await fetchCarrierRelatedContacts(carrierId);
  if (!records.length) {
    records = await searchContactsForCarrier(carrierId, carrierName);
  }
  const contacts = mapContactRecords(records, carrierName);
  if (!contacts.length) {
    return {
      contacts: [],
      accountId: carrierId,
      carrierName,
      error: `No contacts on carrier ${carrierId}. Add contacts on the Carriers record in CRM or check the related list.`,
    };
  }
  return { contacts, accountId: carrierId, carrierName };
}

/** @deprecated use loadCarrierContactsForClaims */
export async function loadCarrierContacts(options: {
  accountId: string;
  carrierName: string;
}): Promise<CarrierContactRow[]> {
  const result = await loadCarrierContactsForClaims([
    {
      number: "",
      dealId: null,
      dealUrl: "",
      carrier: options.carrierName,
      carrierKey: "",
      accountId: options.accountId,
      carrierCode: carrierCodeFromLabel(options.carrierName),
      stage: "",
      claimDate: "",
      owner: "",
      openAmountUsd: null,
    },
  ]);
  return result.contacts;
}
