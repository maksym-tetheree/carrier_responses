/** Creator thisapp.StageMapping — keys and values copied exactly (Unsent through Voided). */

export type StageMappingEntry = {
  claim_stage: string;
  suspense_process_type_definition: string;
  suspense_process_type: string;
  new_suspense_party_responder: string;
  suspense_party_responder_definition: string;
  suspense_party_responder: string;
  non_suspense_status: string;
  non_suspense_status_definition: string;
  inSuspense: "yes" | "no";
  claim_situational_status_code: string;
  claim_situational_status_code_definition: string;
};

const EMPTY: Omit<StageMappingEntry, "claim_stage" | "inSuspense"> = {
  suspense_process_type_definition: "",
  suspense_process_type: "",
  new_suspense_party_responder: "",
  suspense_party_responder_definition: "",
  suspense_party_responder: "",
  non_suspense_status: "",
  non_suspense_status_definition: "",
  claim_situational_status_code: "",
  claim_situational_status_code_definition: "",
};

function entry(
  claim_stage: string,
  inSuspense: "yes" | "no",
  fields: Partial<StageMappingEntry> = {},
): StageMappingEntry {
  return { ...EMPTY, claim_stage, inSuspense, ...fields };
}

/** Creator: Claim_Stage + ":" + (Claim_Situational_Status == "-" ? "" : getprefix(" [")) */
export function stageSituationalKey(stage: string, situational: string): string {
  const label = String(situational ?? "").trim();
  if (!String(stage || "").trim() && !label) return "";
  const prefix = label === "-" ? "" : situationalPrefix(label);
  return `${stage}:${prefix}`;
}

/** Creator getprefix(" [") — text before " [", or the whole label if that token is missing. */
export function situationalPrefix(label: string): string {
  const text = String(label || "");
  const index = text.indexOf(" [");
  return index >= 0 ? text.slice(0, index) : text;
}

export const STAGE_MAPPING: Record<string, StageMappingEntry> = {
  "Unsent:": entry("Unsent", "no"),
  "Unsent:Carrier Out of Business": entry("Unsent", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    claim_situational_status_code: "COB",
    claim_situational_status_code_definition: "Carrier may be out of business",
  }),
  "Unsent:Cannot Locate New Contact": entry("Unsent", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    claim_situational_status_code: "CLC",
    claim_situational_status_code_definition: "Cannot Locate New Contact",
  }),
  "Unsent:Pending Client Approval": entry("Unsent", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Client",
    suspense_party_responder_definition: "Client",
    suspense_party_responder: "CL",
    claim_situational_status_code: "PCA",
    claim_situational_status_code_definition: "Pending Client Approval",
  }),
  "Unsent:Incomplete Documentation": entry("Unsent", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "IND",
    claim_situational_status_code_definition: "Incomplete Documentation",
  }),
  "Unsent:Incorrect Carrier Contact / SCAC": entry("Unsent", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "ICC",
    claim_situational_status_code_definition: "Incorrect Carrier Contact / SCAC",
  }),
  "Sent:": entry("Sent", "no"),
  "Sent:Incorrect Carrier Contact / SCAC": entry("Sent", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "ICC",
    claim_situational_status_code_definition: "Incorrect Carrier Contact / SCAC",
  }),
  "Acknowledged:": entry("Acknowledged", "no", {
    non_suspense_status: "AK",
    non_suspense_status_definition: "Acknowledged",
  }),
  "Acknowledged:Escalated to Account Management": entry("Acknowledged", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Client",
    suspense_party_responder_definition: "Client",
    suspense_party_responder: "CL",
    claim_situational_status_code: "EAM",
    claim_situational_status_code_definition: "Escalated to Account Management",
  }),
  "Resubmitted:": entry("Resubmitted", "no", {
    suspense_process_type_definition: "Resubmitted to Carrier",
    suspense_process_type: "RC",
    new_suspense_party_responder: "Carrier",
    suspense_party_responder_definition: "Carrier",
    suspense_party_responder: "CA",
  }),
  "Resubmitted:Escalated to Account Management": entry("Resubmitted", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Client",
    suspense_party_responder_definition: "Client",
    suspense_party_responder: "CL",
    claim_situational_status_code: "EAM",
    claim_situational_status_code_definition: "Escalated to Account Management",
  }),
  "Approved:": entry("Approved", "no", {
    non_suspense_status: "AP",
    non_suspense_status_definition: "Approved for Payment",
    claim_situational_status_code: "APP",
    claim_situational_status_code_definition: "Approved Claim",
  }),
  "Approved:Lockbox": entry("Approved", "no", {
    claim_situational_status_code: "LBX",
    claim_situational_status_code_definition: "Lockbox",
  }),
  "Approved:Carrier Credits": entry("Approved", "no", {
    suspense_party_responder_definition: "Debit Requested",
    suspense_party_responder: "DB",
    claim_situational_status_code: "DBT",
    claim_situational_status_code_definition: "Debit Requested",
  }),
  "Approved:Payment En Route": entry("Approved", "no", {
    claim_situational_status_code: "IRP",
    claim_situational_status_code_definition: "Refund in Process",
  }),
  "Approved:Separate Invoice": entry("Approved", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Accounting",
    suspense_party_responder_definition: "Separate Invoice",
    suspense_party_responder: "SI",
    claim_situational_status_code: "SIV",
    claim_situational_status_code_definition: "Separate Invoice",
  }),
  "Approved:Open A/R": entry("Approved", "no", {
    claim_situational_status_code: "ARC",
    claim_situational_status_code_definition: "Client has overdue A/R",
  }),
  "Approved:Carrier offset without approval": entry("Approved", "no", {
    claim_situational_status_code: "COW",
    claim_situational_status_code_definition: "Carrier offset without approval",
  }),
  "Approved:Separate invoice Pending client approval": entry("Approved", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    suspense_party_responder_definition: "Separate Invoice",
    suspense_party_responder: "SI",
    claim_situational_status_code: "SIA",
    claim_situational_status_code_definition: "Separate invoice Pending client approval",
  }),
  "Approved:Verified ACH": entry("Approved", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    claim_situational_status_code: "APH",
    claim_situational_status_code_definition: "Verified ACH issued",
  }),
  "Approved:Verified Check": entry("Approved", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    claim_situational_status_code: "APK",
    claim_situational_status_code_definition: "Verified check issued",
  }),
  "Approved:Partially Approved": entry("Approved", "no", {
    claim_situational_status_code: "PAA",
    claim_situational_status_code_definition: "Partially Approved",
  }),
  "Approved:Escalated to Account Management": entry("Approved", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Client",
    suspense_party_responder_definition: "Client",
    suspense_party_responder: "CL",
    claim_situational_status_code: "EAM",
    claim_situational_status_code_definition: "Escalated to Account Management",
  }),
  "Approved:Cass Corrections": entry("Approved", "no", {
    claim_situational_status_code: "CCO",
    claim_situational_status_code_definition: "Cass Corrections",
  }),
  "Pending Close:30-days Out": entry("Pending Close", "no", {
    claim_situational_status_code: "TDO",
    claim_situational_status_code_definition: "30-days Out",
  }),
  "Pending Close:7-days Out": entry("Pending Close", "no", {
    claim_situational_status_code: "SDO",
    claim_situational_status_code_definition: "7-days Out",
  }),
  "Pending Close:100-days Out": entry("Pending Close", "no", {
    claim_situational_status_code: "HDO",
    claim_situational_status_code_definition: "100-days Out",
  }),
  "Declined:": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
  }),
  "Declined:Negotiating Amend Down": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "PAD",
    claim_situational_status_code_definition: "Pending Amend Down",
  }),
  "Declined:Shipment billed correctly": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "SBC",
    claim_situational_status_code_definition: "Shipment billed correctly",
  }),
  "Declined:Incomplete Documentation": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "IND",
    claim_situational_status_code_definition: "Incomplete Documentation",
  }),
  "Declined:Client Requested Cancellation": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "CRC",
    claim_situational_status_code_definition: "Client Requested Cancellation",
  }),
  "Declined:Refunded Prior To Our Claim": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "RPC",
    claim_situational_status_code_definition: "Refunded Prior To Our Claim",
  }),
  "Declined:Duplicate Invoice Contested": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "CDP",
    claim_situational_status_code_definition: "Cannot Identify Duplicate Payment",
  }),
  "Declined:Invoice Copy Requested": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Auditor",
    suspense_party_responder_definition: "Auditor",
    suspense_party_responder: "AU",
    claim_situational_status_code: "ICR",
    claim_situational_status_code_definition: "Invoice Copy Requested",
  }),
  "Declined:Partially Paid": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    claim_situational_status_code: "PAP",
    claim_situational_status_code_definition: "Partially Paid",
  }),
  "Declined:Escalated to Account Management": entry("Declined", "yes", {
    suspense_process_type_definition: "Suspense",
    suspense_process_type: "SU",
    new_suspense_party_responder: "Client",
    suspense_party_responder_definition: "Client",
    suspense_party_responder: "CL",
    claim_situational_status_code: "EAM",
    claim_situational_status_code_definition: "Escalated to Account Management",
  }),
  "Cancelled:": entry("Cancelled", "yes", {
    suspense_process_type_definition: "Resubmitted to Carrier",
    suspense_process_type: "RC",
    new_suspense_party_responder: "Carrier",
    suspense_party_responder_definition: "Carrier",
    suspense_party_responder: "CA",
  }),
  "Voided:": entry("Voided", "yes", {
    suspense_process_type_definition: "Resubmitted to Carrier",
    suspense_process_type: "RC",
    new_suspense_party_responder: "Carrier",
    suspense_party_responder_definition: "Carrier",
    suspense_party_responder: "CA",
  }),
};

export function lookupStageMapping(stage: string, situational: string): StageMappingEntry | null {
  const key = stageSituationalKey(stage, situational);
  if (!key) return null;
  return STAGE_MAPPING[key] || null;
}
