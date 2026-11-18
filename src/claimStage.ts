import type { ClaimLink } from "./types";
import { lookupStageMapping, situationalPrefix } from "./stageMapping";

export const CLAIM_STAGES = [
  "Unsent",
  "Sent",
  "Acknowledged",
  "Resubmitted",
  "Approved",
  "Pending Close",
  "Declined",
  "Cancelled",
  "Closed",
  "Voided",
] as const;

export type ClaimStage = (typeof CLAIM_STAGES)[number];

export const TERMINAL_CLAIM_STAGES = ["Cancelled", "Closed", "Voided"] as const;

export const CHANGEABLE_CLAIM_STAGES = CLAIM_STAGES.filter(
  (stage) => !(TERMINAL_CLAIM_STAGES as readonly string[]).includes(stage),
);

export function claimStageChangeOptions(current: string): string[] {
  const options = [...CHANGEABLE_CLAIM_STAGES];
  if (current && !options.includes(current)) options.unshift(current);
  return options;
}

export const SITUATIONAL_BY_STAGE: Record<ClaimStage, readonly string[]> = {
  Unsent: [
    "Carrier Out of Business [COB]",
    "Cannot Locate New Contact [CLC]",
    "Pending Client Approval [PCA]",
    "Incomplete Documentation [IND]",
    "Incorrect Carrier Contact / SCAC [ICC]",
  ],
  Sent: ["-", "Incorrect Carrier Contact / SCAC [ICC]"],
  Acknowledged: ["-", "Escalated to Account Management [EAM]"],
  Resubmitted: ["-", "Escalated to Account Management [EAM]"],
  Approved: [
    "-",
    "Lockbox [LBX]",
    "Carrier Credits [CCR]",
    "Payment En Route [PER]",
    "Separate Invoice [SIV]",
    "Open A/R [OAR]",
    "Carrier offset without approval [COW]",
    "Separate invoice Pending client approval [SIA]",
    "Verified ACH [APH]",
    "Verified Check [APK]",
    "Partially Approved [PAA]",
    "Escalated to Account Management [EAM]",
    "Cass Corrections [CCO]",
  ],
  Declined: [
    "-",
    "Negotiating Amend Down [NAD]",
    "Shipment billed correctly [SBC]",
    "Incomplete Documentation [IND]",
    "Client Requested Cancellation [CRC]",
    "Refunded Prior To Our Claim [RPC]",
    "Duplicate Invoice Contested [DIC]",
    "Invoice Copy Requested [ICR]",
    "Partially Paid [PAP]",
    "Escalated to Account Management [EAM]",
  ],
  "Pending Close": ["100-days Out [HDO]", "30-days Out [TDO]", "7-days Out [SDO]"],
  Cancelled: ["-"],
  Closed: ["-"],
  Voided: ["-"],
};

/** Deal Confidence picklist labels (CRM UI includes %). */
export const CONFIDENCE_PERCENT_NONE = "-None-";
export const CONFIDENCE_PERCENT_OPTIONS = ["95%", "75%", "50%", "25%"] as const;

export type ClaimStageForm = {
  stage: ClaimStage | "";
  situational: string;
  carrierClaimNumber: string;
  confidenceLevel: "" | "Yes" | "No";
  confidencePercent: string;
  expectedClosureMonth: string;
  confidenceDate: string;
  notes: string;
};

export type ClaimStageResult = {
  number: string;
  dealId: string | null;
  ok: boolean;
  skipped?: boolean;
  fileError?: boolean;
  message: string;
};

export const CLAIM_STAGE_SUCCESS = "Claims have been successfully updated.";
export const CLAIM_CONFIDENCE_SUCCESS = "Claim confidence has been successfully updated.";

export type ClaimConfidenceForm = {
  confidencePercent: string;
  expectedClosureMonth: string;
  notes: string;
};

export function validateClaimConfidenceForm(form: ClaimConfidenceForm): string[] {
  const errors: string[] = [];
  if (!selectedConfidencePercent(form.confidencePercent)) errors.push("Specify Confidence %.");
  if (!String(form.expectedClosureMonth || "").trim()) errors.push("Specify Expected Closure Month.");
  return errors;
}

export function buildClaimConfidenceDealFields(form: ClaimConfidenceForm): Record<string, unknown> {
  const confidencePercent = selectedConfidencePercent(form.confidencePercent);
  return confidencePercent ? { Confidence: confidencePercent } : {};
}

export function buildClaimConfidenceChangeFields(
  form: ClaimConfidenceForm,
  dealId: string,
  options: { ownerId?: string; comments?: string },
): Record<string, unknown> | null {
  const confidencePercent = selectedConfidencePercent(form.confidencePercent);
  const month = String(form.expectedClosureMonth || "").trim();
  const claim = String(dealId || "").trim();
  if (!confidencePercent || !month || !claim) return null;
  const fields: Record<string, unknown> = {
    Name: confidencePercent,
    Date: todayIsoDate(),
    Expected_Closure_Month: month,
    Claim: claim,
  };
  if (options.ownerId) fields.Owner = options.ownerId;
  if (options.comments) fields.Comments = options.comments;
  return fields;
}

export function isClaimStage(value: string): value is ClaimStage {
  return (CLAIM_STAGES as readonly string[]).includes(value);
}

export function isBlankSituational(value: string): boolean {
  const text = String(value || "").trim();
  return !text || text === "-";
}

export function situationalOptionsFor(stage: string): readonly string[] {
  const options = isClaimStage(stage) ? [...SITUATIONAL_BY_STAGE[stage]] : [];
  if (!options.includes("-")) options.unshift("-");
  return options;
}

export function defaultSituationalFor(_stage: string): string {
  return "-";
}

export function notesRequiredFor(situational: string): boolean {
  return /Escalated to Account Management/i.test(situational);
}

export function selectedConfidencePercent(value: string): string {
  const text = String(value || "").trim();
  if (!text || text === CONFIDENCE_PERCENT_NONE) return "";
  return (CONFIDENCE_PERCENT_OPTIONS as readonly string[]).includes(text) ? text : "";
}

export function picklistText(value: unknown): string {
  if (value == null || value === "") return "";
  if (typeof value === "string" || typeof value === "number") return String(value).trim();
  if (typeof value === "object") {
    const record = value as Record<string, unknown>;
    return String(
      record.name ||
        record.Name ||
        record.display_value ||
        record.displayValue ||
        record.actual_value ||
        record.actualValue ||
        record.value ||
        "",
    ).trim();
  }
  return "";
}

export function displayConfidencePercent(value: unknown): string {
  if (typeof value === "number" && Number.isFinite(value)) {
    const pct = value <= 1 ? Math.round(value * 100) : Math.round(value);
    return displayConfidencePercent(`${pct}%`);
  }
  const text = picklistText(value);
  if (!text || text === CONFIDENCE_PERCENT_NONE) return "-";
  if (/^\d+(\.\d+)?$/.test(text)) {
    const n = Number(text);
    if (Number.isFinite(n)) return displayConfidencePercent(n);
  }
  const withPct = text.endsWith("%") ? text : `${text}%`;
  if ((CONFIDENCE_PERCENT_OPTIONS as readonly string[]).includes(text)) return text;
  if ((CONFIDENCE_PERCENT_OPTIONS as readonly string[]).includes(withPct)) return withPct;
  return text;
}

export type DealStageSnapshot = {
  stage: ClaimStage | "";
  situational: string;
  confidence: string;
  carrierClaimNumber: string;
  expectedClosureMonth: string;
  confidenceDate: string;
};

function isoDateFromValue(value: unknown): string {
  const text = picklistText(value);
  const match = text.match(/^(\d{4}-\d{2}-\d{2})/);
  return match ? match[1] : "";
}

export function normalizeSituationalText(value: unknown): string {
  const text = picklistText(value);
  if (!text || text === CONFIDENCE_PERCENT_NONE || text === "-None-") return "";
  return text === "-" ? "-" : text;
}

export function matchSituationalOption(stage: string, status: string, code: string): string {
  const options = situationalOptionsFor(stage);
  const statusText = normalizeSituationalText(status);
  const codeText = normalizeSituationalText(code);
  if (!options.length) return statusText && statusText !== "-" ? statusText : "-";
  if ((!statusText || statusText === "-") && !codeText) return options.includes("-") ? "-" : statusText || "-";
  const byCode = codeText ? options.find((option) => option.includes(`[${codeText}]`)) : "";
  if (byCode) return byCode;
  const byLabel = statusText
    ? options.find((option) => {
        const prefix = situationalPrefix(option);
        return (
          option === statusText ||
          prefix === statusText ||
          option.startsWith(`${statusText} [`) ||
          prefix.startsWith(statusText) ||
          statusText.startsWith(prefix)
        );
      })
    : "";
  if (byLabel) return byLabel;
  if (statusText === "-") return "-";
  if (statusText && codeText) return `${statusText} [${codeText}]`;
  return statusText || "-";
}

function firstRecordValue(record: Record<string, unknown> | null | undefined, keys: string[]): unknown {
  if (!record) return "";
  const lower = new Map<string, unknown>();
  for (const [key, value] of Object.entries(record)) lower.set(key.toLowerCase(), value);
  for (const key of keys) {
    if (record[key] != null && record[key] !== "") return record[key];
    const folded = lower.get(key.toLowerCase());
    if (folded != null && folded !== "") return folded;
  }
  return "";
}

export function snapshotFromDealRecord(record: Record<string, unknown> | null | undefined): DealStageSnapshot {
  const stageText = picklistText(firstRecordValue(record, ["Claim_Stage", "claim_stage"]));
  const stage = (isClaimStage(stageText) ? stageText : stageText && stageText !== "-" ? stageText : "") as
    | ClaimStage
    | "";
  const status = normalizeSituationalText(
    firstRecordValue(record, [
      "new_situational_status",
      "claim_situational_status_code_definition",
      "Claim_Situational_Status",
      "claim_situational_status",
      "Claim_Sit_Status",
    ]),
  );
  const code = normalizeSituationalText(
    firstRecordValue(record, ["new_situational_status_code", "claim_situational_status_code"]),
  );
  return {
    stage,
    situational: stage ? matchSituationalOption(stage, status, code) : "-",
    confidence: displayConfidencePercent(
      firstRecordValue(record, ["Confidence", "confidence", "confidence_percentage"]),
    ),
    carrierClaimNumber: picklistText(
      firstRecordValue(record, ["carrier_claim_number", "Carrier_Claim_Number"]),
    ),
    expectedClosureMonth: picklistText(
      firstRecordValue(record, ["Expected_Closure_Month", "expected_closure_month"]),
    ),
    confidenceDate:
      isoDateFromValue(
        firstRecordValue(record, [
          "Approved_for_payment_date",
          "approved_for_payment_date",
          "claim_approved_date",
        ]),
      ) || todayIsoDate(),
  };
}

export function emptyStageSnapshot(): DealStageSnapshot {
  return {
    stage: "",
    situational: "-",
    confidence: "-",
    carrierClaimNumber: "",
    expectedClosureMonth: "",
    confidenceDate: todayIsoDate(),
  };
}

export function hasExtraStageFields(stage: string): boolean {
  return stage === "Acknowledged" || stage === "Approved";
}

function sameStageChoice(left: string, right: string): boolean {
  return String(left || "").trim() === String(right || "").trim();
}

function sameSituationalChoice(left: string, right: string): boolean {
  const a = String(left || "").trim() || "-";
  const b = String(right || "").trim() || "-";
  return a === b;
}

export function isClaimStageRowDirty(form: ClaimStageForm, snapshot: DealStageSnapshot | null | undefined): boolean {
  const original = snapshot || emptyStageSnapshot();
  return !sameStageChoice(form.stage, original.stage) || !sameSituationalChoice(form.situational, original.situational);
}

export function parseSituational(label: string): { status: string; code: string } {
  const text = String(label || "").trim();
  if (!text || text === "-") return { status: "", code: "" };
  const match = text.match(/^(.*?)\s*\[([^\]]+)\]\s*$/);
  if (match) return { status: match[1].trim(), code: match[2].trim() };
  return { status: text, code: "" };
}

export function todayIsoDate(from = new Date()): string {
  const year = from.getFullYear();
  const month = String(from.getMonth() + 1).padStart(2, "0");
  const day = String(from.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

export function currentTimeAmPm(from = new Date()): string {
  let hours = from.getHours();
  const minutes = String(from.getMinutes()).padStart(2, "0");
  const seconds = String(from.getSeconds()).padStart(2, "0");
  const suffix = hours >= 12 ? "PM" : "AM";
  hours = hours % 12 || 12;
  return `${String(hours).padStart(2, "0")}:${minutes}:${seconds} ${suffix}`;
}

export function expectedClosureMonths(from = new Date()): string[] {
  const months: string[] = [];
  for (let index = 0; index < 12; index += 1) {
    const date = new Date(from.getFullYear(), from.getMonth() + index, 1);
    months.push(date.toLocaleString("en-US", { month: "long", year: "numeric" }));
  }
  return months;
}

export function validateClaimStageForm(form: ClaimStageForm): string[] {
  const errors: string[] = [];
  if (!isClaimStage(form.stage)) errors.push("Select a Claim Stage.");
  if (notesRequiredFor(form.situational)) {
    const notes = String(form.notes || "").trim();
    if (!notes) errors.push("Add Notes");
    else if (notes.length < 10) errors.push("Minimum character requirement for the Notes field is 10 characters");
  }
  if (form.stage === "Approved" && form.confidenceLevel === "Yes") {
    if (!String(form.expectedClosureMonth || "").trim()) errors.push("Specify Expected Closure Month.");
    if (!String(form.confidenceDate || "").trim()) errors.push("Specify Confidence Date.");
    if (!selectedConfidencePercent(form.confidencePercent)) errors.push("Specify Confidence %.");
  }
  if (
    isClaimStage(form.stage) &&
    !isBlankSituational(form.situational) &&
    !lookupStageMapping(form.stage, form.situational)
  ) {
    errors.push("This Claim Stage and Situational Status combination has no StageMapping.");
  }
  return errors;
}

export function validateClaimStageRows(
  rows: Array<{ number: string; form: ClaimStageForm; dealId?: string | null }>,
): string[] {
  const work = (rows || []).filter((row) => row.dealId);
  if (!work.length) return ["No resolved Deal ids. Claims without a Deal are skipped."];
  const errors: string[] = [];
  for (const row of work) {
    for (const error of validateClaimStageForm(row.form)) {
      errors.push(`${row.number}: ${error}`);
    }
  }
  return errors;
}

/** Deal fields from Creator submit + StageMapping. */
export function buildDealUpdateFields(
  form: ClaimStageForm,
  options: { updatedBy?: string; utsPid?: string },
): Record<string, unknown> {
  if (!isClaimStage(form.stage)) return {};
  const blankSit = isBlankSituational(form.situational);
  const mapping = lookupStageMapping(form.stage, blankSit ? "-" : form.situational);
  if (!mapping && !blankSit) return {};
  const situational = blankSit ? { status: "", code: "" } : parseSituational(form.situational);
  const today = todayIsoDate();
  const fields: Record<string, unknown> = {
    Claim_Stage: form.stage,
    new_situational_status: blankSit ? "" : situational.status,
    new_situational_status_code: blankSit ? "" : situational.code,
    claim_situational_status_code: blankSit ? "" : mapping?.claim_situational_status_code || "",
    claim_situational_status_code_definition: blankSit ? "" : mapping?.claim_situational_status_code_definition || "",
    suspense_process_type: mapping?.suspense_process_type || "",
    suspense_process_type_definition: mapping?.suspense_process_type_definition || "",
    suspense_party_responder: mapping?.suspense_party_responder || "",
    suspense_party_responder_definition: mapping?.suspense_party_responder_definition || "",
    new_suspense_party_responder: mapping?.new_suspense_party_responder || "",
  };
  if (options.updatedBy) fields.Updated_By = options.updatedBy;
  if (options.utsPid) fields.uts_pid = options.utsPid;

  if (mapping?.inSuspense === "yes") {
    fields.in_suspense = true;
    fields.suspense_start_date = today;
    fields.suspense_end_date = null;
  } else {
    fields.in_suspense = false;
    fields.suspense_end_date = today;
    fields.suspense_start_date = null;
  }

  if (form.stage === "Declined" && situational.code === "PAP") {
    fields.suspense_party_responder = "";
    fields.suspense_party_responder_definition = "";
    fields.new_suspense_party_responder = "";
  }

  if (form.stage === "Acknowledged") {
    fields.carrier_acknowledgement_date = today;
    if (form.carrierClaimNumber.trim()) fields.carrier_claim_number = form.carrierClaimNumber.trim();
  } else if (form.stage === "Approved") {
    fields.Approved_for_payment_date = today;
    const confidencePercent = selectedConfidencePercent(form.confidencePercent);
    if (form.confidenceLevel === "Yes" && confidencePercent) {
      fields.Confidence = confidencePercent;
    }
  } else if (form.stage === "Pending Close") {
    fields.Pending_Close_Date = today;
  } else if (form.stage === "Resubmitted") {
    fields.resubmission_date = today;
  } else if (form.stage === "Sent") {
    fields.claim_emailed_to_carrier = "True";
    fields.claim_emailed_to_carrier_date = today;
    fields.claim_emailed_to_carrier_time = currentTimeAmPm();
  }

  return fields;
}

export function resolvedClaims(claims: ClaimLink[]): ClaimLink[] {
  return (claims || []).filter((claim) => Boolean(claim.dealId));
}

export function unresolvedClaims(claims: ClaimLink[]): ClaimLink[] {
  return (claims || []).filter((claim) => !claim.dealId);
}

export function buildConfidenceChangeFields(
  form: ClaimStageForm,
  dealId: string,
  options: { ownerId?: string; comments?: string },
): Record<string, unknown> | null {
  if (form.stage !== "Approved" || form.confidenceLevel !== "Yes") return null;
  const confidencePercent = selectedConfidencePercent(form.confidencePercent);
  if (!confidencePercent) return null;
  const fields: Record<string, unknown> = {
    Name: confidencePercent,
    Date: form.confidenceDate.trim(),
    Expected_Closure_Month: form.expectedClosureMonth.trim(),
    Claim: dealId,
  };
  if (options.ownerId) fields.Owner = options.ownerId;
  if (options.comments) fields.Comments = options.comments;
  return fields;
}
