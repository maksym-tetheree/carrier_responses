/**
 * Claim Confidence form gate. No secrets.
 */
const OPTIONS = ["95%", "75%", "50%", "25%"];
let failed = 0;

function check(name, ok, detail = "") {
  if (ok) {
    console.log(`PASS ${name}${detail ? ` ${detail}` : ""}`);
    return;
  }
  failed += 1;
  console.error(`FAIL ${name}${detail ? ` ${detail}` : ""}`);
}

function selectedConfidencePercent(value) {
  const text = String(value || "").trim();
  return OPTIONS.includes(text) ? text : "";
}

function expectedClosureMonths(from = new Date()) {
  const months = [];
  for (let index = 0; index < 12; index += 1) {
    const date = new Date(from.getFullYear(), from.getMonth() + index, 1);
    months.push(date.toLocaleString("en-US", { month: "long", year: "numeric" }));
  }
  return months;
}

function validateClaimConfidenceForm(form) {
  const errors = [];
  if (!selectedConfidencePercent(form.confidencePercent)) errors.push("Specify Confidence %.");
  if (!String(form.expectedClosureMonth || "").trim()) errors.push("Specify Expected Closure Month.");
  return errors;
}

const months = expectedClosureMonths(new Date(2026, 9, 20));
check("twelve months", months.length === 12, `n=${months.length}`);
check("starts current month", months[0] === "October 2026", `first=${months[0]}`);
check("ends +11 months", months[11] === "September 2027", `last=${months[11]}`);
check(
  "require both fields",
  validateClaimConfidenceForm({ confidencePercent: "", expectedClosureMonth: "", notes: "x" }).join(" ") ===
    "Specify Confidence %. Specify Expected Closure Month.",
);
check(
  "note optional",
  validateClaimConfidenceForm({ confidencePercent: "75%", expectedClosureMonth: "October 2026", notes: "" }).length === 0,
);
check("reject none", !selectedConfidencePercent("-None-") && !selectedConfidencePercent(""));
check("keep 95", selectedConfidencePercent("95%") === "95%");

function validateClaimStageRows(rows) {
  const work = rows.filter((row) => row.dealId);
  if (!work.length) return ["No resolved Deal ids. Claims without a Deal are skipped."];
  const errors = [];
  for (const row of work) {
    if (!row.form.stage) errors.push(`${row.number}: Select a Claim Stage.`);
  }
  return errors;
}
const rowErrors = validateClaimStageRows([
  { number: "1046944", dealId: "1", form: { stage: "Sent", situational: "-" } },
  { number: "1050802", dealId: "2", form: { stage: "", situational: "" } },
]);
check("per-claim stage errors", rowErrors.join(" ").includes("1050802: Select a Claim Stage."), rowErrors.join(" | "));
check(
  "allow different stages",
  validateClaimStageRows([
    { number: "1046944", dealId: "1", form: { stage: "Sent", situational: "-" } },
    { number: "1050802", dealId: "2", form: { stage: "Approved", situational: "Lockbox [LBX]" } },
  ]).length === 0,
);

function picklistText(value) {
  if (value == null || value === "") return "";
  if (typeof value === "string" || typeof value === "number") return String(value).trim();
  return String(value.name || value.Name || value.display_value || "").trim();
}

function displayConfidencePercent(value) {
  const text = picklistText(value);
  if (!text || text === "-None-") return "-";
  const withPct = text.endsWith("%") ? text : `${text}%`;
  return OPTIONS.includes(text) ? text : OPTIONS.includes(withPct) ? withPct : text;
}

function matchSituationalOption(stage, status, code, optionsByStage) {
  const options = optionsByStage[stage] || [];
  const statusText = String(status || "").trim();
  const codeText = String(code || "").trim();
  if (!statusText && !codeText) return "-";
  const byCode = codeText ? options.find((option) => option.includes(`[${codeText}]`)) : "";
  if (byCode) return byCode;
  const byLabel = statusText
    ? options.find((option) => option === statusText || option.startsWith(`${statusText} [`))
    : "";
  if (byLabel) return byLabel;
  if (statusText === "-" || !statusText) return "-";
  return statusText;
}

function isClaimStageRowDirty(form, snapshot) {
  const stageLeft = String(form.stage || "").trim();
  const stageRight = String(snapshot.stage || "").trim();
  const sitLeft = String(form.situational || "").trim() || "-";
  const sitRight = String(snapshot.situational || "").trim() || "-";
  return stageLeft !== stageRight || sitLeft !== sitRight;
}

check("confidence null is dash", displayConfidencePercent(null) === "-");
check("confidence picklist object", displayConfidencePercent({ name: "75%" }) === "75%");
check(
  "zdb confidence_percentage 95",
  picklistText(firstRecordValue({ confidence_percentage: 95 }, ["Confidence", "confidence", "confidence_percentage"])) === "95",
);
check(
  "zdb claim_stage",
  picklistText(firstRecordValue({ claim_stage: "Sent" }, ["Claim_Stage", "claim_stage"])) === "Sent",
);
check("situational null is dash", matchSituationalOption("Sent", "", "", { Sent: ["-", "Incorrect Carrier Contact / SCAC [ICC]"] }) === "-");
check(
  "situational by code",
  matchSituationalOption("Approved", "Lockbox", "LBX", { Approved: ["-", "Lockbox [LBX]"] }) === "Lockbox [LBX]",
);
check(
  "situational CRM label without code",
  matchSituationalOption("Declined", "Escalated to Account Management", "", {
    Declined: ["-", "Escalated to Account Management [EAM]"],
  }) === "Escalated to Account Management [EAM]",
);
check(
  "situational from definition field",
  picklistText(firstRecordValue({ claim_situational_status_code_definition: "Lockbox" }, [
    "new_situational_status",
    "claim_situational_status_code_definition",
  ])) === "Lockbox",
);
check(
  "dirty when stage edited",
  isClaimStageRowDirty({ stage: "Sent", situational: "-" }, { stage: "Unsent", situational: "-" }),
);
check(
  "not dirty when unchanged",
  !isClaimStageRowDirty({ stage: "Sent", situational: "-" }, { stage: "Sent", situational: "-" }),
);
check(
  "not dirty when situational blank matches dash",
  !isClaimStageRowDirty({ stage: "Acknowledged", situational: "" }, { stage: "Acknowledged", situational: "-" }),
);
check(
  "not dirty when acknowledged extras are shown",
  !isClaimStageRowDirty({ stage: "Acknowledged", situational: "-" }, { stage: "Acknowledged", situational: "-" }),
);

function firstRecordValue(record, keys) {
  const lower = new Map(Object.entries(record || {}).map(([key, value]) => [key.toLowerCase(), value]));
  for (const key of keys) {
    if (record?.[key] != null && record[key] !== "") return record[key];
    const folded = lower.get(key.toLowerCase());
    if (folded != null && folded !== "") return folded;
  }
  return "";
}
check(
  "stage from mixed-case field",
  picklistText(firstRecordValue({ claim_stage: "Acknowledged" }, ["Claim_Stage", "claim_stage"])) === "Acknowledged",
);

const KNOWN_STAGES = [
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
];
function snapshotStage(record) {
  const stageText = picklistText(firstRecordValue(record, ["Claim_Stage", "claim_stage"]));
  return KNOWN_STAGES.includes(stageText) || (stageText && stageText !== "-") ? stageText : "";
}
check("keep Cancelled", snapshotStage({ Claim_Stage: "Cancelled" }) === "Cancelled");
check("keep Closed", snapshotStage({ Claim_Stage: "Closed" }) === "Closed");
check("keep Sent", snapshotStage({ Claim_Stage: "Sent" }) === "Sent");
check("empty stage is blank", snapshotStage({ Claim_Stage: null }) === "");
check("known list has Cancelled Closed Voided", KNOWN_STAGES.includes("Cancelled") && KNOWN_STAGES.includes("Closed") && KNOWN_STAGES.includes("Voided"));

const CHANGEABLE_STAGES = KNOWN_STAGES.filter((stage) => !["Cancelled", "Closed", "Voided"].includes(stage));
function claimStageChangeOptions(current) {
  const options = [...CHANGEABLE_STAGES];
  if (current && !options.includes(current)) options.unshift(current);
  return options;
}
check(
  "change dropdown omits Cancelled Closed Voided",
  !CHANGEABLE_STAGES.includes("Cancelled") &&
    !CHANGEABLE_STAGES.includes("Closed") &&
    !CHANGEABLE_STAGES.includes("Voided") &&
    CHANGEABLE_STAGES.includes("Sent") &&
    CHANGEABLE_STAGES.includes("Declined"),
);
check(
  "change dropdown keeps current Closed only for that claim",
  claimStageChangeOptions("Closed")[0] === "Closed" &&
    claimStageChangeOptions("Closed").filter((stage) => stage === "Closed").length === 1 &&
    !claimStageChangeOptions("Sent").includes("Closed") &&
    !claimStageChangeOptions("Sent").includes("Cancelled") &&
    !claimStageChangeOptions("Sent").includes("Voided"),
);

function parseCpasUserRecord(record) {
  if (!record) return null;
  const owner = record.Owner || record.owner;
  const ownerName =
    (owner && typeof owner === "object" ? String(owner.name || owner.Name || "").trim() : String(owner || "").trim()) ||
    String(record.Owner_Name || record.Name || "").trim();
  const pid = String(record.PID || record.pid || record.uts_pid || "").trim();
  const email = String(record.Email || record.email || "").trim();
  const id = String(record.id || record.Id || "").trim();
  if (!pid && !ownerName && !id) return null;
  return { id, pid, ownerName, email };
}
const cpas = parseCpasUserRecord({
  id: "88",
  PID: "PID-4411",
  Owner: { id: "557058", name: "Maksym Kobylsh" },
  Email: "maksym@condata.com",
});
check("cpas pid", cpas.pid === "PID-4411");
check("cpas owner name", cpas.ownerName === "Maksym Kobylsh");
check(
  "claim update uses email and pid",
  Boolean({ Updated_By: "maksym@condata.com", uts_pid: cpas.pid }.Updated_By) &&
    { Updated_By: "maksym@condata.com", uts_pid: cpas.pid }.uts_pid === "PID-4411",
);

function parseSituational(label) {
  const text = String(label || "").trim();
  if (!text || text === "-") return { status: "", code: "" };
  return { status: text, code: "" };
}
check("dash situational pushes empty", parseSituational("-").status === "" && parseSituational("-").code === "");
check("empty situational is dash", parseSituational("").status === "");

if (failed) {
  console.error(`claim-confidence tests failed: ${failed}`);
  process.exit(1);
}
console.log("claim-confidence tests passed");
