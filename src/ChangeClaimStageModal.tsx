import { useEffect, useMemo, useRef, useState, type FormEvent } from "react";
import {
  claimStageChangeOptions,
  CONFIDENCE_PERCENT_OPTIONS,
  buildConfidenceChangeFields,
  buildDealUpdateFields,
  defaultSituationalFor,
  emptyStageSnapshot,
  expectedClosureMonths,
  hasExtraStageFields,
  isClaimStage,
  isClaimStageRowDirty,
  notesRequiredFor,
  isBlankSituational,
  selectedConfidencePercent,
  resolvedClaims,
  situationalOptionsFor,
  snapshotFromDealRecord,
  todayIsoDate,
  unresolvedClaims,
  validateClaimStageRows,
  type ClaimStage,
  type ClaimStageForm,
  type ClaimStageResult,
  type DealStageSnapshot,
} from "./claimStage";
import { lookupStageMapping } from "./stageMapping";
import { resolveClaims } from "./deals";
import type { ClaimLink } from "./types";
import { getZdbClaimStageSnapshots } from "./zdb";
import {
  beginStageSubmitSession,
  checkClaimsInSyncQueue,
  claimUpdaterFields,
  formatUnknownError,
  insertConfidenceChange,
  insertDealNote,
  updateDealRecord,
  type ZohoCrmUser,
} from "./zoho";

type Props = {
  claims: ClaimLink[];
  user: ZohoCrmUser | null;
  onClose: () => void;
  onSuccess: () => void;
};

const EMPTY_FORM: ClaimStageForm = {
  stage: "",
  situational: "",
  carrierClaimNumber: "",
  confidenceLevel: "",
  confidencePercent: "",
  expectedClosureMonth: "",
  confidenceDate: todayIsoDate(),
  notes: "",
};

function emptyForm(): ClaimStageForm {
  return { ...EMPTY_FORM, confidenceDate: todayIsoDate() };
}

function formFromSnapshot(snapshot: DealStageSnapshot): ClaimStageForm {
  const confidencePercent = selectedConfidencePercent(snapshot.confidence);
  return {
    ...emptyForm(),
    stage: snapshot.stage,
    situational: snapshot.situational || "-",
    carrierClaimNumber: snapshot.carrierClaimNumber || "",
    confidenceLevel: snapshot.stage === "Approved" && confidencePercent ? "Yes" : "",
    confidencePercent: snapshot.stage === "Approved" ? confidencePercent : "",
    expectedClosureMonth: snapshot.expectedClosureMonth || "",
    confidenceDate: snapshot.confidenceDate || todayIsoDate(),
  };
}

function formsFromSnapshots(
  claims: ClaimLink[],
  snapshots: Record<string, DealStageSnapshot>,
): Record<string, ClaimStageForm> {
  const next: Record<string, ClaimStageForm> = {};
  for (const claim of claims) next[claim.number] = formFromSnapshot(snapshots[claim.number] || emptyStageSnapshot());
  return next;
}

function applyStage(form: ClaimStageForm, next: string): ClaimStageForm {
  const stage = isClaimStage(next) ? next : "";
  return {
    ...form,
    stage: stage as ClaimStage | "",
    situational: defaultSituationalFor(stage),
    carrierClaimNumber: stage === "Acknowledged" ? form.carrierClaimNumber : "",
    confidenceLevel: stage === "Approved" ? form.confidenceLevel : "",
    confidencePercent: stage === "Approved" ? form.confidencePercent : "",
    expectedClosureMonth: stage === "Approved" ? form.expectedClosureMonth : "",
    confidenceDate: stage === "Approved" ? form.confidenceDate || todayIsoDate() : todayIsoDate(),
  };
}

export default function ChangeClaimStageModal({ claims, user, onClose, onSuccess }: Props) {
  const [forms, setForms] = useState<Record<string, ClaimStageForm>>({});
  const [snapshots, setSnapshots] = useState<Record<string, DealStageSnapshot>>({});
  const [claimRows, setClaimRows] = useState<ClaimLink[]>(claims);
  const [loadingDeals, setLoadingDeals] = useState(true);
  const [hydrated, setHydrated] = useState(false);
  const [saving, setSaving] = useState(false);
  const [formError, setFormError] = useState<string | null>(null);
  const [queueNote, setQueueNote] = useState<string | null>(null);
  const [results, setResults] = useState<ClaimStageResult[]>([]);
  const [panelClaim, setPanelClaim] = useState<string | null>(null);
  const months = useMemo(() => expectedClosureMonths(), []);
  const panelForm = panelClaim ? forms[panelClaim] || emptyForm() : null;
  const panelHasCarrier = panelForm?.stage === "Acknowledged";
  const panelHasConfidence = panelForm?.stage === "Approved";
  const panelHasConfidenceDetails = panelHasConfidence && panelForm?.confidenceLevel === "Yes";
  const resolved = useMemo(() => resolvedClaims(claimRows), [claimRows]);
  const unresolved = useMemo(() => unresolvedClaims(claimRows), [claimRows]);
  const dirtyClaims = useMemo(
    () => resolved.filter((claim) => isClaimStageRowDirty(forms[claim.number] || emptyForm(), snapshots[claim.number])),
    [forms, resolved, snapshots],
  );
  const canSubmit = hydrated && dirtyClaims.length > 0 && !saving && !loadingDeals;
  const claimKey = claims.map((claim) => claim.number).join(",");
  const claimsRef = useRef(claims);
  claimsRef.current = claims;

  useEffect(() => {
    let cancelled = false;
    const sourceClaims = claimsRef.current;
    setHydrated(false);
    setLoadingDeals(true);
    setFormError(null);
    setResults([]);
    setQueueNote(null);
    setPanelClaim(null);
    setClaimRows(sourceClaims);
    void (async () => {
      try {
        const lookedUp = await resolveClaims(
          sourceClaims.map((claim) => claim.number),
          { refresh: true },
        );
        const byNumber = new Map(lookedUp.map((claim) => [claim.number, claim]));
        const rows = sourceClaims.map((claim) => {
          const found = byNumber.get(claim.number);
          return found?.dealId ? { ...claim, ...found } : claim;
        });
        const records = await getZdbClaimStageSnapshots(rows.map((claim) => claim.number));
        if (cancelled) return;
        const next: Record<string, DealStageSnapshot> = {};
        for (const claim of rows) {
          next[claim.number] = snapshotFromDealRecord(records[claim.number] || null);
        }
        setClaimRows(rows);
        setSnapshots(next);
        setForms(formsFromSnapshots(rows, next));
        const firstExtra = rows.find((claim) => hasExtraStageFields(next[claim.number]?.stage || ""));
        setPanelClaim(firstExtra?.number || null);
        setHydrated(true);
      } catch (error) {
        if (!cancelled) setFormError(formatUnknownError(error));
      } finally {
        if (!cancelled) setLoadingDeals(false);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [claimKey]);

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape" && !saving) onClose();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose, saving]);

  function patchForm(claimNumber: string, patch: Partial<ClaimStageForm> | ((current: ClaimStageForm) => ClaimStageForm)) {
    setForms((current) => {
      const previous = current[claimNumber] || emptyForm();
      const next = typeof patch === "function" ? patch(previous) : { ...previous, ...patch };
      return { ...current, [claimNumber]: next };
    });
    setFormError(null);
  }

  async function onSubmit(event: FormEvent) {
    event.preventDefault();
    if (saving) return;
    const dirty = claimRows.filter((claim) =>
      Boolean(claim.dealId) && isClaimStageRowDirty(forms[claim.number] || emptyForm(), snapshots[claim.number]),
    );
    if (!dirty.length) {
      setFormError("No claim stage changes to save.");
      return;
    }
    const rows = dirty.map((claim) => ({
      number: claim.number,
      dealId: claim.dealId,
      form: forms[claim.number] || emptyForm(),
    }));
    const errors = validateClaimStageRows(rows);
    if (errors.length) {
      setFormError(errors.join(" "));
      return;
    }

    setSaving(true);
    setFormError(null);
    setQueueNote(null);
    setResults([]);
    beginStageSubmitSession();

    try {
      const numbers = claimRows.map((claim) => claim.number);
      const queue = await checkClaimsInSyncQueue(numbers);
      let blocked = new Set<string>();
      if (!queue.skipped && queue.inQueue.length) {
        blocked = new Set(queue.inQueue.map((value) => String(value).trim()));
        setQueueNote(
          `The following claims cannot be modified because a payment is incoming: ${queue.inQueue.join(", ")}.`,
        );
      }

      const updater = await claimUpdaterFields(user);
      const updatedBy = updater.Updated_By || user?.email || "";
      const nextResults: ClaimStageResult[] = unresolved.map((claim) => ({
        number: claim.number,
        dealId: null,
        ok: false,
        skipped: true,
        message: claim.searchError || "No Zoho Deal id — skipped.",
      }));

      for (const claim of dirty) {
        const dealId = String(claim.dealId || "");
        const form = forms[claim.number] || emptyForm();
        if (blocked.has(claim.number)) {
          nextResults.push({
            number: claim.number,
            dealId,
            ok: false,
            skipped: true,
            message: "In payment sync queue — not updated.",
          });
          continue;
        }
        const fields = buildDealUpdateFields(form, { updatedBy, utsPid: updater.uts_pid });
        if (
          !Object.keys(fields).length ||
          (!isBlankSituational(form.situational) && !lookupStageMapping(form.stage, form.situational))
        ) {
          nextResults.push({
            number: claim.number,
            dealId,
            ok: false,
            message: "This Claim Stage and Situational Status combination has no StageMapping.",
          });
          continue;
        }
        try {
          await updateDealRecord(dealId, fields, { claimNumber: claim.number });
          const noteContent = form.notes.trim();
          if (noteContent) {
            try {
              await insertDealNote(dealId, `Bulk Update Note - ${updatedBy || "unknown"}`, noteContent, user?.id);
            } catch (error) {
              console.warn("Notes insert skipped", error);
            }
          }
          const confidence = buildConfidenceChangeFields(form, dealId, {
            ownerId: user?.id,
            comments: noteContent,
          });
          if (confidence) {
            try {
              await insertConfidenceChange(confidence);
            } catch (error) {
              console.warn("Confidence_Changes insert skipped", error);
            }
          }
          nextResults.push({
            number: claim.number,
            dealId,
            ok: true,
            message: "Updated Claim Stage and situational status.",
          });
        } catch (error) {
          nextResults.push({
            number: claim.number,
            dealId,
            ok: false,
            message: formatUnknownError(error),
          });
        }
      }

      const work = nextResults.filter((item) => item.dealId);
      const allWorkOk = work.length > 0 && work.every((item) => item.ok);
      if (allWorkOk) {
        onSuccess();
        return;
      }
      setResults(nextResults.filter((item) => !item.ok && !item.skipped));
    } catch (error) {
      setFormError(formatUnknownError(error));
    } finally {
      setSaving(false);
    }
  }

  return (
    <div
      className="stage-modal-backdrop"
      role="presentation"
      onClick={() => {
        if (!saving) onClose();
      }}
    >
      <div
        className={`stage-modal${hydrated ? " stage-modal-rows" : ""}${panelClaim ? " has-edit-panel" : ""}`}
        role="dialog"
        aria-modal="true"
        aria-labelledby="stage-modal-title"
        onClick={(event) => event.stopPropagation()}
      >
        <h2 id="stage-modal-title">Change Claim(s) Stage</h2>
        {!hydrated ? (
          <div className="stage-modal-loading" role="status" aria-live="polite">
            {loadingDeals && <div className="spinner" aria-hidden="true" />}
            <p>{loadingDeals ? "Loading current claim stages..." : "Could not load current claim stages."}</p>
            {formError && <p className="stage-modal-error">{formError}</p>}
            <div className="stage-modal-actions">
              <button type="button" className="stage-cancel" onClick={onClose}>
                Cancel
              </button>
            </div>
          </div>
        ) : (
          <>
        <p className="stage-modal-lead">Update each claim separately to a different stage and situational status.</p>

        {unresolved.length > 0 && (
          <p className="stage-modal-warn">
            {unresolved.map((claim) => claim.number).join(", ")} will be skipped (no Deal id).
          </p>
        )}

        <form className="stage-modal-form" onSubmit={(event) => void onSubmit(event)}>
          <div className={`stage-modal-split${panelClaim ? " has-panel" : ""}`}>
          <div className="stage-claim-table-wrap">
            <table className="stage-claim-table">
              <thead>
                <tr>
                  <th>Claim</th>
                  <th className="stage-col-stage">Claim Stage</th>
                  <th className="stage-col-sit">Situational Status</th>
                  <th className="stage-col-confidence">Confidence %</th>
                  <th className="stage-col-notes">Notes</th>
                </tr>
              </thead>
              <tbody>
                {claimRows.map((claim) => {
                  const form = forms[claim.number] || emptyForm();
                  const snapshot = snapshots[claim.number] || emptyStageSnapshot();
                  const dirty = isClaimStageRowDirty(form, snapshot);
                  const disabled = saving || loadingDeals || !claim.dealId;
                  const situationalOptions = situationalOptionsFor(form.stage);
                  const situationalValue = form.situational || "-";
                  const situationalChoices = situationalOptions.includes(situationalValue)
                    ? situationalOptions
                    : [situationalValue, ...situationalOptions];
                  const stageChoices = claimStageChangeOptions(form.stage);
                  const extra = hasExtraStageFields(form.stage);
                  const notesNeeded = notesRequiredFor(form.situational);
                  return (
                      <tr
                        key={claim.number}
                        className={`stage-claim-row${extra ? " has-extra" : ""}${dirty ? " dirty" : ""}${panelClaim === claim.number ? " active" : ""}${claim.dealId ? "" : " unresolved"}`}
                        onClick={() => setPanelClaim(extra ? claim.number : null)}
                      >
                        <td className="stage-claim-number">
                          <strong>{claim.number}</strong>
                          {!claim.dealId && <em> unresolved</em>}
                        </td>
                        <td className="stage-col-stage">
                          <select
                            value={form.stage}
                            aria-label={`Claim Stage ${claim.number}`}
                            onChange={(event) => {
                              const next = applyStage(form, event.target.value);
                              patchForm(claim.number, next);
                              if (hasExtraStageFields(next.stage)) setPanelClaim(claim.number);
                              else if (panelClaim === claim.number) setPanelClaim(null);
                            }}
                            disabled={disabled}
                          >
                            <option value="">-</option>
                            {stageChoices.map((stage) => (
                              <option key={stage} value={stage}>
                                {stage}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td className="stage-col-sit">
                          <select
                            value={situationalValue}
                            aria-label={`Situational Status ${claim.number}`}
                            onChange={(event) => patchForm(claim.number, { situational: event.target.value })}
                            disabled={disabled || !form.stage}
                          >
                            {!situationalChoices.includes("-") && <option value="-">-</option>}
                            {situationalChoices.map((option) => (
                              <option key={option} value={option}>
                                {option}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td className="stage-col-confidence">
                          <span className="stage-confidence-value">{snapshot.confidence || "-"}</span>
                        </td>
                        <td className="stage-col-notes">
                          <textarea
                            rows={1}
                            value={form.notes}
                            aria-label={`Notes ${claim.number}`}
                            placeholder={notesNeeded ? "Required, min 10 characters" : ""}
                            onChange={(event) => patchForm(claim.number, { notes: event.target.value })}
                            disabled={disabled}
                          />
                        </td>
                      </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          {panelClaim && panelForm && (
            <aside className="stage-edit-panel" aria-label={`Edit extra fields ${panelClaim}`}>
              <div className="stage-edit-panel-head">
                <div>
                  <strong className="stage-claim-extra-claim">{panelClaim}</strong>
                  <span>Extra fields</span>
                </div>
                <button type="button" className="stage-edit-panel-close" aria-label="Close panel" onClick={() => setPanelClaim(null)}>
                  ×
                </button>
              </div>
              <div className="stage-claim-extra-box">
              {panelHasCarrier && (
                <label className="stage-field">
                  <span>Carrier Claim Number</span>
                  <input
                    className="stage-extra-control"
                    type="text"
                    value={panelForm.carrierClaimNumber}
                    onChange={(event) => patchForm(panelClaim, { carrierClaimNumber: event.target.value })}
                    disabled={saving || loadingDeals}
                    autoComplete="off"
                  />
                </label>
              )}
              {panelHasConfidence && (
                <label className="stage-field">
                  <span>Confidence level</span>
                  <select
                    value={panelForm.confidenceLevel}
                    onChange={(event) =>
                      patchForm(panelClaim, {
                        confidenceLevel:
                          event.target.value === "Yes" || event.target.value === "No" ? event.target.value : "",
                      })
                    }
                    disabled={saving || loadingDeals}
                  >
                    <option value="">Select</option>
                    <option value="Yes">Yes</option>
                    <option value="No">No</option>
                  </select>
                </label>
              )}
              {panelHasConfidenceDetails && (
                <>
                  <label className="stage-field">
                    <span>Confidence %</span>
                    <select
                      value={panelForm.confidencePercent}
                      onChange={(event) => patchForm(panelClaim, { confidencePercent: event.target.value })}
                      disabled={saving || loadingDeals}
                    >
                      <option value="">-None-</option>
                      {CONFIDENCE_PERCENT_OPTIONS.map((option) => (
                        <option key={option} value={option}>
                          {option}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="stage-field">
                    <span>Expected Closure Month</span>
                    <select
                      value={panelForm.expectedClosureMonth}
                      onChange={(event) => patchForm(panelClaim, { expectedClosureMonth: event.target.value })}
                      disabled={saving || loadingDeals}
                    >
                      <option value="">Select month</option>
                      {months.map((month) => (
                        <option key={month} value={month}>
                          {month}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="stage-field">
                    <span>Confidence Date</span>
                    <input
                      type="date"
                      value={panelForm.confidenceDate}
                      onChange={(event) => patchForm(panelClaim, { confidenceDate: event.target.value })}
                      disabled={saving || loadingDeals}
                    />
                  </label>
                </>
              )}
              </div>
            </aside>
          )}
          </div>

          {formError && <p className="stage-modal-error">{formError}</p>}
          {queueNote && <p className="stage-modal-warn">{queueNote}</p>}

          {results.length > 0 && (
            <ul className="stage-results">
              {results.map((item) => (
                <li key={item.number} className={item.ok ? "ok" : "err"}>
                  <strong>{item.number}</strong>
                  {item.skipped ? " skipped: " : item.ok ? ": " : " error: "}
                  {item.message}
                </li>
              ))}
            </ul>
          )}

          <div className="stage-modal-actions">
            <button type="button" className="stage-cancel" disabled={saving} onClick={onClose}>
              Cancel
            </button>
            <button type="submit" className="stage-submit" disabled={!canSubmit}>
              {saving ? "Saving…" : "Submit"}
            </button>
          </div>
        </form>
          </>
        )}
      </div>
    </div>
  );
}
