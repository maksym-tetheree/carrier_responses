import { useEffect, useMemo, useState, type FormEvent } from "react";
import {
  CONFIDENCE_PERCENT_OPTIONS,
  buildClaimConfidenceChangeFields,
  buildClaimConfidenceDealFields,
  expectedClosureMonths,
  resolvedClaims,
  unresolvedClaims,
  validateClaimConfidenceForm,
  type ClaimConfidenceForm,
  type ClaimStageResult,
} from "./claimStage";
import type { ClaimLink } from "./types";
import { formatUnknownError, insertConfidenceChange, insertDealNote, updateDealRecord, type ZohoCrmUser } from "./zoho";

type Props = {
  claims: ClaimLink[];
  user: ZohoCrmUser | null;
  onClose: () => void;
  onSuccess: () => void;
};

const EMPTY_FORM: ClaimConfidenceForm = {
  confidencePercent: "",
  expectedClosureMonth: "",
  notes: "",
};

export default function ClaimConfidenceModal({ claims, user, onClose, onSuccess }: Props) {
  const [form, setForm] = useState<ClaimConfidenceForm>(EMPTY_FORM);
  const [saving, setSaving] = useState(false);
  const [formError, setFormError] = useState<string | null>(null);
  const [results, setResults] = useState<ClaimStageResult[]>([]);
  const months = useMemo(() => expectedClosureMonths(), []);
  const resolved = useMemo(() => resolvedClaims(claims), [claims]);
  const unresolved = useMemo(() => unresolvedClaims(claims), [claims]);
  const canSubmit = resolved.length > 0 && !saving;

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape" && !saving) onClose();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose, saving]);

  async function onSubmit(event: FormEvent) {
    event.preventDefault();
    if (!canSubmit) return;
    const errors = validateClaimConfidenceForm(form);
    if (errors.length) {
      setFormError(errors[0]);
      return;
    }
    const fields = buildClaimConfidenceDealFields(form);
    if (!Object.keys(fields).length) {
      setFormError("Specify Confidence %.");
      return;
    }
    setSaving(true);
    setFormError(null);
    setResults([]);
    const noteContent = form.notes.trim();
    const noteTitle = `Bulk Update Note - ${user?.email || "unknown"}`;
    const nextResults: ClaimStageResult[] = unresolved.map((claim) => ({
      number: claim.number,
      dealId: null,
      ok: false,
      skipped: true,
      message: claim.searchError || "No Zoho Deal id — skipped.",
    }));
    try {
      for (const claim of resolved) {
        const dealId = String(claim.dealId || "");
        try {
          await updateDealRecord(dealId, fields, { claimNumber: claim.number });
          if (noteContent) {
            try {
              await insertDealNote(dealId, noteTitle, noteContent, user?.id);
            } catch (error) {
              console.warn("Notes insert skipped", error);
            }
          }
          const confidence = buildClaimConfidenceChangeFields(form, dealId, {
            ownerId: user?.id,
            comments: noteContent,
          });
          if (confidence) {
            await insertConfidenceChange(confidence);
          }
          nextResults.push({
            number: claim.number,
            dealId,
            ok: true,
            message: "Updated.",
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
      if (work.length > 0 && work.every((item) => item.ok)) {
        onSuccess();
        return;
      }
      setResults(nextResults.filter((item) => !item.ok));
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
        className="stage-modal confidence-modal"
        role="dialog"
        aria-modal="true"
        aria-labelledby="confidence-modal-title"
        onClick={(event) => event.stopPropagation()}
      >
        <h2 id="confidence-modal-title">Claim Confidence</h2>
        <p className="stage-modal-lead">Set confidence and expected closure for the claims on this email.</p>

        <div className="stage-claim-list" aria-label="Claim numbers from the email">
          {claims.map((claim) => (
            <span
              key={claim.number}
              className={`stage-claim-chip${claim.dealId ? "" : " unresolved"}`}
              title={claim.dealId ? `Deal ${claim.dealId}` : claim.searchError || "No Deal id"}
            >
              {claim.number}
              {!claim.dealId && <em> unresolved</em>}
            </span>
          ))}
        </div>
        {unresolved.length > 0 && (
          <p className="stage-modal-warn">
            {unresolved.map((claim) => claim.number).join(", ")} will be skipped (no Deal id).
          </p>
        )}

        <form className="stage-modal-form" onSubmit={(event) => void onSubmit(event)}>
          <label className="stage-field">
            <span>Confidence % *</span>
            <select
              value={form.confidencePercent}
              onChange={(event) => setForm((current) => ({ ...current, confidencePercent: event.target.value }))}
              disabled={saving}
              required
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
            <span>Expected Closure Month *</span>
            <select
              value={form.expectedClosureMonth}
              onChange={(event) => setForm((current) => ({ ...current, expectedClosureMonth: event.target.value }))}
              disabled={saving}
              required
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
            <span>Add Custom Note</span>
            <textarea
              rows={5}
              value={form.notes}
              onChange={(event) => setForm((current) => ({ ...current, notes: event.target.value }))}
              disabled={saving}
            />
          </label>

          {formError && <p className="stage-modal-error">{formError}</p>}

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
      </div>
    </div>
  );
}
