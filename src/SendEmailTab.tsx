import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import * as api from "./api";
import { fileToReplyAttachment } from "./attach";
import { DEFAULT_GRAPH_MAILBOX } from "./config";
import { formatListDate, formatRecipientAddresses, parseEmailList, recipientsFromText } from "./format";
import type { CarrierContactRow } from "./carrierContacts";
import { loadCarrierContactsForClaims } from "./carrierContacts";
import {
  assertSingleCarrier,
  bodyPlainToSendHtml,
  defaultSubject,
  formatUsdAmount,
  lookupSendEmailClaims,
  parseClaimNumbersInput,
  singleCarrierLabel,
  totalOpenAmountUsd,
  type SendEmailClaimRow,
} from "./sendEmailClaims";
import {
  loadDefaultClaimPdfAttachments,
  type DefaultClaimPdfLoadResult,
  type SendEmailAttachmentRow,
} from "./sendEmailAttachments";
import { buildSendReplyToRecipients, formatSendReplyToLine } from "./replyTo";
import { buildCondataSignatureHtml } from "./signature";
import type { GraphMessage, Recipient } from "./types";
import { fetchCrmUserSignatureById, formatUnknownError, updateFollowUpDateForDeals, type ZohoCrmUser } from "./zoho";

type WizardStep = 1 | 2 | 3 | 4;
type SendSidebarView = "drafts" | "sent";

type SelectedRecipient = CarrierContactRow & { slot: "to" | "cc"; selected: boolean };

const STEPS: { id: WizardStep; label: string }[] = [
  { id: 1, label: "Enter claim numbers" },
  { id: 2, label: "Review claim details" },
  { id: 3, label: "Select recipients" },
  { id: 4, label: "Review & send" },
];

function isPdfAttachmentName(name: string, contentType?: string): boolean {
  const type = String(contentType || "").toLowerCase();
  if (type.includes("pdf")) return true;
  return /\.pdf$/i.test(String(name || "").trim());
}

function openAttachmentPreview(file: SendEmailAttachmentRow): void {
  const raw = String(file.contentBytes || "").replace(/\s+/g, "");
  if (!raw) return;
  try {
    const binary = atob(raw);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
    const mime = file.contentType || (isPdfAttachmentName(file.name) ? "application/pdf" : "application/octet-stream");
    const blob = new Blob([bytes], { type: mime });
    const url = URL.createObjectURL(blob);
    const opened = window.open(url, "_blank", "noopener,noreferrer");
    if (!opened) {
      const link = document.createElement("a");
      link.href = url;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      link.download = file.name || "attachment";
      link.click();
    }
    window.setTimeout(() => URL.revokeObjectURL(url), 120_000);
  } catch (error) {
    console.warn("attachment preview failed", file.name, error);
  }
}

type Props = {
  mailbox: string;
  user: ZohoCrmUser | null;
  onSent?: (message?: GraphMessage) => void;
};

function replyToFromUserLine(user: ZohoCrmUser | null, mailbox: string, replyToLine: string): Recipient[] {
  const fromLine = recipientsFromText(replyToLine);
  if (fromLine.length) return fromLine;
  return buildSendReplyToRecipients(user, mailbox);
}

function stepState(current: WizardStep, step: WizardStep): "complete" | "active" | "pending" {
  if (step < current) return "complete";
  if (step === current) return "active";
  return "pending";
}

function formatSelectedRecipientsLine(rows: SelectedRecipient[], slot: "to" | "cc"): string {
  return rows
    .filter((row) => row.selected && row.slot === slot && row.email)
    .map((row) => {
      const email = row.email.trim();
      const name = row.name.trim();
      if (name && name.toLowerCase() !== email.toLowerCase()) return `${name} <${email}>`;
      return email;
    })
    .join(", ");
}

export default function SendEmailTab({ mailbox, user, onSent }: Props) {
  const [step, setStep] = useState<WizardStep>(1);
  const [claimInput, setClaimInput] = useState("");
  const [addClaimInput, setAddClaimInput] = useState("");
  const [rows, setRows] = useState<SendEmailClaimRow[]>([]);
  const [lookupError, setLookupError] = useState<string | null>(null);
  const [lookupBusy, setLookupBusy] = useState(false);
  const [carrierError, setCarrierError] = useState<string | null>(null);
  const [contacts, setContacts] = useState<CarrierContactRow[]>([]);
  const [contactsBusy, setContactsBusy] = useState(false);
  const [contactsError, setContactsError] = useState<string | null>(null);
  const [resolvedAccountId, setResolvedAccountId] = useState("");
  const [contactSearch, setContactSearch] = useState("");
  const [selectedRecipients, setSelectedRecipients] = useState<SelectedRecipient[]>([]);
  const [composeTo, setComposeTo] = useState("");
  const [composeCc, setComposeCc] = useState("");
  const [subject, setSubject] = useState("");
  const [replyToLine, setReplyToLine] = useState("");
  const [bodyPlain, setBodyPlain] = useState("");
  const [signatureHtml, setSignatureHtml] = useState(buildCondataSignatureHtml(""));
  const signatureRef = useRef<HTMLDivElement | null>(null);
  const attachInputRef = useRef<HTMLInputElement | null>(null);
  const [attachments, setAttachments] = useState<SendEmailAttachmentRow[]>([]);
  const [attachmentsBusy, setAttachmentsBusy] = useState(false);
  const [attachmentsNote, setAttachmentsNote] = useState<string | null>(null);
  const [attachmentsNoteIsError, setAttachmentsNoteIsError] = useState(false);
  const [sending, setSending] = useState(false);
  const [sendError, setSendError] = useState<string | null>(null);
  const [sendSuccess, setSendSuccess] = useState<string | null>(null);
  const [draftSaved, setDraftSaved] = useState(false);
  const [sidebarView, setSidebarView] = useState<SendSidebarView>("drafts");
  const [sentMessages, setSentMessages] = useState<GraphMessage[]>([]);
  const [sentBusy, setSentBusy] = useState(false);
  const [sentError, setSentError] = useState<string | null>(null);
  const [sentReloadKey, setSentReloadKey] = useState(0);
  const claimPdfPrefetchRef = useRef<{ key: string; promise: Promise<DefaultClaimPdfLoadResult> } | null>(null);

  function claimPdfCacheKey(claimRows: SendEmailClaimRow[]): string {
    return claimRows
      .filter((row) => !row.error && row.number)
      .map((row) => row.number)
      .sort()
      .join(",");
  }

  function startClaimPdfPrefetch(claimRows: SendEmailClaimRow[]) {
    const key = claimPdfCacheKey(claimRows);
    if (!key) return;
    if (claimPdfPrefetchRef.current?.key === key) return;
    claimPdfPrefetchRef.current = {
      key,
      promise: loadDefaultClaimPdfAttachments(claimRows),
    };
  }

  const carrierName = useMemo(() => singleCarrierLabel(rows) || rows.find((row) => row.carrier !== "—")?.carrier || "", [rows]);
  const accountId = useMemo(() => rows.find((row) => row.accountId)?.accountId || "", [rows]);

  const loadSent = useCallback(async () => {
    if (!mailbox) return;
    setSentBusy(true);
    setSentError(null);
    try {
      const page = await api.getMessages("sent", "", "", "inbox", { top: 50 });
      setSentMessages(page.value || []);
    } catch (error) {
      setSentError(formatUnknownError(error));
      setSentMessages([]);
    } finally {
      setSentBusy(false);
    }
  }, [mailbox]);

  useEffect(() => {
    if (sidebarView !== "sent") return;
    void loadSent();
  }, [sidebarView, loadSent, sentReloadKey]);

  useEffect(() => {
    if (!mailbox) return;
    let cancelled = false;
    api
      .getMessages("sent", "", "", "inbox", { top: 50 })
      .then((page) => {
        if (!cancelled) setSentMessages(page.value || []);
      })
      .catch(() => {});
    return () => {
      cancelled = true;
    };
  }, [mailbox, sentReloadKey]);

  function applySignatureHtml(html: string) {
    setSignatureHtml(html);
    if (signatureRef.current) signatureRef.current.innerHTML = html;
  }

  useEffect(() => {
    if (step !== 4 || !rows.length) return;
    setSubject((current) => (current.trim() ? current : defaultSubject(rows, carrierName)));
  }, [step, rows, carrierName]);

  useEffect(() => {
    if (step !== 4) return;
    const defaultReply = formatSendReplyToLine(user, mailbox);
    if (defaultReply) {
      setReplyToLine((current) => current.trim() || defaultReply);
    }
  }, [step, user?.id, user?.email, user?.name, mailbox]);

  useEffect(() => {
    if (step !== 4) return;
    let cancelled = false;
    fetchCrmUserSignatureById(user?.id || "")
      .then((row) => {
        if (!cancelled) applySignatureHtml(buildCondataSignatureHtml(row.signature));
      })
      .catch(() => {
        if (!cancelled) applySignatureHtml(buildCondataSignatureHtml(""));
      });
    return () => {
      cancelled = true;
    };
  }, [step, user?.id]);

  useEffect(() => {
    if (step === 3 && rows.length) {
      startClaimPdfPrefetch(rows.filter((row) => !row.error));
    }
  }, [step, rows]);

  useEffect(() => {
    if (step !== 4 || !rows.length) return;
    let cancelled = false;
    const valid = rows.filter((row) => !row.error);
    setAttachmentsBusy(true);
    setAttachmentsNote(null);
    setAttachmentsNoteIsError(false);
    startClaimPdfPrefetch(valid);
    loadDefaultClaimPdfAttachments(valid)
      .then(({ attachments: auto, note, noteIsError }) => {
        if (cancelled) return;
        setAttachments((current) => {
          const manual = current.filter((item) => !item.auto);
          const seen = new Set(manual.map((item) => item.name.toLowerCase()));
          const merged = [...manual];
          for (const item of auto) {
            const key = item.name.toLowerCase();
            if (seen.has(key)) continue;
            seen.add(key);
            merged.push(item);
          }
          return merged;
        });
        if (note) {
          setAttachmentsNote(note);
          setAttachmentsNoteIsError(Boolean(noteIsError));
        } else if (!auto.length) {
          setAttachmentsNote("Claim PDFs could not be attached automatically. Please attach them manually below.");
          setAttachmentsNoteIsError(true);
        }
      })
      .catch((error) => {
        if (!cancelled) {
          setAttachmentsNote(formatUnknownError(error));
          setAttachmentsNoteIsError(true);
        }
      })
      .finally(() => {
        if (!cancelled) setAttachmentsBusy(false);
      });
    return () => {
      cancelled = true;
    };
  }, [step, rows]);

  const refreshDraftSaved = useCallback(() => {
    setDraftSaved(true);
    const timer = window.setTimeout(() => setDraftSaved(false), 2500);
    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    if (!rows.length) return;
    const timer = window.setTimeout(() => setDraftSaved(true), 400);
    const hide = window.setTimeout(() => setDraftSaved(false), 2900);
    return () => {
      window.clearTimeout(timer);
      window.clearTimeout(hide);
    };
  }, [rows, subject, bodyPlain, selectedRecipients, composeTo, composeCc]);

  async function runLookup(numbers: string[], advance: boolean) {
    setLookupBusy(true);
    setLookupError(null);
    setCarrierError(null);
    try {
      const found = await lookupSendEmailClaims(numbers);
      if (!found.length) {
        setLookupError("Enter at least one valid claim number.");
        return;
      }
      // Step 1: replace the draft with exactly what was looked up. Steps 2+: merge adds.
      const merged = advance && step === 1 ? [] : [...rows];
      const seen = new Set(merged.map((row) => row.number));
      for (const row of found) {
        if (seen.has(row.number)) {
          const index = merged.findIndex((item) => item.number === row.number);
          if (index >= 0) merged[index] = row;
        } else {
          merged.push(row);
          seen.add(row.number);
        }
      }
      setRows(merged);
      const carrierMsg = assertSingleCarrier(merged);
      setCarrierError(carrierMsg);
      if (!carrierMsg && advance) setStep(2);
    } catch (error) {
      setLookupError(formatUnknownError(error));
    } finally {
      setLookupBusy(false);
    }
  }

  function removeRow(number: string) {
    setRows((current) => current.filter((row) => row.number !== number));
    refreshDraftSaved();
  }

  async function openRecipients() {
    const carrierMsg = assertSingleCarrier(rows);
    setCarrierError(carrierMsg);
    if (carrierMsg) return;
    const validRows = rows.filter((row) => !row.error);
    if (!validRows.length) {
      setLookupError("Add at least one claim that exists in CRM.");
      return;
    }
    setLookupError(null);
    setContactsError(null);
    setContactSearch("");
    setStep(3);
    setContactsBusy(true);
    setContacts([]);
    setSelectedRecipients([]);
    try {
      const result = await loadCarrierContactsForClaims(validRows);
      setResolvedAccountId(result.accountId);
      if (result.error && !result.contacts.length) {
        setContactsError(result.error);
        setContacts([]);
        setSelectedRecipients([]);
        return;
      }
      setContacts(result.contacts);
      setContactsError(result.error || null);
      const prevById = new Map(selectedRecipients.map((row) => [row.id, row]));
      const prevByEmail = new Map(selectedRecipients.map((row) => [row.email.toLowerCase(), row]));
      const fromCrm = result.contacts.map((row) => {
        const prev = prevById.get(row.id) || prevByEmail.get(row.email.toLowerCase());
        return {
          ...row,
          slot: (prev?.slot ?? "to") as "to" | "cc",
          selected: prev?.selected ?? false,
        };
      });
      const customOnly = selectedRecipients.filter(
        (row) => row.id.startsWith("custom-") && !fromCrm.some((item) => item.email.toLowerCase() === row.email.toLowerCase()),
      );
      setSelectedRecipients([...fromCrm, ...customOnly]);
    } catch (error) {
      setContactsError(formatUnknownError(error));
    } finally {
      setContactsBusy(false);
    }
  }

  function confirmRecipients() {
    const picked = selectedRecipients.filter((row) => row.selected && row.email);
    if (!picked.length) {
      setLookupError("Select at least one recipient.");
      return;
    }
    setLookupError(null);
    setSubject(defaultSubject(rows, carrierName));
    setBodyPlain("");
    setReplyToLine(formatSendReplyToLine(user, mailbox));
    setComposeTo(formatSelectedRecipientsLine(selectedRecipients, "to"));
    setComposeCc(formatSelectedRecipientsLine(selectedRecipients, "cc"));
    setAttachments([]);
    startClaimPdfPrefetch(rows);
    setStep(4);
  }

  const filteredContacts = useMemo(() => {
    const q = contactSearch.trim().toLowerCase();
    if (!q) return selectedRecipients;
    return selectedRecipients.filter(
      (row) => row.name.toLowerCase().includes(q) || row.email.toLowerCase().includes(q) || row.role.toLowerCase().includes(q),
    );
  }, [contactSearch, selectedRecipients]);

  const toRecipients = selectedRecipients.filter((row) => row.selected && row.slot === "to");
  const composeToCount = parseEmailList(composeTo).length;

  async function sendEmail() {
    setSendError(null);
    setSendSuccess(null);
    const carrierMsg = assertSingleCarrier(rows);
    if (carrierMsg) {
      setCarrierError(carrierMsg);
      return;
    }
    const to = parseEmailList(composeTo);
    const cc = parseEmailList(composeCc);
    if (!to.length) {
      setSendError("Add at least one To recipient.");
      return;
    }
    const signatureBlock = signatureRef.current?.innerHTML?.trim() || signatureHtml;
    const html = bodyPlainToSendHtml(bodyPlain, signatureBlock);
    const files = attachments.filter((item) => item.contentBytes && item.name);
    const subjectLine = subject.trim() || defaultSubject(rows, carrierName);
    const claimsForFollowUp = [...rows];
    setSending(true);
    try {
      const result = await api.sendComposeEmail(mailbox, {
        to,
        cc,
        subject: subjectLine,
        bodyHtml: html,
        replyTo: replyToFromUserLine(user, mailbox, replyToLine),
        attachments: files,
      });
      const followUp = await updateFollowUpDateForDeals({
        dealIds: claimsForFollowUp.map((row) => row.dealId),
        claimNumbers: claimsForFollowUp.map((row) => row.number),
      });
      onSent?.(result.message);
      setSentReloadKey((value) => value + 1);
      if (result.message?.id) {
        setSentMessages((current) => [result.message!, ...current.filter((item) => item.id !== result.message!.id)]);
      }
      let successMsg = `Email sent${subjectLine ? `: ${subjectLine}` : ""}.`;
      if (followUp.updated.length) {
        successMsg += ` Follow-up date set on ${followUp.updated.length} claim${followUp.updated.length === 1 ? "" : "s"} (${followUp.date}).`;
      } else if (claimsForFollowUp.length) {
        successMsg += " Warning: Follow-up date could not be confirmed on the Deal(s).";
        console.warn("Send Email Follow_Up_Date", followUp);
      }
      setSendSuccess(successMsg);
      setSidebarView("drafts");
      setRows([]);
      setClaimInput("");
      setAddClaimInput("");
      setStep(1);
      setSubject("");
      setReplyToLine("");
      setBodyPlain("");
      setSelectedRecipients([]);
      setComposeTo("");
      setComposeCc("");
      setAttachments([]);
      setAttachmentsNote(null);
    } catch (error) {
      setSendError(formatUnknownError(error));
    } finally {
      setSending(false);
    }
  }

  function discardDraft() {
    setRows([]);
    setClaimInput("");
    setAddClaimInput("");
    setStep(1);
    setSubject("");
    setReplyToLine("");
    setBodyPlain("");
    setSelectedRecipients([]);
    setComposeTo("");
    setComposeCc("");
    setContacts([]);
    setLookupError(null);
    setCarrierError(null);
    setSendError(null);
    setSendSuccess(null);
    setAttachments([]);
    setAttachmentsNote(null);
  }

  async function addAttachmentsFromPicker(fileList: FileList | null) {
    if (!fileList?.length) return;
    const next = await Promise.all([...fileList].map((file) => fileToReplyAttachment(file)));
    setAttachments((current) => {
      const seen = new Set(current.map((item) => item.name.toLowerCase()));
      const merged = [...current];
      for (const item of next) {
        const key = item.name.toLowerCase();
        if (seen.has(key)) continue;
        seen.add(key);
        merged.push({ ...item, auto: false });
      }
      return merged;
    });
  }

  const totalLabel = formatUsdAmount(totalOpenAmountUsd(rows));
  const claimCount = rows.length;

  return (
    <div className="send-email-root">
      <aside className="send-email-sidebar" aria-label="Send email navigation">
        <button
          type="button"
          className="send-email-new-btn"
          onClick={() => {
            setSidebarView("drafts");
            setStep(1);
          }}
        >
          New email
        </button>
        <nav className="send-email-folders" aria-label="Send email folders">
          <button
            type="button"
            className={sidebarView === "drafts" ? "active" : "muted"}
            onClick={() => setSidebarView("drafts")}
          >
            Drafts <span className="count">{claimCount ? 1 : 0}</span>
          </button>
          <button
            type="button"
            className={sidebarView === "sent" ? "active" : "muted"}
            onClick={() => setSidebarView("sent")}
          >
            Sent <span className="count">{sentMessages.length}</span>
          </button>
        </nav>
        {sidebarView === "drafts" && claimCount > 0 && step > 1 && (
          <div className="send-email-draft-card">
            <strong>{carrierName || "Carrier"}</strong>
            <p>
              Claim follow-up · {claimCount} claim{claimCount === 1 ? "" : "s"}
            </p>
            <span className="draft-status">
              {step >= 4 ? "Ready for your final review" : toRecipients.length ? "Recipients confirmed" : "Recipients not confirmed"}
            </span>
          </div>
        )}
        <div className="send-email-tip">
          <span aria-hidden="true">🛡</span>
          <p>One carrier per email. Claims and recipients stay scoped to the same carrier.</p>
        </div>
      </aside>

      <div className="send-email-main">
        {sidebarView === "sent" ? (
          <section className="send-email-panel send-email-sent-pane" aria-label="Sent messages">
            <header className="send-email-header">
              <div>
                <h1>Sent</h1>
                <p>
                  Messages sent from Correspondence &lt;{mailbox || DEFAULT_GRAPH_MAILBOX}&gt;
                </p>
              </div>
              <div className="send-email-header-actions">
                <button type="button" className="ghost-btn" disabled={sentBusy} onClick={() => void loadSent()}>
                  {sentBusy ? "Refreshing…" : "Refresh"}
                </button>
              </div>
            </header>
            {sentError && (
              <div className="send-email-banner error" role="alert">
                {sentError}
              </div>
            )}
            {sentBusy && !sentMessages.length && <p role="status">Loading sent messages…</p>}
            {!sentBusy && !sentError && !sentMessages.length && (
              <p className="footer-note">No sent messages yet. Compose a new email to get started.</p>
            )}
            <ul className="send-email-sent-list">
              {sentMessages.map((message) => (
                <li key={message.id} className="send-email-sent-row">
                  <span className="send-email-sent-subject">{message.subject || "(No subject)"}</span>
                  <span className="send-email-sent-meta">
                    {formatListDate(message.sentDateTime || message.receivedDateTime)}
                    {message.toRecipients?.length ? ` · To ${formatRecipientAddresses(message.toRecipients)}` : ""}
                  </span>
                </li>
              ))}
            </ul>
          </section>
        ) : (
          <>
        <header className="send-email-header">
          <div>
            <h1>Send Email</h1>
            <p>Share claim details securely with your carrier contacts.</p>
          </div>
          <div className="send-email-header-actions">
            {draftSaved && <span className="draft-saved">Draft saved</span>}
            <button type="button" className="ghost-btn" onClick={discardDraft} disabled={sending || !rows.length}>
              Discard
            </button>
          </div>
        </header>

        <ol className="send-email-stepper" aria-label="Progress">
          {STEPS.map((item) => {
            const state = stepState(step, item.id);
            return (
              <li key={item.id} className={state}>
                <span className="step-marker" aria-hidden="true">
                  {state === "complete" ? "✓" : item.id}
                </span>
                <span className="step-label">{item.label}</span>
              </li>
            );
          })}
          <li className="step-hint">Complete each step to unlock the next.</li>
        </ol>

        {sendSuccess && (
          <div className="send-email-banner success" role="status">
            {sendSuccess}
          </div>
        )}

        {(lookupError || carrierError || sendError) && (
          <div className="send-email-banner error" role="alert">
            {lookupError || carrierError || sendError}
          </div>
        )}

        {step === 1 && (
          <section className="send-email-panel">
            <h2>Start with your claim numbers</h2>
            <p>Look up the claims you want to include. You&apos;ll review their details before selecting recipients.</p>
            <textarea
              className="send-email-textarea"
              placeholder="Enter or paste claim numbers…"
              value={claimInput}
              rows={6}
              onChange={(event) => setClaimInput(event.target.value)}
            />
            <p className="field-hint">Add one or more claim numbers, separated by commas or line breaks.</p>
            <div className="send-email-actions">
              <button
                type="button"
                className="primary-btn"
                disabled={lookupBusy || !parseClaimNumbersInput(claimInput).length}
                onClick={() => void runLookup(parseClaimNumbersInput(claimInput), true)}
              >
                {lookupBusy ? "Looking up…" : "Look up claims & continue"}
              </button>
            </div>
            <p className="footer-note">Nothing is sent during lookup. You&apos;ll review the claims and recipients before sending.</p>
          </section>
        )}

        {(step === 2 || step === 3 || step === 4) && (
          <section className="send-email-claims-block">
            <div className="claims-toolbar">
              <label className="claims-field-label" htmlFor="add-claim">
                Claims
              </label>
              <div className="claims-chips-input">
                {rows.map((row) => (
                  <span key={row.number} className="claim-chip">
                    {row.number}
                    <button type="button" aria-label={`Remove ${row.number}`} onClick={() => removeRow(row.number)}>
                      ×
                    </button>
                  </span>
                ))}
                <input
                  id="add-claim"
                  placeholder="Add claim number…"
                  value={addClaimInput}
                  onChange={(event) => setAddClaimInput(event.target.value)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") {
                      event.preventDefault();
                      const list = parseClaimNumbersInput(addClaimInput);
                      if (list.length) void runLookup(list, false);
                    }
                  }}
                />
                <button
                  type="button"
                  className="ghost-btn"
                  disabled={lookupBusy || !parseClaimNumbersInput(addClaimInput).length}
                  onClick={() => void runLookup(parseClaimNumbersInput(addClaimInput), false)}
                >
                  Look up & add
                </button>
              </div>
              <motionMeta rows={rows} carrierName={carrierName} />
            </div>

            <div className="send-email-table-wrap">
              <table className="send-email-table">
                <thead>
                  <tr>
                    <th>Claim Number</th>
                    <th>Carrier</th>
                    <th>Claim Stage</th>
                    <th>Claim Date</th>
                    <th>Owner</th>
                    <th>Open Amount (USD)</th>
                    <th aria-label="Remove" />
                  </tr>
                </thead>
                <tbody>
                  {rows.map((row) => (
                    <tr key={row.number} className={row.error ? "row-error" : ""}>
                      <td>
                        {row.dealId ? (
                          <a href={row.dealUrl} target="_blank" rel="noreferrer">
                            {row.number}
                          </a>
                        ) : (
                          row.number
                        )}
                        {row.error && <span className="row-err-text">{row.error}</span>}
                      </td>
                      <td>{row.carrier}</td>
                      <td>{row.stage}</td>
                      <td>{row.claimDate}</td>
                      <td>{row.owner}</td>
                      <td>{formatUsdAmount(row.openAmountUsd)}</td>
                      <td>
                        <button type="button" className="icon-btn" aria-label={`Remove ${row.number}`} onClick={() => removeRow(row.number)}>
                          ×
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              <footer className="send-email-table-foot">
                <span>
                  {claimCount} claim{claimCount === 1 ? "" : "s"} · Total open amount: {totalLabel} USD
                </span>
                {carrierName && <span className="carrier-only">{carrierName} only — other carriers require a separate email.</span>}
              </footer>
            </div>
          </section>
        )}

        {step === 2 && (
          <div className="send-email-actions split">
            <button
              type="button"
              className="ghost-btn"
              onClick={() => {
                setStep(1);
                setCarrierError(null);
                setLookupError(null);
                setClaimInput(rows.map((row) => row.number).join("\n"));
              }}
            >
              Back to claim numbers
            </button>
            <button
              type="button"
              className="primary-btn"
              disabled={!rows.length || Boolean(carrierError) || rows.every((row) => row.error)}
              onClick={() => void openRecipients()}
            >
              Continue to select recipients
            </button>
          </div>
        )}

        {step === 3 && (
          <section className="send-email-recipients-inline" aria-label="Choose carrier contacts">
            <RecipientsPicker
              rows={rows}
              carrierName={carrierName}
              accountId={resolvedAccountId}
              contactsBusy={contactsBusy}
              contactsError={contactsError}
              contactSearch={contactSearch}
              onSearch={setContactSearch}
              contacts={filteredContacts}
              allCount={contacts.length}
              selectedRecipients={selectedRecipients}
              onChange={setSelectedRecipients}
              onBack={() => setStep(2)}
              onConfirm={confirmRecipients}
              onRetry={() => void openRecipients()}
            />
          </section>
        )}

        {step === 4 && (
          <section className="send-email-compose">
            <h2>Review your email</h2>
            <div className="compose-toolbar send-email-attach-toolbar">
              <input
                ref={attachInputRef}
                type="file"
                multiple
                className="sr-only"
                onChange={(event) => {
                  void addAttachmentsFromPicker(event.target.files);
                  event.target.value = "";
                }}
              />
              <button
                type="button"
                className="ghost-btn"
                disabled={sending}
                onClick={() => attachInputRef.current?.click()}
              >
                Attach file
              </button>
              {attachmentsBusy && (
                <span className="send-email-attach-loading" role="status" aria-live="polite">
                  Loading claim PDFs…
                </span>
              )}
            </div>
            <div className="send-email-attach-panel reply-attach send-email-attach">
              {attachmentsNote && !attachmentsBusy && (
                <p
                  className={attachmentsNoteIsError ? "send-email-attach-error" : "footer-note"}
                  role={attachmentsNoteIsError ? "alert" : undefined}
                >
                  {attachmentsNote}
                </p>
              )}
              {attachments.length > 0 && (
                <ul className="reply-attach-list">
                  {attachments.map((file, index) => {
                    const canOpen = Boolean(file.contentBytes);
                    const label = `${file.name}${file.auto ? " (claim PDF)" : ""}${
                      file.size ? ` · ${Math.ceil(file.size / 1024)} KB` : ""
                    }`;
                    return (
                      <li key={`${file.name}-${index}`}>
                        {canOpen ? (
                          <button
                            type="button"
                            className="reply-attach-link"
                            disabled={sending}
                            onClick={() => openAttachmentPreview(file)}
                            title={`Open ${file.name}`}
                          >
                            {label}
                          </button>
                        ) : (
                          <span>{label}</span>
                        )}
                      </li>
                    );
                  })}
                </ul>
              )}
            </div>
            <div className="compose-fields">
              <div className="compose-row">
                <span className="compose-label">From</span>
                <span>
                  Correspondence &lt;{mailbox || DEFAULT_GRAPH_MAILBOX}&gt;
                </span>
              </div>
              <div className="compose-row">
                <span className="compose-label">To</span>
                <input
                  type="text"
                  value={composeTo}
                  onChange={(event) => setComposeTo(event.target.value)}
                  placeholder="Add recipients (comma-separated)"
                  title="Edit To recipients — carrier contacts and custom addresses"
                  disabled={sending}
                />
                <button type="button" className="ghost-btn" onClick={() => void openRecipients()}>
                  Edit carrier contacts
                </button>
              </div>
              <div className="compose-row">
                <span className="compose-label">Cc</span>
                <input
                  type="text"
                  value={composeCc}
                  onChange={(event) => setComposeCc(event.target.value)}
                  placeholder="Add Cc (optional)"
                  disabled={sending}
                />
              </div>
              <div className="compose-row">
                <span className="compose-label">Reply-To</span>
                <input
                  type="text"
                  value={replyToLine}
                  onChange={(event) => setReplyToLine(event.target.value)}
                  placeholder="Correspondence and your email"
                  title="Replies go to these addresses (correspondence mailbox and logged-in user)"
                  disabled={sending}
                />
              </div>
              <div className="compose-row">
                <span className="compose-label">Subject</span>
                <input
                  type="text"
                  value={subject}
                  onChange={(event) => setSubject(event.target.value)}
                  placeholder="Email subject"
                  disabled={sending}
                />
              </div>
            </div>
            <textarea
              className="send-email-body"
              rows={10}
              value={bodyPlain}
              onChange={(event) => setBodyPlain(event.target.value)}
              placeholder="Write your message…"
              disabled={sending}
            />
            <div className="reply-signature-preview">
              <p className="reply-signature-label">Signature</p>
              <div
                ref={signatureRef}
                className="reply-signature-html"
                contentEditable={!sending}
                suppressContentEditableWarning
                role="textbox"
                aria-label="Edit signature"
                title="Edit signature"
                onInput={() => {
                  setSignatureHtml(signatureRef.current?.innerHTML || "");
                }}
              />
            </div>
            <div className="send-email-actions split">
              <div className="send-meta">
                <button
                  type="button"
                  className="primary-btn"
                  disabled={sending || !composeToCount}
                  onClick={() => void sendEmail()}
                  title={!composeToCount ? "Add at least one recipient" : undefined}
                >
                  {sending ? "Sending…" : "Send email"}
                </button>
              </div>
              <span className="footer-note">Claims and message remain editable.</span>
            </div>
          </section>
        )}
          </>
        )}
      </div>

    </div>
  );
}

function motionMeta({ rows, carrierName }: { rows: SendEmailClaimRow[]; carrierName: string }) {
  const ok = rows.filter((row) => !row.error).length;
  return (
    <div className="claims-meta">
      <span className={ok ? "ok" : ""}>
        {ok ? "✓" : "○"} {rows.length} claims found
      </span>
      {carrierName && (
        <span className="carrier-lock" title="Same carrier enforced">
          🔒 {carrierName} only
        </span>
      )}
    </div>
  );
}

function RecipientsPicker({
  rows,
  carrierName,
  accountId,
  contactsBusy,
  contactsError,
  contactSearch,
  onSearch,
  contacts,
  allCount,
  selectedRecipients,
  onChange,
  onBack,
  onConfirm,
  onRetry,
}: {
  rows: SendEmailClaimRow[];
  carrierName: string;
  accountId: string;
  contactsBusy: boolean;
  contactsError: string | null;
  contactSearch: string;
  onSearch: (value: string) => void;
  contacts: SelectedRecipient[];
  allCount: number;
  selectedRecipients: SelectedRecipient[];
  onChange: (rows: SelectedRecipient[]) => void;
  onBack: () => void;
  onConfirm: () => void;
  onRetry: () => void;
}) {
  const [customEmail, setCustomEmail] = useState("");
  const [customSlot, setCustomSlot] = useState<"to" | "cc">("to");
  const numbers = rows.map((row) => row.number).join(" and ");
  const picked = selectedRecipients.filter((row) => row.selected);

  function toggle(id: string, selected: boolean) {
    onChange(selectedRecipients.map((row) => (row.id === id ? { ...row, selected } : row)));
  }

  function setSlot(id: string, slot: "to" | "cc") {
    onChange(selectedRecipients.map((row) => (row.id === id ? { ...row, slot } : row)));
  }

  const toPicked = picked.filter((row) => row.slot === "to");

  function addCustomRecipient() {
    const emails = parseEmailList(customEmail);
    const email = emails[0];
    if (!email) return;
    if (selectedRecipients.some((row) => row.email.toLowerCase() === email)) {
      onChange(
        selectedRecipients.map((row) =>
          row.email.toLowerCase() === email ? { ...row, selected: true, slot: customSlot } : row,
        ),
      );
      setCustomEmail("");
      return;
    }
    onChange([
      ...selectedRecipients,
      {
        id: `custom-${email}`,
        name: email,
        email,
        role: "Custom",
        carrier: carrierName,
        slot: customSlot,
        selected: true,
      },
    ]);
    setCustomEmail("");
  }

  return (
  <div className="send-email-recipients-card" role="region" aria-labelledby="recipient-modal-title">
      <header>
        <h2 id="recipient-modal-title">Choose carrier contacts</h2>
        <p>Select recipients for claims {numbers}.</p>
      </header>
      <div className="send-email-banner info">
        {carrierName || "Carrier"} contacts only
        {accountId ? ` · Carrier id ${accountId}` : ""}. Recipients from other carriers are hidden to protect claim information.
      </div>
      {contactsError && (
        <div className="send-email-banner error" role="alert">
          {contactsError}
          <button type="button" className="ghost-btn" style={{ marginLeft: 10 }} onClick={onRetry} disabled={contactsBusy}>
            Retry
          </button>
        </div>
      )}
      <label className="contact-search">
        <span className="sr-only">Search contacts</span>
        <input
          type="search"
          placeholder="Search by name or email"
          value={contactSearch}
          onChange={(event) => onSearch(event.target.value)}
        />
        <span className="contact-count">{allCount} {carrierName || "carrier"} contacts</span>
      </label>
      {contactsBusy && <p role="status">Loading contacts…</p>}
      {!contactsBusy && !contacts.length && <p>No contacts found for this carrier account.</p>}
      <table className="send-email-contacts-table">
        <thead>
          <tr>
            <th aria-label="Select" />
            <th>Contact / Email</th>
            <th>Carrier / Role</th>
            <th>To / CC</th>
          </tr>
        </thead>
        <tbody>
          {contacts.map((row) => (
            <tr key={row.id}>
              <td>
                <input
                  type="checkbox"
                  checked={row.selected}
                  onChange={(event) => toggle(row.id, event.target.checked)}
                  aria-label={`Select ${row.name}`}
                />
              </td>
              <td>
                <strong>{row.name}</strong>
                <div className="muted">{row.email}</div>
              </td>
              <td>
                {row.carrier}
                <div className="muted">{row.role}</div>
              </td>
              <td>
                <select value={row.slot} onChange={(event) => setSlot(row.id, event.target.value as "to" | "cc")} disabled={!row.selected}>
                  <option value="to">To</option>
                  <option value="cc">CC</option>
                </select>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
      <div className="send-email-custom-recipient">
        <label>
          <span className="sr-only">Custom email address</span>
          <input
            type="email"
            placeholder="Add custom email address"
            value={customEmail}
            onChange={(event) => setCustomEmail(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === "Enter") {
                event.preventDefault();
                addCustomRecipient();
              }
            }}
          />
        </label>
        <select
          value={customSlot}
          onChange={(event) => setCustomSlot(event.target.value as "to" | "cc")}
          aria-label="Custom recipient To or Cc"
        >
          <option value="to">To</option>
          <option value="cc">Cc</option>
        </select>
        <button type="button" className="ghost-btn" onClick={addCustomRecipient} disabled={!parseEmailList(customEmail).length}>
          Add recipient
        </button>
      </div>
      <footer className="recipient-modal-foot">
        <div className="recipient-chips">
          <strong>To · {toPicked.length}</strong>
          {toPicked.map((row) => (
            <span key={row.id} className="claim-chip">
              {row.name}
              <button type="button" aria-label={`Remove ${row.name}`} onClick={() => toggle(row.id, false)}>
                ×
              </button>
            </span>
          ))}
        </div>
        <p>{picked.length} recipients · Same carrier verified</p>
        <div className="modal-actions split">
          <button type="button" className="ghost-btn" onClick={onBack}>
            Back to claim details
          </button>
          <button type="button" className="primary-btn" disabled={contactsBusy || !picked.length} onClick={onConfirm}>
            Confirm recipients & continue
          </button>
        </div>
      </footer>
  </div>
  );
}
