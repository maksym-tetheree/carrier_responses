import { useEffect, useState, type FormEvent } from "react";
import * as api from "./api";
import type { ReplyAttachment } from "./api";
import { formatRecipients, parseEmailList, uniqueComposeRecipients } from "./format";
import { buildSendReplyToRecipients } from "./replyTo";
import { buildCondataSignatureHtml } from "./signature";
import type { GraphMessage } from "./types";
import { fetchCrmUserSignatureById, formatUnknownError, updateCurrentDealFollowUpDate, type ZohoCrmUser } from "./zoho";

type Props = {
  mailbox: string;
  claimNumber?: string;
  messages: GraphMessage[];
  user: ZohoCrmUser | null;
  onClose: () => void;
  onSent: (message?: GraphMessage) => void;
};

function subjectWithClaim(subject: string, claim: string): string {
  const text = String(subject || "").trim();
  const number = String(claim || "").trim();
  if (!number) return text;
  if (new RegExp(`\\b${number}\\b`).test(text)) return text;
  return text ? `${text} - Claim Number: ${number}` : `Claim Number: ${number}`;
}

function recipientFields(messages: GraphMessage[], mailbox: string) {
  const unique = uniqueComposeRecipients(messages, mailbox);
  return { to: unique.to.join(", "), cc: unique.cc.join(", ") };
}

export default function NewEmailModal({ mailbox, claimNumber = "", messages, user, onClose, onSent }: Props) {
  const initialRecipients = recipientFields(messages, mailbox);
  const [to, setTo] = useState(initialRecipients.to);
  const [cc, setCc] = useState(initialRecipients.cc);
  const [subject, setSubject] = useState(() => subjectWithClaim("", claimNumber));
  const [comment, setComment] = useState("");
  const [signatureHtml, setSignatureHtml] = useState(buildCondataSignatureHtml(""));
  const [attachments, setAttachments] = useState<ReplyAttachment[]>([]);
  const [loading, setLoading] = useState(true);
  const [sending, setSending] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape" && !sending) onClose();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose, sending]);

  useEffect(() => {
    let cancelled = false;
    fetchCrmUserSignatureById(user?.id || "")
      .then((row) => {
        if (!cancelled) setSignatureHtml(buildCondataSignatureHtml(row.signature));
      })
      .catch(() => {
        if (!cancelled) setSignatureHtml(buildCondataSignatureHtml(""));
      });
    return () => {
      cancelled = true;
    };
  }, [user?.id]);

  useEffect(() => {
    let cancelled = false;
    async function loadEml() {
      setLoading(true);
      setError(null);
      const used = new Set<string>();
      const next: ReplyAttachment[] = [];
      try {
        const details: GraphMessage[] = [];
        for (let index = 0; index < messages.length; index += 1) {
          const message = messages[index];
          const name = api.emlFileName(message.subject, index, used);
          const box = message.mailbox || mailbox;
          const thread = await api.getThreadAttachment(box, message, name);
          details.push(...thread.messages);
          const count = thread.messages.length;
          next.push({
            ...thread.file,
            name: count > 1 ? name.replace(/\.eml$/i, ` (${count} messages).eml`) : thread.file.name,
          });
        }
        if (!cancelled) {
          if (!next.length) setError("Could not attach the selected emails as .eml files.");
          setAttachments(next);
          const filled = recipientFields(details, mailbox);
          setTo((current) => (current.trim() ? current : filled.to));
          setCc((current) => (current.trim() ? current : filled.cc));
        }
      } catch (err: unknown) {
        if (!cancelled) {
          setAttachments(next);
          setError(formatUnknownError(err));
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    }
    void loadEml();
    return () => {
      cancelled = true;
    };
  }, [mailbox, messages]);

  async function onSubmit(event: FormEvent) {
    event.preventDefault();
    if (sending || loading) return;
    const recipients = parseEmailList(to);
    if (!recipients.length) {
      setError("Add at least one recipient in To.");
      return;
    }
    if (!attachments.length) {
      setError("No .eml attachments to send.");
      return;
    }
    setSending(true);
    setError(null);
    try {
      let html = signatureHtml;
      try {
        const row = await fetchCrmUserSignatureById(user?.id || "");
        html = buildCondataSignatureHtml(row.signature);
        setSignatureHtml(html);
      } catch {
        html = buildCondataSignatureHtml("");
      }
      const sent = await api.sendNewEmail(mailbox, {
        to: recipients,
        cc: parseEmailList(cc),
        subject: subjectWithClaim(subject, claimNumber),
        comment,
        signatureHtml: html,
        attachments,
        replyTo: buildSendReplyToRecipients(user, mailbox),
      });
      try {
        await updateCurrentDealFollowUpDate({ claimNumber });
      } catch (err: unknown) {
        console.warn("Follow_Up_Date update failed", err);
      }
      onSent(sent.message);
    } catch (err: unknown) {
      setError(formatUnknownError(err));
    } finally {
      setSending(false);
    }
  }

  const canSend = !loading && !sending && attachments.length === messages.length && attachments.length > 0;

  const replyToLine = formatRecipients(buildSendReplyToRecipients(user, mailbox));
  const attachLabel =
    messages.length === 1
      ? "The full thread will be attached as one .eml file. Previous messages below."
      : `${messages.length} selected threads will be attached as ${messages.length} .eml files. Previous messages below.`;

  return (
    <div className="stage-modal-backdrop" onMouseDown={() => !sending && onClose()}>
      <form
        className="new-email-modal"
        role="dialog"
        aria-modal="true"
        aria-labelledby="new-email-title"
        onMouseDown={(event) => event.stopPropagation()}
        onSubmit={(event) => void onSubmit(event)}
      >
        <header className="new-email-bar">
          <h2 id="new-email-title">New message</h2>
          <div className="new-email-bar-actions">
            <button type="submit" className="new-email-send" disabled={!canSend}>
              {sending ? "Sending…" : "Send"}
            </button>
            <button type="button" className="new-email-discard" disabled={sending} onClick={onClose} aria-label="Discard">
              ×
            </button>
          </div>
        </header>
        <div className="new-email-field">
          <span>From</span>
          <p>{mailbox || "correspondence"}</p>
        </div>
        <div className="new-email-field">
          <span>Reply-To</span>
          <p>{replyToLine}</p>
        </div>
        <label className="new-email-field">
          <span>To</span>
          <input
            type="text"
            value={to}
            onChange={(event) => setTo(event.target.value)}
            placeholder="Add recipients"
            title="Unique recipients from attached emails"
            disabled={sending}
            autoFocus
          />
        </label>
        <label className="new-email-field">
          <span>Cc</span>
          <input
            type="text"
            value={cc}
            onChange={(event) => setCc(event.target.value)}
            placeholder="Add Cc"
            disabled={sending}
          />
        </label>
        <label className="new-email-field">
          <span>Subject</span>
          <input
            type="text"
            value={subject}
            onChange={(event) => setSubject(event.target.value)}
            disabled={sending}
          />
        </label>
        <div className="new-email-files" title={attachLabel}>
          {loading && (
            <p className="new-email-loading" role="status" aria-live="polite">
              Loading emails as attachments...
            </p>
          )}
          {!loading &&
            attachments.map((file) => (
              <span key={file.name} className="new-email-chip">
                {file.name}
                {file.size ? ` · ${Math.ceil(file.size / 1024)} KB` : ""}
              </span>
            ))}
        </div>
        <textarea
          className="new-email-body"
          value={comment}
          onChange={(event) => setComment(event.target.value)}
          rows={10}
          placeholder="Add a message"
          disabled={sending}
        />
        <div className="new-email-signature" dangerouslySetInnerHTML={{ __html: signatureHtml }} />
        {error && <p className="new-email-error">{error}</p>}
      </form>
    </div>
  );
}
