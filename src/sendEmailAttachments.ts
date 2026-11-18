import type { ReplyAttachment } from "./api";
import type { SendEmailClaimRow } from "./sendEmailClaims";
import {
  CLAIM_PDF_BATCH_TIMEOUT_MS,
  formatClaimPdfMissingNote,
  formatClaimPdfOversizeNote,
  loadClaimPdfAttachmentsFromCrmFunction,
} from "./zoho";

const CLAIM_PDF_UI_TIMEOUT_MS = CLAIM_PDF_BATCH_TIMEOUT_MS + 10_000;

function withUiTimeout<T>(promise: Promise<T>, label: string): Promise<T> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error(`${label} timed out`)), CLAIM_PDF_UI_TIMEOUT_MS);
    promise
      .then((value) => {
        clearTimeout(timer);
        resolve(value);
      })
      .catch((error) => {
        clearTimeout(timer);
        reject(error);
      });
  });
}

export type SendEmailAttachmentRow = ReplyAttachment & { claimNumber?: string; auto?: boolean };

export type DefaultClaimPdfLoadResult = {
  attachments: SendEmailAttachmentRow[];
  note: string | null;
  /** True for oversize / missing PDF messages (show in red near Attach file). */
  noteIsError?: boolean;
};

function claimNumberFromPdfName(name: string): string {
  return String(name || "")
    .replace(/\.pdf$/i, "")
    .trim();
}

function rowsFromCrmFunctionAttachments(
  attachments: ReplyAttachment[],
  allowed: Set<string>,
): SendEmailAttachmentRow[] {
  const out: SendEmailAttachmentRow[] = [];
  const seen = new Set<string>();
  for (const att of attachments) {
    const claimNumber = claimNumberFromPdfName(att.name);
    if (allowed.size && claimNumber && !allowed.has(claimNumber)) continue;
    const key = att.name.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push({
      ...att,
      claimNumber: claimNumber || undefined,
      auto: true,
    });
  }
  return out;
}

export async function loadDefaultClaimPdfAttachments(rows: SendEmailClaimRow[]): Promise<DefaultClaimPdfLoadResult> {
  const valid = rows.filter((row) => !row.error && row.number);
  const allowed = new Set(valid.map((row) => row.number));
  if (!valid.length) return { attachments: [], note: null, noteIsError: false };

  const claimNumbersArg = [...allowed].join(",");
  try {
    const fromCrm = await withUiTimeout(
      loadClaimPdfAttachmentsFromCrmFunction(claimNumbersArg),
      "load claim PDFs",
    );
    const mapped = rowsFromCrmFunctionAttachments(fromCrm.attachments, allowed);
    const oversizeNote = fromCrm.oversizeClaimNumbers.length
      ? formatClaimPdfOversizeNote(fromCrm.oversizeClaimNumbers)
      : null;
    if (mapped.length || oversizeNote) {
      if (!mapped.length) {
        return { attachments: [], note: oversizeNote, noteIsError: Boolean(oversizeNote) };
      }
      return { attachments: mapped, note: oversizeNote, noteIsError: Boolean(oversizeNote) };
    }
    if (fromCrm.oversizeClaimNumbers.length) {
      return {
        attachments: [],
        note: formatClaimPdfOversizeNote(fromCrm.oversizeClaimNumbers),
        noteIsError: true,
      };
    }
    const missing = [...allowed].filter(
      (claim) =>
        !fromCrm.attachments.some((att) => {
          const name = claimNumberFromPdfName(att.name);
          return name === claim || att.name.startsWith(claim);
        }),
    );
    if (missing.length) {
      return {
        attachments: [],
        note: formatClaimPdfMissingNote(missing),
        noteIsError: true,
      };
    }
  } catch (error) {
    console.warn("getclaimpdffiles failed", error);
    const timedOut = error instanceof Error && /timed out/i.test(error.message);
    return {
      attachments: [],
      note: timedOut
        ? `Claim PDF loading timed out for ${[...allowed].join(", ")}. Smaller claims may still send—attach any missing PDFs manually.`
        : formatClaimPdfMissingNote([...allowed]),
      noteIsError: true,
    };
  }

  return { attachments: [], note: formatClaimPdfMissingNote([...allowed]), noteIsError: true };
}
