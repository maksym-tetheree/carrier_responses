import { formatRecipients } from "./format";
import type { Recipient } from "./types";
import type { ZohoCrmUser } from "./zoho";

/** Reply-To for outbound claim mail: shared correspondence + logged-in CRM user. */
export function buildSendReplyToRecipients(user: ZohoCrmUser | null, correspondenceMailbox: string): Recipient[] {
  const seen = new Set<string>();
  const rows: Recipient[] = [];
  const add = (name: string, address: string) => {
    const email = String(address || "").trim();
    const key = email.toLowerCase();
    if (!key.includes("@") || seen.has(key)) return;
    seen.add(key);
    rows.push({ emailAddress: { name: String(name || "").trim(), address: email } });
  };
  add("Correspondence", correspondenceMailbox);
  add(user?.name || "", user?.email || "");
  return rows;
}

export function formatSendReplyToLine(user: ZohoCrmUser | null, correspondenceMailbox: string): string {
  return formatRecipients(buildSendReplyToRecipients(user, correspondenceMailbox));
}
