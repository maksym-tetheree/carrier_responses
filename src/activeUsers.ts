export const ELIGIBLE_CRM_ROLES = [
  "Carrier Management Manager",
  "Carrier Management Analyst",
] as const;

export type UserOption = {
  address: string;
  label: string;
  /** Extra Graph / Reply-To addresses that also identify this dropdown user. */
  aliases?: string[];
};

export type CrmDirectoryUser = {
  email: string;
  name: string;
  status?: string;
  role?: string;
  aliases?: string[];
};

function isInactiveStatus(status: string): boolean {
  return /deactiv|disabled|deleted|inactive/i.test(status);
}

function normalizeRoleName(role: string): string {
  return role.trim().replace(/\s+/g, " ").toLowerCase();
}

/** Role.name must match an eligible CRM role (trim / extra spaces / case ignored). */
export function isEligibleCarrierRole(role: string): boolean {
  const normalized = normalizeRoleName(role);
  if (!normalized) return false;
  return ELIGIBLE_CRM_ROLES.some((item) => normalizeRoleName(item) === normalized);
}

export function uniqueEmails(values: Array<string | undefined | null>): string[] {
  const seen = new Set<string>();
  const emails: string[] = [];
  for (const value of values) {
    const email = String(value || "").trim().toLowerCase();
    if (!email.includes("@") || seen.has(email)) continue;
    seen.add(email);
    emails.push(email);
  }
  return emails;
}

export function userOptionEmails(user: UserOption): string[] {
  return uniqueEmails([user.address, ...(user.aliases || [])]);
}

function optionEmails(user: UserOption): string[] {
  return userOptionEmails(user);
}

/** Case-insensitive match of the signed-in CRM email against dropdown CRM / Graph / Reply-To addresses. */
export function matchSignedInDropdownUser(
  email: string | null | undefined,
  options: UserOption[],
): UserOption | null {
  const key = String(email || "").trim().toLowerCase();
  if (!key) return null;
  return options.find((user) => optionEmails(user).includes(key)) || null;
}

/** Keep All Users (empty) as the default when unlocked. Restore a previously chosen eligible address. */
export function pickSelectedUser(current: string, options: UserOption[]): string {
  const key = current.trim().toLowerCase();
  if (!key) return "";
  const match = options.find((user) => optionEmails(user).includes(key));
  return match?.address || "";
}

/** Active CRM users in Carrier Management roles. Labels are full names; filter value is email. */
export function mergeUserDirectory(zohoUsers: CrmDirectoryUser[]): UserOption[] {
  const byEmail = new Map<string, { address: string; name: string; aliases: string[] }>();

  for (const user of zohoUsers) {
    const email = String(user.email || "").trim();
    if (!email) continue;
    if (!isEligibleCarrierRole(String(user.role || ""))) continue;
    if (isInactiveStatus(String(user.status || ""))) continue;
    const name = String(user.name || "").trim();
    const key = email.toLowerCase();
    if (byEmail.has(key)) continue;
    const aliases = uniqueEmails((user.aliases || []).filter((item) => item.toLowerCase() !== key));
    byEmail.set(key, {
      address: email,
      name: name && name.toLowerCase() !== key ? name : "",
      aliases,
    });
  }

  const options = [...byEmail.values()].map(({ address, name, aliases }) => ({
    address,
    label: name || address,
    ...(aliases.length ? { aliases } : {}),
  }));

  const labelCounts = new Map<string, number>();
  for (const option of options) {
    const key = option.label.toLowerCase();
    labelCounts.set(key, (labelCounts.get(key) || 0) + 1);
  }

  return options
    .map((option) => {
      if (option.label === option.address) return option;
      if ((labelCounts.get(option.label.toLowerCase()) || 0) > 1) {
        return { ...option, label: `${option.label} (${option.address})` };
      }
      return option;
    })
    .sort((a, b) => a.label.localeCompare(b.label, undefined, { sensitivity: "base" }));
}
