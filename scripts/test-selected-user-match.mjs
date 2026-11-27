/**
 * Unit checks for selected-user matching (no Graph).
 * Run: node scripts/test-selected-user-match.mjs
 */

const MAILBOX = "correspondence@condata.com";
const HAMZA = "hmohammad@condata.com";

function involvedAddresses(message) {
  const addresses = [];
  const seen = new Set();
  const add = (value) => {
    const address = String(value || "").trim().toLowerCase();
    if (!address || seen.has(address)) return;
    seen.add(address);
    addresses.push(address);
  };
  add(message?.from?.emailAddress?.address);
  for (const list of [message?.replyTo, message?.toRecipients, message?.ccRecipients, message?.bccRecipients]) {
    for (const recipient of list || []) add(recipient.emailAddress?.address);
  }
  return addresses;
}

function messageInvolvesUser(message, emails) {
  const wanted = new Set(emails.map((e) => e.toLowerCase()));
  return involvedAddresses(message).some((address) => wanted.has(address));
}

function userOwnsOriginalOutbound(outbound, emails, mailbox) {
  const box = mailbox.toLowerCase();
  const from = String(outbound?.from?.emailAddress?.address || "").trim().toLowerCase();
  if (from !== box) return false;
  const wanted = new Set(emails.map((e) => e.toLowerCase()));
  wanted.delete(box);
  const replyTo = (outbound.replyTo || [])
    .map((r) => String(r.emailAddress?.address || "").trim().toLowerCase())
    .filter((a) => a && a !== box);
  if (replyTo.some((a) => wanted.has(a))) return true;
  if (replyTo.length) return false;
  const toCc = [...(outbound.toRecipients || []), ...(outbound.ccRecipients || [])]
    .map((r) => String(r.emailAddress?.address || "").trim().toLowerCase())
    .filter((a) => a && a !== box);
  return toCc.some((a) => wanted.has(a));
}

function assert(name, condition) {
  if (!condition) {
    console.error("FAIL", name);
    process.exitCode = 1;
    return;
  }
  console.log("ok", name);
}

const inboundHamzaOnTo = {
  id: "in1",
  from: { emailAddress: { address: "carrier@example.com" } },
  toRecipients: [
    { emailAddress: { address: HAMZA } },
    { emailAddress: { address: MAILBOX } },
  ],
  receivedDateTime: "2026-11-25T15:38:00Z",
};

const inboundOnlyCorrespondence = {
  id: "in2",
  from: { emailAddress: { address: "carrier@example.com" } },
  toRecipients: [{ emailAddress: { address: MAILBOX } }],
};

const sentReplyToHamza = {
  id: "s1",
  from: { emailAddress: { address: MAILBOX } },
  replyTo: [{ emailAddress: { address: HAMZA } }],
  toRecipients: [{ emailAddress: { address: "carrier@example.com" } }],
};

const sentToHamzaNoReplyTo = {
  id: "s2",
  from: { emailAddress: { address: MAILBOX } },
  replyTo: [],
  toRecipients: [
    { emailAddress: { address: HAMZA } },
    { emailAddress: { address: "carrier@example.com" } },
  ],
};

const sentReplyToOther = {
  id: "s3",
  from: { emailAddress: { address: MAILBOX } },
  replyTo: [{ emailAddress: { address: "pperales@condata.com" } }],
  toRecipients: [{ emailAddress: { address: HAMZA } }],
};

assert("inbound with Hamza on To matches direct filter", messageInvolvesUser(inboundHamzaOnTo, [HAMZA]));
assert("inbound only to correspondence does not match Hamza direct", !messageInvolvesUser(inboundOnlyCorrespondence, [HAMZA]));
assert("sent Reply-To Hamza owns thread", userOwnsOriginalOutbound(sentReplyToHamza, [HAMZA], MAILBOX));
assert("sent To Hamza without Reply-To owns thread", userOwnsOriginalOutbound(sentToHamzaNoReplyTo, [HAMZA], MAILBOX));
assert("sent Reply-To other analyst excludes Hamza even if on To", !userOwnsOriginalOutbound(sentReplyToOther, [HAMZA], MAILBOX));

if (!process.exitCode) {
  console.log("\nAll selected-user match checks passed.");
}