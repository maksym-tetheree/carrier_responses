import { getFolder, listMailEnabledGroups, listMailboxes, listMessages, listVerifiedDomains } from "./graph.js";

const CACHE_MS = 10 * 60 * 1000;
let cache = { at: 0, mailboxes: [] };

function correspondenceScore(item) {
  const text = `${item.displayName || ""} ${item.mail || ""} ${item.userPrincipalName || ""} ${item.id || ""}`.toLowerCase();
  if (/correspond/.test(text)) return 3;
  if (/inbox|mailroom|shared/.test(text)) return 2;
  if (/\b(info|enquir|contact)\b/.test(text)) return 1;
  return 0;
}

function candidateId(item) {
  return item.mail || item.userPrincipalName || item.id || "";
}

function mailboxGuessesFromDomains(payload) {
  const domains = [];
  const orgs = payload.value || [];
  for (const item of orgs) {
    if (Array.isArray(item.verifiedDomains)) {
      for (const domain of item.verifiedDomains) {
        if (domain?.name) domains.push(domain.name);
      }
    } else if (item.id && item.isVerified !== false) {
      domains.push(item.id);
    }
  }
  const localParts = [
    "correspondence",
    "correspondance",
    "inbound",
    "inbox",
    "info",
    "mail",
    "shared",
    "contact",
    "enquiries",
    "inquiries",
  ];
  const guesses = [];
  for (const domain of domains) {
    for (const local of localParts) {
      guesses.push(`${local}@${domain}`);
    }
  }
  return guesses;
}

async function inboxAccessible(token, mailbox) {
  try {
    await getFolder(token, mailbox, "inbox");
    return true;
  } catch {
    return false;
  }
}

async function collectCandidates(token) {
  const candidates = [];
  try {
    const users = await listMailboxes(token);
    for (const user of users.value || []) {
      const id = candidateId(user);
      if (!id || user.accountEnabled === false) continue;
      candidates.push({ id, score: correspondenceScore(user) });
    }
    console.log(`Graph users available: ${candidates.length}`);
  } catch (err) {
    console.log(`Graph users listing failed: ${err.status || ""} ${err.graph?.code || err.message}`);
  }

  if (!candidates.length) {
    try {
      const groups = await listMailEnabledGroups(token);
      for (const group of groups.value || []) {
        if (!group.mail && !group.id) continue;
        candidates.push({
          id: group.mail || group.id,
          score: correspondenceScore(group),
        });
      }
      console.log(`Graph groups available: ${candidates.length}`);
    } catch (err) {
      console.log(`Graph groups listing failed: ${err.status || ""} ${err.graph?.code || err.message}`);
    }
  }

  if (!candidates.length) {
    try {
      const domains = await listVerifiedDomains(token);
      const guesses = mailboxGuessesFromDomains(domains);
      console.log(`Graph domain mailbox guesses: ${guesses.length}`);
      for (const id of guesses) {
        candidates.push({ id, score: correspondenceScore({ mail: id }) });
      }
    } catch (err) {
      console.log(`Graph domain lookup failed: ${err.status || ""} ${err.graph?.code || err.message}`);
    }
  }

  candidates.sort((a, b) => b.score - a.score);
  return candidates;
}

export async function discoverMailboxes(token, envMailbox = "") {
  const configured = String(envMailbox || "").trim();
  if (configured) return [configured];
  if (cache.at && Date.now() - cache.at < CACHE_MS) {
    return cache.mailboxes;
  }

  const candidates = await collectCandidates(token);
  const preferred = [];
  const others = [];

  for (const candidate of candidates.slice(0, 25)) {
    const ok = await inboxAccessible(token, candidate.id);
    if (!ok) continue;
    if (candidate.score > 0) preferred.push(candidate.id);
    else others.push(candidate.id);
    if (preferred.length && others.length + preferred.length >= 8) break;
    if (!preferred.length && others.length >= 5) break;
  }

  const mailboxes = preferred.length ? preferred : others;
  cache = { at: Date.now(), mailboxes };
  console.log(`Graph mailbox discovery complete: ${mailboxes.length} accessible`);
  return mailboxes;
}

export async function loadMailboxMessages(token, mailboxes, options) {
  const batches = [];
  const searchedEmails = [];
  const seenEmails = new Set();
  let firstPage = null;
  for (const mailbox of mailboxes) {
    const data = await listMessages(token, mailbox, options);
    if (!firstPage) firstPage = data;
    for (const email of data.searchedEmails || []) {
      const key = String(email || "").trim().toLowerCase();
      if (!key || seenEmails.has(key)) continue;
      seenEmails.add(key);
      searchedEmails.push(key);
    }
    batches.push((data.value || []).map((message) => ({ ...message, mailbox })));
  }
  const messages = batches
    .flat()
    .sort((a, b) => String(b.receivedDateTime || "").localeCompare(String(a.receivedDateTime || "")));
  return {
    messages,
    searchedEmails,
    nextLink: firstPage?.nextLink || firstPage?.["@odata.nextLink"] || undefined,
    leftover: firstPage?.leftover || [],
    hasMore: Boolean(firstPage?.hasMore || firstPage?.nextLink || firstPage?.["@odata.nextLink"]),
  };
}

export function clearMailboxCache() {
  cache = { at: 0, mailboxes: [] };
}
