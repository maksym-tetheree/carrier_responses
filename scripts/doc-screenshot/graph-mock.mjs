/** Mock Microsoft Graph responses for doc screenshots (no live mail). */
const MAILBOX = "correspondence@condata.com";
export const CONVERSATION_ID = "conv-doc-screenshot-63253";
const CLAIM = "1050802";

const originalOutbound = {
  id: "msg-original-outbound",
  conversationId: CONVERSATION_ID,
  subject: `New Overpayment Claim - Claim Number: ${CLAIM} Thread ID: 63253`,
  sentDateTime: "2026-08-24T17:15:00Z",
  receivedDateTime: "2026-08-24T17:15:00Z",
  isRead: true,
  hasAttachments: false,
  from: { emailAddress: { name: "Correspondence", address: MAILBOX } },
  sender: { emailAddress: { name: "Correspondence", address: MAILBOX } },
  toRecipients: [{ emailAddress: { name: "WWJWM", address: "overchargeclaims@carrier.com" } }],
  replyTo: [
    { emailAddress: { name: "Gustavo Garcia", address: "ggarcia@condata.com" } },
    { emailAddress: { name: "Correspondence", address: MAILBOX } },
  ],
  bodyPreview: `Follow-up on claim ${CLAIM}.`,
  body: {
    contentType: "html",
    content: `<p>Good morning,</p><p>Please advise on claim <strong>${CLAIM}</strong>.</p><p>Thank you,<br/>Gustavo Garcia<br/>ConData</p>`,
  },
  uniqueBody: {
    contentType: "html",
    content: `<p>Good morning,</p><p>Please advise on claim <strong>${CLAIM}</strong>.</p>`,
  },
};

const inboundReply = {
  id: "msg-inbound-reply",
  conversationId: CONVERSATION_ID,
  subject: "RE: New Overpayment Claim - Thread ID: 63253",
  receivedDateTime: "2026-08-27T14:30:00Z",
  isRead: false,
  hasAttachments: true,
  from: { emailAddress: { name: "Felicia Wallace - WWJWM", address: "felicia.wallace@carrier.com" } },
  toRecipients: [{ emailAddress: { name: "Correspondence", address: MAILBOX } }],
  bodyPreview: "We have reviewed your claim and attached our response.",
  body: {
    contentType: "html",
    content:
      "<p>Hello,</p><p>We have reviewed your claim. Payment details are in the attached file.</p><p>Regards,<br/>Felicia Wallace</p>",
  },
};

export function graphMockResponse(url, method = "GET") {
  const u = String(url || "");
  const lower = u.toLowerCase();

  if (lower.includes("/oauth2/") && lower.includes("token")) {
    return { access_token: "eyJ0.e30.documentation-mock", expires_in: 3600, token_type: "Bearer" };
  }

  if (!lower.includes("graph.microsoft.com")) return null;

  if (method === "POST" && lower.includes("/move")) {
    return { id: "moved", parentFolderId: "archive" };
  }
  if (method === "PATCH") {
    return { id: "patched" };
  }

  if (lower.includes("/attachments") && !lower.includes("/$value")) {
    return {
      value: [
        {
          id: "att-1",
          name: `${CLAIM}.pdf`,
          contentType: "application/pdf",
          size: 2365000,
          isInline: false,
        },
      ],
    };
  }

  if (
    lower.includes("conversationid") ||
    lower.includes(`/messages/${inboundReply.id}`.toLowerCase()) ||
    lower.includes(`/messages/${originalOutbound.id}`.toLowerCase())
  ) {
    return { value: [inboundReply, originalOutbound] };
  }

  if (lower.includes(`/messages/`) && !lower.includes("/attachments")) {
    const id = decodeURIComponent(u.split("/messages/")[1]?.split(/[?&]/)[0] || "");
    if (id === inboundReply.id) return inboundReply;
    if (id === originalOutbound.id) return originalOutbound;
  }

  if (lower.includes("mailfolders/inbox/messages") || lower.includes("mailfolders('inbox')/messages")) {
    if (lower.includes("$count")) return 24;
    return {
      "@odata.count": 24,
      value: [inboundReply],
    };
  }

  if (lower.includes("mailfolders/archive") || lower.includes("mailfolders('archive')")) {
    return { "@odata.count": 8, value: [] };
  }

  if (lower.includes("sentitems") || lower.includes("sent items")) {
    return { value: [originalOutbound] };
  }

  if (lower.includes("/messages?") || lower.includes("/messages&")) {
    return { value: [inboundReply, originalOutbound] };
  }

  if (lower.includes(`/users/${encodeURIComponent(MAILBOX)}`)) {
    return { value: [inboundReply] };
  }

  return { value: [] };
}