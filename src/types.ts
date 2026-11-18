export type EmailAddress = {
  name?: string;
  address?: string;
};

export type Recipient = {
  emailAddress?: EmailAddress;
};

export type ItemBody = {
  contentType?: "text" | "html";
  content?: string;
};

export type GraphMessage = {
  id: string;
  subject?: string;
  bodyPreview?: string;
  receivedDateTime?: string;
  sentDateTime?: string;
  isRead?: boolean;
  hasAttachments?: boolean;
  importance?: string;
  conversationId?: string;
  parentFolderId?: string;
  isDraft?: boolean;
  webLink?: string;
  mailbox?: string;
  internetMessageId?: string;
  from?: Recipient;
  sender?: Recipient;
  replyTo?: Recipient[];
  toRecipients?: Recipient[];
  ccRecipients?: Recipient[];
  bccRecipients?: Recipient[];
  body?: ItemBody;
  uniqueBody?: ItemBody;
  categories?: string[];
};

export type GraphFolder = {
  id: string;
  displayName?: string;
  unreadItemCount?: number;
  totalItemCount?: number;
  wellKnownName?: string;
};

export type MailboxOption = {
  id: string;
  displayName?: string;
  mail?: string;
  userPrincipalName?: string;
};

export type ClaimLink = {
  number: string;
  dealId: string | null;
  dealName?: string | null;
  aiStatusSuggestion?: string | null;
  url: string | null;
  searchError?: string | null;
};

export type HealthResponse = {
  ok: boolean;
  version: string;
  mailbox: string | null;
  mailboxCount?: number;
  configured: boolean;
  zohoConfigured?: boolean;
};

export type ViewId = "inbound" | "unread" | "responses" | "sent";

export type MailFolderId = "inbox" | "archive";
