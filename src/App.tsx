import { Fragment, useEffect, useMemo, useRef, useState } from "react";
import * as api from "./api";
import type { AttachmentMeta, ReplyAttachment } from "./api";
import { APP_VERSION, bulkUpdaterUrl, carrierResponsesClaimUrl, dealSearchUrl, getGraphMailbox, isRelatedListWidget } from "./config";
import { addressOf, bindImageFallbacks, displayName, formatFullDate, formatListDate, formatRecipient, formatRecipientAddresses, formatRecipients, initials, isFromMailbox, parseEmailList, recipientsFromText, replaceUnresolvedImages, replyAllRecipients, richestBody, senderColor, sortNewestFirst } from "./format";
import { matchSignedInDropdownUser, mergeUserDirectory, pickSelectedUser, userOptionEmails, type UserOption } from "./activeUsers";
import ChangeClaimStageModal from "./ChangeClaimStageModal";
import ClaimConfidenceModal from "./ClaimConfidenceModal";
import NewEmailModal from "./NewEmailModal";
import { formatSendReplyToLine } from "./replyTo";
import SendEmailTab from "./SendEmailTab";
import { CLAIM_CONFIDENCE_SUCCESS, CLAIM_STAGE_SUCCESS } from "./claimStage";
import { pickOriginalOutbound } from "./claims";
import { formatAiSuggestedStatus } from "./deals";
import type { ClaimLink, GraphMessage, MailFolderId, ViewId } from "./types";
import { buildCondataSignatureHtml } from "./signature";
import { initZohoWidget, fetchCrmUsers, markCrmUsersBootstrapDone, fetchCrmUserSignatureById, formatUnknownError, formatErrorDetails, isConnectionMissingError, GRAPH_SETUP_BANNER, resolveClaimFromWidgetContext, subscribeClaimDeepLink, isDealButtonPopup, openCarrierResponsesWebTab, closeZohoPopup, resizeWidgetToFullPage, resizeRelatedList, resetRelatedListHeight, listClaimThreadIdsForDeal, updateCurrentDealFollowUpDate, isCrmMessageId, proveZohoApiAccessToken, readZohoAccessTokenLog, type ZohoCrmUser } from "./zoho";
import { skipZdbConnection } from "./config";

type ListFilter = "all" | "unread";

type ContextMenuState = {
  x: number;
  y: number;
  ids: string[];
  mailbox: string;
};

function mergeClaimsForId(
  current: Record<string, ClaimLink[]>,
  id: string,
  incoming: ClaimLink[],
): Record<string, ClaimLink[]> {
  return { ...current, [id]: api.replaceClaimList(current[id], incoming) };
}

const LIST_FILTERS: { id: ListFilter; view: ViewId; label: string }[] = [
  { id: "all", view: "inbound", label: "All" },
  { id: "unread", view: "unread", label: "Unread" },
];

const MAIL_FOLDERS: { id: MailFolderId; label: string }[] = [
  { id: "inbox", label: "Inbox" },
  { id: "archive", label: "Archived" },
];

type MainAppTab = "inbox" | "send";

const PAGE_SIZES = [10, 20, 50] as const;
type PageSize = (typeof PAGE_SIZES)[number];
const DEFAULT_PAGE_SIZE: PageSize = 20;
const PAGE_SIZE_KEY = "carrierResponses_pageSize";

type PageSnapshot = {
  messages: GraphMessage[];
  nextLink?: string;
  leftover: GraphMessage[];
  hasMore: boolean;
};

function loadPageSize(): PageSize {
  if (typeof window === "undefined") return DEFAULT_PAGE_SIZE;
  try {
    const saved = Number(window.localStorage.getItem(PAGE_SIZE_KEY));
    if ((PAGE_SIZES as readonly number[]).includes(saved)) return saved as PageSize;
  } catch {
    /* private mode */
  }
  return DEFAULT_PAGE_SIZE;
}

function savePageSize(size: PageSize) {
  try {
    window.localStorage.setItem(PAGE_SIZE_KEY, String(size));
  } catch {
    /* private mode */
  }
}

function pageWindow(current: number, total: number, maxVisible = 5): number[] {
  if (total <= 0) return [];
  let start = Math.max(1, current - Math.floor(maxVisible / 2));
  const end = Math.min(total, start + maxVisible - 1);
  if (end - start < maxVisible - 1) start = Math.max(1, end - maxVisible + 1);
  const pages: number[] = [];
  for (let page = start; page <= end; page += 1) pages.push(page);
  return pages;
}

function ListPager({
  page,
  pageSize,
  total,
  totalKnown,
  hasMore,
  pageItemCount,
  onPage,
  onPageSize,
}: {
  page: number;
  pageSize: PageSize;
  total: number;
  totalKnown: boolean;
  hasMore: boolean;
  pageItemCount: number;
  onPage: (page: number) => void;
  onPageSize: (size: PageSize) => void;
}) {
  const totalPages = totalKnown ? Math.max(1, Math.ceil(total / pageSize) || 1) : Math.max(1, page);
  const safePage = totalKnown ? Math.min(Math.max(1, page), Math.max(totalPages, page)) : Math.max(1, page);
  const start = pageItemCount === 0 ? 0 : (safePage - 1) * pageSize + 1;
  const end = pageItemCount === 0 ? 0 : start + pageItemCount - 1;
  const info =
    pageItemCount === 0
      ? "0"
      : totalKnown && total > 0
        ? `${start}-${end} of ${total}`
        : hasMore
          ? `${start}-${end}+`
          : `${start}-${end}`;
  const pages = totalKnown ? pageWindow(safePage, totalPages) : [safePage];
  return (
    <div className="list-pager" aria-label="List pager">
      <label className="list-pager-size">
        <span>Show</span>
        <select
          aria-label="Messages per page"
          value={pageSize}
          onChange={(event) => onPageSize(Number(event.target.value) as PageSize)}
        >
          {PAGE_SIZES.map((size) => (
            <option key={size} value={size}>
              {size}
            </option>
          ))}
        </select>
      </label>
      <span className="list-pager-info">{info}</span>
      <div className="list-pager-nav">
        <button
          type="button"
          className="list-pager-btn"
          disabled={safePage <= 1}
          aria-label="Previous page"
          onClick={() => onPage(safePage - 1)}
        >
          Prev
        </button>
        {pages.map((number) => (
          <button
            key={number}
            type="button"
            className={`list-pager-btn${number === safePage ? " active" : ""}`}
            aria-current={number === safePage ? "page" : undefined}
            onClick={() => onPage(number)}
          >
            {number}
          </button>
        ))}
        <button
          type="button"
          className="list-pager-btn"
          disabled={!hasMore}
          aria-label="Next page"
          onClick={() => onPage(safePage + 1)}
        >
          Next
        </button>
      </div>
    </div>
  );
}

function htmlDoc(content: string, contentType?: string) {
  if (contentType === "text") {
    const escaped = content
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;");
    return `<pre style="font:14px/1.5 Segoe UI,sans-serif;white-space:pre-wrap;padding:16px;margin:0">${escaped}</pre>`;
  }
  const safe = replaceUnresolvedImages(content);
  return `<base target="_blank"><style>html,body{height:auto;overflow:visible}body{font:15px/1.55 Segoe UI,sans-serif;color:#1c1b19;margin:16px;word-wrap:break-word}img{max-width:100%;height:auto;font-size:0;color:transparent}img[data-cr-placeholder]{object-fit:contain;vertical-align:middle}a{color:#2f6fad}</style>${safe}<style>html,body{height:auto!important;max-height:none!important;overflow:visible!important}</style>`;
}

function RecipientFields({
  message,
  showFrom = false,
  extraRows,
}: {
  message: GraphMessage;
  showFrom?: boolean;
  extraRows?: [string, string][];
}) {
  const fromLine = showFrom ? formatRecipient(message.from || message.sender) : "";
  const toLine = formatRecipients(message.toRecipients);
  const replyToLine = formatRecipients(message.replyTo);
  const ccLine = formatRecipients(message.ccRecipients);
  const bccLine = formatRecipients(message.bccRecipients);
  const rows: [string, string][] = [];
  if (fromLine) rows.push(["From", fromLine]);
  if (toLine) rows.push(["To", toLine]);
  if (replyToLine) rows.push(["Reply-To", replyToLine]);
  if (ccLine) rows.push(["Cc", ccLine]);
  if (bccLine) rows.push(["Bcc", bccLine]);
  for (const row of extraRows || []) rows.push(row);
  if (!rows.length) return null;
  return (
    <div className="recipients">
      {rows.map(([label, value]) => (
        <Fragment key={label}>
          <span className="recip-label">{label}</span>
          <span className="recip-value">{value}</span>
        </Fragment>
      ))}
    </div>
  );
}

function measureEmailContentHeight(frame: HTMLIFrameElement, doc: Document): number {
  const body = doc.body;
  const html = doc.documentElement;
  if (!body) return 160;
  html.style.height = "auto";
  html.style.maxHeight = "none";
  html.style.overflow = "visible";
  body.style.height = "auto";
  body.style.maxHeight = "none";
  body.style.overflow = "visible";
  frame.style.setProperty("height", "12000px", "important");
  const frameH = frame.getBoundingClientRect().height || 12000;
  const top = body.getBoundingClientRect().top;
  let bottom = top;
  try {
    const range = doc.createRange();
    range.selectNodeContents(body);
    for (const rect of Array.from(range.getClientRects())) {
      if (rect.height < frameH - 20 && rect.bottom > bottom) bottom = rect.bottom;
    }
  } catch {
    /* keep element walk */
  }
  const visit = (node: Element) => {
    const box = node.getBoundingClientRect();
    const stretched = box.height >= frameH - 20;
    if (!stretched && box.bottom > bottom) bottom = box.bottom;
    for (const child of Array.from(node.children)) visit(child);
  };
  visit(body);
  return Math.max(Math.ceil(bottom - top + 12), 160);
}

function sizeMessageFrame(frame: HTMLIFrameElement, relatedList: boolean) {
  const doc = frame.contentDocument;
  if (!doc) return;
  const height = measureEmailContentHeight(frame, doc);
  const next = Math.max(height + 16, 160);
  frame.style.setProperty("height", `${next}px`, "important");
  frame.style.overflow = "hidden";
  if (relatedList) {
    resetRelatedListHeight();
    void resizeRelatedList();
  }
}

function MessageBody({ body }: { body?: GraphMessage["body"] | GraphMessage["uniqueBody"] }) {
  const relatedList = isRelatedListWidget();
  const srcDoc = htmlDoc(body?.content || "<p>(No content)</p>", body?.contentType);
  return (
    <iframe
      className="body-frame"
      sandbox="allow-same-origin allow-popups allow-popups-to-escape-sandbox"
      srcDoc={srcDoc}
      title="Email body"
      scrolling="no"
      onLoad={(event) => {
        const frame = event.currentTarget;
        bindImageFallbacks(frame.contentDocument);
        sizeMessageFrame(frame, relatedList);
        const doc = frame.contentDocument;
        for (const img of Array.from(doc?.images || [])) {
          img.addEventListener("load", () => sizeMessageFrame(frame, relatedList));
          img.addEventListener("error", () => sizeMessageFrame(frame, relatedList));
        }
      }}
    />
  );
}

function pickCommittedUser(query: string, filtered: UserOption[]): string | null {
  const q = query.trim().toLowerCase();
  if (!q) return null;
  if (q === "all" || q === "all users") return "";
  const exact = filtered.filter(
    (user) => user.label.toLowerCase() === q || user.address.toLowerCase() === q,
  );
  if (exact.length === 1) return exact[0].address;
  const starts = filtered.filter(
    (user) => user.label.toLowerCase().startsWith(q) || user.address.toLowerCase().startsWith(q),
  );
  if (starts.length === 1) return starts[0].address;
  if (filtered.length === 1) return filtered[0].address;
  if (filtered.length > 0) return filtered[0].address;
  return null;
}

function UserFilter({
  users,
  ready,
  value,
  locked,
  onChange,
}: {
  users: UserOption[];
  ready: boolean;
  value: string;
  locked: boolean;
  onChange: (address: string) => void;
}) {
  const [open, setOpen] = useState(false);
  const [filter, setFilter] = useState("");
  const wrapRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const selectedLabel = value
    ? users.find((user) => user.address.toLowerCase() === value.toLowerCase())?.label || value
    : "All Users";
  const query = filter.trim().toLowerCase();
  const filtered = query
    ? users.filter(
        (user) => user.label.toLowerCase().includes(query) || user.address.toLowerCase().includes(query),
      )
    : users;
  const showAllUsers = !query || "all users".includes(query);
  const interactive = ready && !locked;
  const candidate = query && filtered[0] ? filtered[0].address : "";

  const commit = (address: string) => {
    onChange(address);
    setOpen(false);
    setFilter("");
  };

  const commitFromQuery = () => {
    const address = pickCommittedUser(filter, filtered);
    if (address === null) return;
    commit(address);
  };

  useEffect(() => {
    if (locked) setOpen(false);
  }, [locked]);

  useEffect(() => {
    if (!open) return;
    const onDoc = (event: MouseEvent) => {
      if (!wrapRef.current?.contains(event.target as Node)) setOpen(false);
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") setOpen(false);
    };
    document.addEventListener("mousedown", onDoc);
    document.addEventListener("keydown", onKey);
    return () => {
      document.removeEventListener("mousedown", onDoc);
      document.removeEventListener("keydown", onKey);
    };
  }, [open]);

  useEffect(() => {
    if (!open) return;
    setFilter("");
    requestAnimationFrame(() => inputRef.current?.focus());
  }, [open]);

  useEffect(() => {
    if (!open) return;
    const q = filter.trim().toLowerCase();
    if (!q) return;
    const exact = filtered.filter(
      (user) => user.label.toLowerCase() === q || user.address.toLowerCase() === q,
    );
    if (exact.length !== 1) return;
    commit(exact[0].address);
    // commit closes the menu; avoid retriggering on the same keystrokes
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [filter, open]);

  return (
    <div className={locked ? "user-combobox user-combobox-locked" : "user-combobox"} ref={wrapRef}>
      <button
        type="button"
        id="user-filter"
        className="user-select"
        aria-haspopup="listbox"
        aria-expanded={open}
        aria-disabled={!interactive}
        disabled={!interactive}
        title={locked ? undefined : "Carrier Management users can change User"}
        onClick={() => {
          if (!interactive) return;
          setOpen((current) => !current);
        }}
      >
        {!ready ? "Loading users…" : selectedLabel}
      </button>
      {open && interactive && (
        <div className="user-combobox-panel">
          <input
            ref={inputRef}
            className="user-combobox-search"
            placeholder="Search users"
            value={filter}
            onChange={(event) => setFilter(event.target.value)}
            onKeyDown={(event) => {
              if (event.key !== "Enter") return;
              event.preventDefault();
              commitFromQuery();
            }}
            aria-label="Search users"
          />
          <ul className="user-combobox-list" role="listbox">
            {showAllUsers && (
              <li>
                <button
                  type="button"
                  role="option"
                  aria-selected={!value}
                  className={!value ? "active" : ""}
                  onClick={() => commit("")}
                >
                  All Users
                </button>
              </li>
            )}
            {filtered.map((user) => (
              <li key={user.address.toLowerCase()}>
                <button
                  type="button"
                  role="option"
                  aria-selected={value.toLowerCase() === user.address.toLowerCase()}
                  className={
                    value.toLowerCase() === user.address.toLowerCase() ||
                    candidate.toLowerCase() === user.address.toLowerCase()
                      ? "active"
                      : ""
                  }
                  onClick={() => commit(user.address)}
                >
                  {user.label}
                </button>
              </li>
            ))}
            {users.length === 0 && <li className="user-combobox-empty">No eligible users</li>}
            {users.length > 0 && !showAllUsers && filtered.length === 0 && (
              <li className="user-combobox-empty">No matching users</li>
            )}
          </ul>
        </div>
      )}
    </div>
  );
}

export default function App() {
  const [mainTab, setMainTab] = useState<MainAppTab>("inbox");
  const [mailbox, setMailbox] = useState(() => getGraphMailbox());
  const [mailFolder, setMailFolder] = useState<MailFolderId>("inbox");
  const [view, setView] = useState<ViewId>("inbound");
  const [query, setQuery] = useState("");
  const [debouncedQuery, setDebouncedQuery] = useState("");
  const [reloadKey, setReloadKey] = useState(0);
  const [messages, setMessages] = useState<GraphMessage[]>([]);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [thread, setThread] = useState<GraphMessage[]>([]);
  const [attachments, setAttachments] = useState<AttachmentMeta[]>([]);
  const [attachmentsById, setAttachmentsById] = useState<Record<string, AttachmentMeta[]>>({});
  const [loading, setLoading] = useState(true);
  const [detailLoading, setDetailLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [errorDetails, setErrorDetails] = useState("");
  const [detailError, setDetailError] = useState<string | null>(null);
  const [selectedUser, setSelectedUser] = useState("");
  const [claimsById, setClaimsById] = useState<Record<string, ClaimLink[]>>({});
  const [contextMenu, setContextMenu] = useState<ContextMenuState | null>(null);
  const [pickedIds, setPickedIds] = useState<Set<string>>(() => new Set());
  const [lastClickedIndex, setLastClickedIndex] = useState<number | null>(null);
  const [bulkStatus, setBulkStatus] = useState<string | null>(null);
  const [zohoUser, setZohoUser] = useState<ZohoCrmUser | null>(null);
  const [zohoUserStatus, setZohoUserStatus] = useState<"loading" | "ready">("loading");
  const [replyToUsers, setReplyToUsers] = useState<UserOption[]>([]);
  const [directoryReady, setDirectoryReady] = useState(false);
  const [usersReady, setUsersReady] = useState(false);
  const [zohoOAuthLog, setZohoOAuthLog] = useState<string | null>(null);
  const [userLocked, setUserLocked] = useState(false);
  const [loadedDetailId, setLoadedDetailId] = useState<string | null>(null);
  const [searchedEmails, setSearchedEmails] = useState<string[]>([]);
  const [pageSize, setPageSize] = useState<PageSize>(loadPageSize);
  const [listPage, setListPage] = useState(1);
  const [listEpoch, setListEpoch] = useState(0);
  const [hasMore, setHasMore] = useState(false);
  const [folderTotal, setFolderTotal] = useState<number | null>(null);
  const [folderUnread, setFolderUnread] = useState<number | null>(null);
  const [knownMatchCount, setKnownMatchCount] = useState(0);
  const [knownMatchPartial, setKnownMatchPartial] = useState(false);
  const [listSearching, setListSearching] = useState(false);
  const [stageModalOpen, setStageModalOpen] = useState(false);
  const [confidenceModalOpen, setConfidenceModalOpen] = useState(false);
  const [actionsOpen, setActionsOpen] = useState(false);
  const actionsRef = useRef<HTMLDivElement>(null);
  const [stageSuccess, setStageSuccess] = useState<string | null>(null);
  const [composeReplyId, setComposeReplyId] = useState<string | null>(null);
  const [composeReplyText, setComposeReplyText] = useState("");
  const [composeReplySending, setComposeReplySending] = useState(false);
  const [composeReplyError, setComposeReplyError] = useState<string | null>(null);
  const [replySentNotice, setReplySentNotice] = useState<string | null>(null);
  const [crmSignatureHtml, setCrmSignatureHtml] = useState(buildCondataSignatureHtml(""));
  const [composeTo, setComposeTo] = useState("");
  const [composeCc, setComposeCc] = useState("");
  const [composeReplyToLine, setComposeReplyToLine] = useState("");
  const [composeFiles, setComposeFiles] = useState<File[]>([]);
  const composeFileInputRef = useRef<HTMLInputElement | null>(null);
  const composeSignatureRef = useRef<HTMLDivElement | null>(null);
  const [newEmailMessages, setNewEmailMessages] = useState<GraphMessage[] | null>(null);
  const [claimFilter, setClaimFilter] = useState("");
  const [relatedListClaimError, setRelatedListClaimError] = useState("");
  const relatedList = isRelatedListWidget();
  const pageCacheRef = useRef<Map<number, PageSnapshot>>(new Map());
  const openMessageIdRef = useRef<string | null>(null);
  const listGenRef = useRef(0);
  const listLoadIdRef = useRef(0);
  const claimThreadIdsRef = useRef<string[] | null>(null);
  const pendingSelectIdRef = useRef<string | null>(null);
  const selectedUserOption = useMemo(
    () =>
      selectedUser
        ? replyToUsers.find((user) => user.address.toLowerCase() === selectedUser.toLowerCase()) || null
        : null,
    [replyToUsers, selectedUser],
  );
  const selectedUserEmails = useMemo(
    () => (selectedUserOption ? userOptionEmails(selectedUserOption) : parseEmailList(selectedUser)),
    [selectedUserOption, selectedUser],
  );
  const listMessages = useMemo(
    () => (view === "unread" ? messages.filter((message) => message.isRead === false) : messages),
    [messages, view],
  );
  const safeListPage = Math.max(1, listPage);
  const pagedMessages = listMessages;
  const allUsersMode = !selectedUser;
  const searchActive = Boolean(debouncedQuery.trim());
  const folderCountsUsable = allUsersMode && !searchActive;
  const pagerTotalKnown = folderCountsUsable && (view === "unread" ? folderUnread != null : folderTotal != null);
  const pagerTotal = view === "unread" ? folderUnread || 0 : folderTotal || 0;
  const paneReady = Boolean(selectedId && loadedDetailId === selectedId && !detailLoading);
  const selected = paneReady
    ? thread.find((message) => message.id === selectedId) || thread[thread.length - 1]
    : undefined;
  const selectedMailbox = selected?.mailbox || mailbox;
  const visibleClaims = paneReady && selectedId ? claimsById[selectedId] || [] : [];
  const threadMessages = useMemo(() => sortNewestFirst(thread), [thread]);
  const originalOutbound = useMemo(() => {
    return pickOriginalOutbound(threadMessages, selectedMailbox);
  }, [threadMessages, selectedMailbox]);
  const originalOutboundId = originalOutbound?.id || null;
  const latestInboundId = useMemo(() => {
    return (
      threadMessages.find((item) => !isFromMailbox(item, selectedMailbox))?.id ||
      threadMessages[0]?.id ||
      null
    );
  }, [threadMessages, selectedMailbox]);

  useEffect(() => {
    setComposeReplyId(null);
    setComposeReplyText("");
    setComposeReplyError(null);
    setComposeReplySending(false);
    setComposeTo("");
    setComposeCc("");
    setComposeReplyToLine("");
    setComposeFiles([]);
  }, [selectedId]);

  useEffect(() => {
    if (!composeReplyId) {
      const empty = buildCondataSignatureHtml("");
      setCrmSignatureHtml(empty);
      if (composeSignatureRef.current) composeSignatureRef.current.innerHTML = empty;
      return;
    }
    let cancelled = false;
    fetchCrmUserSignatureById(zohoUser?.id || "")
      .then((row) => {
        if (cancelled) return;
        const html = buildCondataSignatureHtml(row.signature);
        setCrmSignatureHtml(html);
        if (composeSignatureRef.current) composeSignatureRef.current.innerHTML = html;
      })
      .catch(() => {
        if (cancelled) return;
        const html = buildCondataSignatureHtml("");
        setCrmSignatureHtml(html);
        if (composeSignatureRef.current) composeSignatureRef.current.innerHTML = html;
      });
    return () => {
      cancelled = true;
    };
  }, [composeReplyId, zohoUser?.id]);

  useEffect(() => {
    if (!usersReady) return;
    api
      .getHealth()
      .then((health) => {
        if (health.mailbox) setMailbox(health.mailbox);
      })
      .catch(() => undefined);
  }, [reloadKey, usersReady]);

  useEffect(() => {
    let cancelled = false;
    void (async () => {
      try {
        const user = await initZohoWidget();
        if (!cancelled) setZohoUser(user);
      } catch {
        if (!cancelled) setZohoUser(null);
      } finally {
        if (!cancelled) setZohoUserStatus("ready");
      }
      if (relatedList) {
        markCrmUsersBootstrapDone();
        if (!cancelled) setDirectoryReady(true);
        return;
      }
      if (skipZdbConnection()) {
        try {
          await proveZohoApiAccessToken();
          if (!cancelled) setZohoOAuthLog(readZohoAccessTokenLog()?.line ?? null);
        } catch (tokenErr) {
          console.warn("Zoho access_token mint failed", tokenErr);
          if (!cancelled) setZohoOAuthLog(formatUnknownError(tokenErr));
        }
      }
      try {
        const directory = await fetchCrmUsers();
        if (cancelled) return;
        setReplyToUsers(mergeUserDirectory(directory));
        if (skipZdbConnection() && !cancelled) {
          const line = readZohoAccessTokenLog()?.line;
          if (line) setZohoOAuthLog(line);
        }
      } catch (error) {
        console.warn("Could not load Zoho CRM users for the User dropdown", error);
        if (cancelled) return;
        setReplyToUsers([]);
      } finally {
        if (!cancelled) setDirectoryReady(true);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, []);

  useEffect(() => {
    if (relatedList) {
      if (zohoUserStatus !== "ready") return;
    } else if (!directoryReady || zohoUserStatus !== "ready") {
      return;
    }
    let cancelled = false;
    const match = matchSignedInDropdownUser(zohoUser?.email, replyToUsers);
    const queryUser = String(new URLSearchParams(window.location.search).get("user") || "").trim();
    const applyClaim = (claim: string) => {
      if (cancelled || !claim) return;
      setClaimFilter(claim);
      setQuery(claim);
      setDebouncedQuery(claim);
      setRelatedListClaimError("");
    };
    const stopClaim = subscribeClaimDeepLink(applyClaim);

    if (relatedList) {
      setUserLocked(false);
      setSelectedUser("");
      setUsersReady(true);
      void resizeRelatedList();
      void resolveClaimFromWidgetContext()
        .then((claim) => {
          if (cancelled) return;
          if (claim) applyClaim(claim);
          else setRelatedListClaimError("This Deal has no claim number in Deal Name.");
        })
        .catch(() => {
          if (cancelled) return;
          setRelatedListClaimError("This Deal has no claim number in Deal Name.");
        });
      return () => {
        cancelled = true;
        stopClaim();
      };
    }

    setUserLocked(false);
    setSelectedUser((current) => {
      if (match) return match.address;
      if (queryUser.includes("@")) return queryUser;
      return pickSelectedUser(current, replyToUsers);
    });
    setUsersReady(true);

    const resolveClaim = async () => {
      const claim = await resolveClaimFromWidgetContext();
      if (cancelled) return;
      if (claim && isDealButtonPopup() && !isRelatedListWidget()) {
        const opened = await openCarrierResponsesWebTab(claim);
        if (opened) {
          await closeZohoPopup();
          return;
        }
        await resizeWidgetToFullPage();
      }
      applyClaim(claim);
    };

    void resolveClaim().catch(() => {
      if (cancelled) return;
    });
    return () => {
      cancelled = true;
      stopClaim();
    };
  }, [directoryReady, zohoUserStatus, zohoUser, replyToUsers, relatedList]);

  useEffect(() => {
    if (!relatedList) return;
    document.documentElement.classList.add("related-list-app");
    document.body.classList.add("related-list-app");
    void resizeRelatedList();
    const root = document.getElementById("root");
    let resizeTimer = 0;
    const observer = root && typeof ResizeObserver !== "undefined"
      ? new ResizeObserver(() => {
          window.clearTimeout(resizeTimer);
          resizeTimer = window.setTimeout(() => {
            void resizeRelatedList();
          }, 80);
        })
      : null;
    if (root && observer) observer.observe(root);
    return () => {
      observer?.disconnect();
      document.documentElement.classList.remove("related-list-app");
      document.body.classList.remove("related-list-app");
    };
  }, [relatedList]);

  useEffect(() => {
    if (!relatedList) return;
    resetRelatedListHeight();
    void resizeRelatedList();
  }, [relatedList, listMessages.length, thread.length, paneReady, selectedId]);

  useEffect(() => {
    const timer = window.setTimeout(() => setDebouncedQuery(query), 400);
    return () => window.clearTimeout(timer);
  }, [query]);

  function beginListReset() {
    claimThreadIdsRef.current = null;
    listGenRef.current = api.invalidateListFetches();
    api.invalidateDetailFetches();
    pageCacheRef.current = new Map();
    setMessages([]);
    setSelectedId(null);
    setThread([]);
    setLoadedDetailId(null);
    setPickedIds(new Set());
    setLastClickedIndex(null);
    setLoading(true);
    setError(null);
    setErrorDetails("");
    setListSearching(false);
    setHasMore(false);
    setKnownMatchCount(0);
    setKnownMatchPartial(false);
    setListPage(1);
  }

  useEffect(() => {
    if (relatedList && view !== "inbound") setView("inbound");
  }, [relatedList, view]);

  useEffect(() => {
    if (relatedList) return;
    if (!usersReady) return;
    beginListReset();
    setListEpoch((value) => value + 1);
    // beginListReset reads the latest setters; folder/user/search changes must cancel leftover 1.3.0 scans.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mailFolder, view, debouncedQuery, reloadKey, selectedUser, selectedUserEmails, pageSize, usersReady, relatedList]);

  useEffect(() => {
    if (!relatedList || !usersReady) return;
    const claim = String(claimFilter || "").trim();
    if (!claim) {
      setMessages([]);
      setSelectedId(null);
      setLoading(!relatedListClaimError);
      setListSearching(false);
      return;
    }
    let cancelled = false;
    const loadId = ++listLoadIdRef.current;
    setLoading(true);
    setError(null);
    setErrorDetails("");
    setListSearching(false);
    const load = async () => {
      const data = await api.loadRelatedClaimThreads(
        claim,
        listClaimThreadIdsForDeal(undefined, claim).catch(() => []),
        {
          onRows: (rows) => {
            if (cancelled || listLoadIdRef.current !== loadId) return;
            setMessages(rows);
            setLoading(false);
            setHasMore(false);
            setKnownMatchCount(rows.length);
            setSelectedId((current) => {
              const pending = pendingSelectIdRef.current;
              if (pending && rows.some((row) => row.id === pending)) {
                pendingSelectIdRef.current = null;
                return pending;
              }
              return current && rows.some((row) => row.id === current) ? current : rows[0]?.id || null;
            });
          },
        },
      );
      if (cancelled || listLoadIdRef.current !== loadId) return;
      const rows = data.value || [];
      setMessages(rows);
      setHasMore(false);
      setKnownMatchCount(rows.length);
      setKnownMatchPartial(false);
      setSelectedId((current) => {
        const pending = pendingSelectIdRef.current;
        if (pending && rows.some((row) => row.id === pending)) {
          pendingSelectIdRef.current = null;
          return pending;
        }
        return current && rows.some((row) => row.id === current) ? current : rows[0]?.id || null;
      });
      if (data.mailboxes?.[0]) setMailbox(data.mailboxes[0]);
    };
    load()
      .catch((err: unknown) => {
        if (cancelled || listLoadIdRef.current !== loadId) return;
        setError(formatUnknownError(err));
        setErrorDetails(isConnectionMissingError(err) ? formatErrorDetails(err) : "");
        setMessages([]);
        setHasMore(false);
      })
      .finally(() => {
        if (listLoadIdRef.current === loadId) setLoading(false);
        void resizeRelatedList();
      });
    return () => {
      cancelled = true;
    };
  }, [relatedList, usersReady, claimFilter, relatedListClaimError, reloadKey, pageSize]);

  useEffect(() => {
    if (!usersReady || !selectedUser) {
      setFolderTotal(null);
      setFolderUnread(null);
    }
    if (relatedList || !usersReady || selectedUser) return;
    let cancelled = false;
    const generation = listGenRef.current;
    api
      .getMailFolder(mailFolder, generation)
      .then((folder) => {
        if (cancelled) return;
        setFolderTotal(typeof folder.totalItemCount === "number" ? folder.totalItemCount : null);
        setFolderUnread(typeof folder.unreadItemCount === "number" ? folder.unreadItemCount : null);
      })
      .catch((err: unknown) => {
        if (cancelled || api.isListFetchSuperseded(err)) return;
        setFolderTotal(null);
        setFolderUnread(null);
      });
    return () => {
      cancelled = true;
    };
  }, [mailFolder, reloadKey, selectedUser, usersReady, relatedList]);

  useEffect(() => {
    if (relatedList) return;
    if (!usersReady || !listEpoch) return;
    let cancelled = false;
    const generation = listGenRef.current;
    const cache = pageCacheRef.current;
    const applySnapshot = (snap: PageSnapshot) => {
      setMessages(snap.messages);
      setHasMore(snap.hasMore);
      let known = 0;
      let lastHasMore = false;
      let maxPage = 0;
      for (const [number, item] of cache) {
        known += item.messages.length;
        if (number > maxPage) {
          maxPage = number;
          lastHasMore = item.hasMore;
        }
      }
      const last = cache.get(maxPage);
      if (last?.leftover.length) known += last.leftover.length;
      setKnownMatchCount(known);
      setKnownMatchPartial(lastHasMore);
      setSelectedId((current) => {
        if (current && snap.messages.some((message) => message.id === current)) return current;
        return snap.messages[0]?.id || null;
      });
    };

    const cached = cache.get(listPage);
    if (cached) {
      applySnapshot(cached);
      setLoading(false);
      return;
    }

    const loadId = ++listLoadIdRef.current;
    if (listPage === 1 && !cache.size) {
      setMessages([]);
      setSelectedId(null);
      setThread([]);
      setLoadedDetailId(null);
    }
    setLoading(true);
    setError(null);
    setErrorDetails("");
    setListSearching(false);

    const applyPage = (page: number, data: api.MessageListPage) => {
      const snap: PageSnapshot = {
        messages: data.value || [],
        nextLink: data.nextLink,
        leftover: data.leftover || [],
        hasMore: Boolean(data.hasMore),
      };
      cache.set(page, snap);
      setSearchedEmails(data.searchedEmails?.length ? data.searchedEmails : selectedUserEmails);
      if (data.mailboxes?.[0]) setMailbox(data.mailboxes[0]);
      setListSearching(Boolean(data.searching));
      if (page === listPage || (page === 1 && listPage === 1)) applySnapshot(snap);
      return snap;
    };

    const load = async () => {
      let target = listPage;
      for (let page = 1; page <= target; page += 1) {
        if (cancelled || listLoadIdRef.current !== loadId) return;
        const hit = cache.get(page);
        if (hit) {
          if (page === target) applySnapshot(hit);
          if (!hit.hasMore && page < target) {
            target = page;
            setListPage(page);
            applySnapshot(hit);
            break;
          }
          continue;
        }
        const prev = cache.get(page - 1);
        let data: api.MessageListPage;
        if (relatedList && claimFilter) {
          if (!claimThreadIdsRef.current) {
            claimThreadIdsRef.current = await listClaimThreadIdsForDeal(undefined, claimFilter);
          }
          const threadIds = claimThreadIdsRef.current;
          data = await api.getClaimThreadMessages(threadIds, mailFolder, {
            unread: false,
            top: pageSize,
            leftover: page > 1 ? prev?.leftover : undefined,
            generation,
            claimNumber: claimFilter,
          });
          if (!data.value?.length) {
            const fallback = await api.getMessages(
              "inbound",
              claimFilter,
              "",
              mailFolder,
              {
                top: pageSize,
                leftover: page > 1 ? prev?.leftover : undefined,
                generation,
              },
            );
            if (threadIds.length) {
              const related = (fallback.value || []).filter((message) => {
                const match = String(message.subject || "").match(/Thread\s*ID\s*[:#-]?\s*(\d+)/i);
                return Boolean(match && threadIds.includes(match[1]));
              });
              data = related.length ? { ...fallback, value: related, leftover: [] } : fallback;
            } else {
              data = fallback;
            }
          }
        } else {
          data = await api.getMessages(
            view === "unread" ? "unread" : "inbound",
            debouncedQuery,
            selectedUserEmails,
            mailFolder,
            {
              top: pageSize,
              nextLink: page > 1 ? prev?.nextLink : undefined,
              leftover: page > 1 ? prev?.leftover : undefined,
              generation,
              onListUpdate: (pageUpdate) => {
                if (cancelled || listLoadIdRef.current !== loadId || listGenRef.current !== generation) return;
                applyPage(1, pageUpdate);
              },
            },
          );
        }
        if (cancelled || listLoadIdRef.current !== loadId) return;
        const snap = applyPage(page, data);
        if (!snap.hasMore && page < target) {
          target = page;
          setListPage(page);
          break;
        }
        if (!snap.messages.length && page > 1) {
          const fallback = cache.get(page - 1);
          if (fallback) {
            setListPage(page - 1);
            applySnapshot(fallback);
          }
          break;
        }
      }
    };

    load()
      .catch((err: unknown) => {
        if (cancelled || listLoadIdRef.current !== loadId || api.isListFetchSuperseded(err)) return;
        setError(formatUnknownError(err));
        setErrorDetails(isConnectionMissingError(err) ? formatErrorDetails(err) : "");
        setMessages([]);
        setHasMore(false);
        setSearchedEmails(selectedUserEmails);
      })
      .finally(() => {
        if (listLoadIdRef.current === loadId) setLoading(false);
        if (relatedList) void resizeRelatedList();
      });
    return () => {
      cancelled = true;
    };
    // listEpoch resets when folder / view / search / user / page size / refresh change.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [listPage, listEpoch, usersReady, claimFilter, relatedList]);

  useEffect(() => {
    setSelectedId((current) => {
      if (current && listMessages.some((message) => message.id === current)) return current;
      return listMessages[0]?.id || null;
    });
  }, [selectedUser, listMessages]);

  useEffect(() => {
    setStageModalOpen(false);
    setStageSuccess(null);
  }, [selectedId]);

  useEffect(() => {
    if (!stageSuccess) return;
    const timer = window.setTimeout(() => setStageSuccess(null), 8000);
    return () => window.clearTimeout(timer);
  }, [stageSuccess]);

  useEffect(() => {
    if (!selectedId) {
      api.invalidateDetailFetches();
      setThread([]);
      setAttachments([]);
      setAttachmentsById({});
      setLoadedDetailId(null);
      openMessageIdRef.current = null;
      return;
    }
    const box = messages.find((item) => item.id === selectedId)?.mailbox || mailbox;
    if (!box) return;
    const loadId = selectedId;
    openMessageIdRef.current = loadId;
    let cancelled = false;
    const detailGen = api.invalidateDetailFetches();
    setDetailLoading(true);
    setDetailError(null);
    setLoadedDetailId(null);
    setThread([]);
    setAttachments([]);
    setAttachmentsById({});
    const load = async () => {
      const detail = await api.getMessage(box, loadId, detailGen);
      if (!cancelled && openMessageIdRef.current === loadId) {
        setThread([detail]);
        setLoadedDetailId(loadId);
        setDetailLoading(false);
      }
      const opened = await api.openThread(box, detail, detailGen);
      const conversation = opened.value?.length ? opened.value : [detail];
      const claims = api.mergeClaimLists(
        api.previewClaims(conversation, box),
        opened.claims || [],
      );
      if (!cancelled && openMessageIdRef.current === loadId) {
        setThread(conversation);
        setClaimsById((current) => mergeClaimsForId(current, loadId, claims));
      }
      void api.prepareThreadBodies(box, conversation, loadId, detailGen).then((prepared) => {
        if (cancelled || openMessageIdRef.current !== loadId) return;
        setThread(prepared.messages);
        setAttachments(prepared.files);
        setAttachmentsById(prepared.filesById);
      }).catch((err: unknown) => {
        if (api.isListFetchSuperseded(err)) return;
        console.warn("attachments after email paint", err);
      });
      void api.loadRelatedClaims(box, loadId, conversation).then((related) => {
        if (cancelled || openMessageIdRef.current !== loadId) return;
        setClaimsById((current) =>
          mergeClaimsForId(current, loadId, api.mergeClaimLists(claims, related.claims || [])),
        );
      }).catch(() => undefined);
      // Opening a message must not mark it read or move it to Archive.
    };
    load()
      .catch((err: unknown) => {
        if (cancelled || openMessageIdRef.current !== loadId || api.isListFetchSuperseded(err)) return;
        setDetailError(formatUnknownError(err));
        setThread([]);
        setAttachments([]);
        setAttachmentsById({});
        setLoadedDetailId(null);
      })
      .finally(() => {
        if (!cancelled && openMessageIdRef.current === loadId) setDetailLoading(false);
      });
    return () => {
      cancelled = true;
    };
    // messages is omitted so mark-as-read does not refetch the thread.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectedId, mailbox, reloadKey]);

  useEffect(() => {
    if (!selectedId || loadedDetailId !== selectedId || !thread.length) return;
    const box = thread.find((item) => item.id === selectedId)?.mailbox || mailbox;
    if (!box) return;
    const fromVisible = api.previewClaims(thread, box);
    if (!fromVisible.length) return;
    setClaimsById((current) => mergeClaimsForId(current, selectedId, fromVisible));
  }, [selectedId, loadedDetailId, mailbox, thread]);

  useEffect(() => {
    setPickedIds(new Set());
    setLastClickedIndex(null);
  }, [listPage, listEpoch]);

  useEffect(() => {
    if (!contextMenu) return;
    const close = () => setContextMenu(null);
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") close();
    };
    window.addEventListener("click", close);
    window.addEventListener("scroll", close, true);
    window.addEventListener("keydown", onKey);
    return () => {
      window.removeEventListener("click", close);
      window.removeEventListener("scroll", close, true);
      window.removeEventListener("keydown", onKey);
    };
  }, [contextMenu]);

  useEffect(() => {
    if (!actionsOpen) return;
    const onDoc = (event: MouseEvent) => {
      if (!actionsRef.current?.contains(event.target as Node)) setActionsOpen(false);
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") setActionsOpen(false);
    };
    document.addEventListener("mousedown", onDoc);
    window.addEventListener("keydown", onKey);
    return () => {
      document.removeEventListener("mousedown", onDoc);
      window.removeEventListener("keydown", onKey);
    };
  }, [actionsOpen]);

  function setMessageReadState(id: string, isRead: boolean) {
    setMessages((items) => items.map((message) => (message.id === id ? { ...message, isRead } : message)));
    const snap = pageCacheRef.current.get(listPage);
    if (snap) snap.messages = snap.messages.map((message) => (message.id === id ? { ...message, isRead } : message));
  }

  async function markOpenedMessageRead(message: GraphMessage) {
    const id = message.id;
    if (!id || message.isRead === true || isCrmMessageId(id)) return;
    setMessageReadState(id, true);
    setFolderUnread((count) => (count == null ? count : Math.max(0, count - 1)));
    try {
      await api.markRead(message.mailbox || mailbox, id, true);
    } catch (err: unknown) {
      console.warn("mark opened email read failed", err);
      setMessageReadState(id, false);
      setFolderUnread((count) => (count == null ? count : count + 1));
    }
  }

  function openMessage(message: GraphMessage, index: number) {
    setPickedIds(new Set([message.id]));
    setLastClickedIndex(index);
    setSelectedId(message.id);
    void markOpenedMessageRead(message);
  }

  async function markMessageUnread(item: ContextMenuState) {
    setContextMenu(null);
    const id = item.ids[0];
    if (!id) return;
    try {
      await api.markRead(item.mailbox || mailbox, id, false);
      setMessageReadState(id, false);
      setFolderUnread((count) => (count == null ? count : count + 1));
    } catch (err: unknown) {
      setDetailError(formatUnknownError(err));
    }
  }

  function removeMovedMessages(moved: GraphMessage[]) {
    if (!moved.length) return;
    const ids = new Set(moved.map((message) => message.id));
    setMessages((items) => items.filter((item) => !ids.has(item.id)));
    const snap = pageCacheRef.current.get(listPage);
    if (snap) snap.messages = snap.messages.filter((item) => !ids.has(item.id));
    setFolderTotal((count) => (count == null ? count : Math.max(0, count - moved.length)));
    const unreadMoved = moved.filter((message) => message.isRead === false).length;
    if (unreadMoved) setFolderUnread((count) => (count == null ? count : Math.max(0, count - unreadMoved)));
    setKnownMatchCount((count) => Math.max(0, count - moved.length));
    if (selectedId && ids.has(selectedId)) {
      setSelectedId(null);
      setThread([]);
      setLoadedDetailId(null);
    }
  }

  function togglePicked(id: string) {
    setPickedIds((current) => {
      const next = new Set(current);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  }

  function selectRange(toIndex: number) {
    const from = lastClickedIndex == null ? toIndex : lastClickedIndex;
    const start = Math.min(from, toIndex);
    const end = Math.max(from, toIndex);
    const next = new Set<string>();
    for (let i = start; i <= end; i += 1) {
      const id = pagedMessages[i]?.id;
      if (id) next.add(id);
    }
    setPickedIds(next);
    if (lastClickedIndex == null) setLastClickedIndex(toIndex);
  }

  async function moveMessagesByIds(destination: "archive" | "inbox", ids: string[]) {
    setContextMenu(null);
    const unique = [...new Set(ids)];
    let targets = pagedMessages.filter((message) => unique.includes(message.id));
    if (!targets.length) return;
    targets = targets.filter((message) => !isCrmMessageId(message.id));
    if (!targets.length) {
      setError("This email is only in Zoho CRM, so it cannot be archived from Outlook.");
      return;
    }
    const n = targets.length;
    const confirmText =
      destination === "archive"
        ? n === 1
          ? "Archive this email?"
          : `Archive ${n} emails?`
        : n === 1
          ? "Move this email back to Inbox?"
          : `Move ${n} emails to Inbox?`;
    if (!window.confirm(confirmText)) return;
    setError(null);
    setErrorDetails("");
    const succeeded: GraphMessage[] = [];
    const failures: string[] = [];
    for (let i = 0; i < targets.length; i += 1) {
      const message = targets[i];
      setBulkStatus(`Moving ${i + 1} of ${n}…`);
      const box = message.mailbox || mailbox;
      try {
        if (destination === "archive") await api.archiveMessage(box, message.id);
        else await api.unarchiveMessage(box, message.id);
        succeeded.push(message);
      } catch (err: unknown) {
        const label = message.subject || displayName(message.from) || message.id;
        failures.push(`${label}: ${formatUnknownError(err)}`);
      }
    }
    setBulkStatus(null);
    if (succeeded.length && !(relatedList && destination === "archive")) {
      removeMovedMessages(succeeded);
    }
    setPickedIds(new Set());
    setLastClickedIndex(null);
    if (failures.length) {
      const verb = destination === "archive" ? "Archived" : "Moved";
      setError(`${verb} ${succeeded.length} of ${n}. ${failures.length} failed. ${failures.join(" · ")}`);
    }
  }

  async function markClaimFollowedUp() {
    try {
      await updateCurrentDealFollowUpDate({
        claimNumber: claimFilter,
        claimDealIds: visibleClaims.map((claim) => claim.dealId || "").filter(Boolean),
      });
    } catch (err: unknown) {
      console.warn("Follow_Up_Date update failed", err);
    }
  }

  async function archiveInboxMessage(message: GraphMessage) {
    await moveMessagesByIds("archive", [message.id]);
  }

  async function unarchiveArchivedMessage(message: GraphMessage) {
    await moveMessagesByIds("inbox", [message.id]);
  }

  function openReplyAll(message: GraphMessage) {
    const box = message.mailbox || mailbox;
    const recipients = replyAllRecipients(message, box);
    setComposeReplyId(message.id);
    setComposeReplyError(null);
    setReplySentNotice(null);
    setComposeTo(formatRecipientAddresses(recipients.to));
    setComposeCc(formatRecipientAddresses(recipients.cc));
    setComposeReplyToLine(
      formatRecipientAddresses(originalOutbound?.replyTo) || formatSendReplyToLine(zohoUser, box),
    );
    setComposeFiles([]);
  }

  async function fileToReplyAttachment(file: File): Promise<ReplyAttachment> {
    const buffer = await file.arrayBuffer();
    const bytes = new Uint8Array(buffer);
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
    }
    return {
      name: file.name,
      contentType: file.type || "application/octet-stream",
      size: file.size,
      contentBytes: btoa(binary),
    };
  }

  async function sendReplyAll(message: GraphMessage) {
    const text = composeReplyText.trim();
    if (!text) {
      setComposeReplyError("Write a reply before sending.");
      return;
    }
    const toRecipients = recipientsFromText(composeTo);
    if (!toRecipients.length) {
      setComposeReplyError("Add at least one recipient.");
      return;
    }
    const ccRecipients = recipientsFromText(composeCc);
    const replyTo = recipientsFromText(composeReplyToLine);
    const signatureHtml =
      composeSignatureRef.current?.innerHTML?.trim() || crmSignatureHtml;
    setComposeReplySending(true);
    setComposeReplyError(null);
    try {
      const attachments = await Promise.all(composeFiles.map((file) => fileToReplyAttachment(file)));
      await api.replyAll(message.mailbox || selectedMailbox, message.id, text, {
        toRecipients,
        ccRecipients,
        replyTo,
        signatureHtml,
        originalMessageId: originalOutbound?.id,
        conversationId: message.conversationId || originalOutbound?.conversationId,
        attachments,
      });
      setComposeReplyId(null);
      setComposeReplyText("");
      setComposeTo("");
      setComposeCc("");
      setComposeReplyToLine("");
      setComposeFiles([]);
      setReplySentNotice("Reply sent.");
      await markClaimFollowedUp();
      api.clearMailCache();
      api.invalidateListFetches();
      claimThreadIdsRef.current = null;
      setReloadKey((value) => value + 1);
    } catch (err: unknown) {
      setComposeReplyError(formatUnknownError(err));
    } finally {
      setComposeReplySending(false);
    }
  }

  const listFilter: ListFilter = view === "unread" ? "unread" : "all";
  const pickedCount = pickedIds.size;
  const allPicked = pagedMessages.length > 0 && pagedMessages.every((message) => pickedIds.has(message.id));
  const somePicked = pagedMessages.some((message) => pickedIds.has(message.id));
  const showGraphHostBanner = Boolean(
    error && isConnectionMissingError(error) && !listMessages.length,
  );

  function changePageSize(size: PageSize) {
    if (size === pageSize) return;
    setPageSize(size);
    savePageSize(size);
    setListPage(1);
  }
  const allBadge = allUsersMode
    ? folderTotal != null
      ? folderTotal
      : null
    : knownMatchCount
      ? `${knownMatchCount}${knownMatchPartial && view !== "unread" ? "+" : ""}`
      : 0;
  const unreadBadge = allUsersMode
    ? folderUnread != null
      ? folderUnread
      : null
    : view === "unread"
      ? knownMatchCount
        ? `${knownMatchCount}${knownMatchPartial ? "+" : ""}`
        : 0
      : null;
  const showInboxMail = relatedList || mainTab === "inbox";

  return (
    <div
      className={
        relatedList
          ? "app related-list-app outlook-inbox"
          : mainTab === "send"
            ? "app send-email-mode"
            : "app"
      }
    >
      {!relatedList && (
        <div className="top-bar-wrap">
          <header className="top-bar">
            <div className="top-bar-left">
              <div className="top-bar-user">
                <label htmlFor="user-filter">User</label>
                <UserFilter
                  users={replyToUsers}
                  ready={usersReady}
                  value={selectedUser}
                  locked={userLocked}
                  onChange={(address) => {
                    if (userLocked) return;
                    beginListReset();
                    setSelectedUser(address);
                  }}
                />
                {usersReady && replyToUsers.length === 0 && (
                  <span className="user-select-note">No eligible users</span>
                )}
                {zohoOAuthLog ? <span className="status-debug zoho-oauth-log">{zohoOAuthLog}</span> : null}
              </div>
              {mainTab === "inbox" && (
                <div className="folder-switch" role="tablist" aria-label="Mail folder">
                  {MAIL_FOLDERS.map((item) => (
                    <button
                      key={item.id}
                      type="button"
                      role="tab"
                      aria-selected={mailFolder === item.id}
                      className={mailFolder === item.id ? "active" : ""}
                      onClick={() => {
                        if (mailFolder === item.id) return;
                        beginListReset();
                        setMailFolder(item.id);
                        setFolderTotal(null);
                        setFolderUnread(null);
                      }}
                    >
                      {item.label}
                    </button>
                  ))}
                </div>
              )}
            </div>
            <div className="top-bar-right">
              <span className="app-version" title={`Carrier Responses ${APP_VERSION}`}>
                {APP_VERSION}
              </span>
              <div
                className="crm-user-compact"
                title={
                  zohoUser
                    ? [zohoUser.name, zohoUser.email, zohoUser.id].filter(Boolean).join(" · ")
                    : undefined
                }
              >
                {zohoUser?.name || (zohoUserStatus === "loading" ? "Connecting…" : "Not signed in")}
              </div>
            </div>
          </header>
          <nav className="app-main-tabs" role="tablist" aria-label="Carrier Responses sections">
            <button
              type="button"
              role="tab"
              aria-selected={mainTab === "inbox"}
              className={mainTab === "inbox" ? "active" : ""}
              onClick={() => setMainTab("inbox")}
            >
              Inbox
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={mainTab === "send"}
              className={mainTab === "send" ? "active" : ""}
              onClick={() => setMainTab("send")}
            >
              Send Email
            </button>
          </nav>
        </div>
      )}

      {!relatedList && mainTab === "send" && (
        <SendEmailTab
          mailbox={mailbox}
          user={zohoUser}
          onSent={() => {
            api.clearMailCache();
            api.invalidateListFetches();
            beginListReset();
          }}
        />
      )}

      {showInboxMail && (
      <>
      <section className="list-pane">
        <div className="pane-head">
          <div className="pane-head-row">
            <div className="pane-head-title">
              <h2>{mailFolder === "archive" ? "Archived" : "Inbox"}</h2>
              {relatedList && claimFilter ? (
                <span className="outlook-claim">{claimFilter}</span>
              ) : null}
              <span className="pane-version">{APP_VERSION}</span>
            </div>
            <div className="list-filter" role="tablist" aria-label={mailFolder === "archive" ? "Archived filter" : "Inbox filter"}>
              {LIST_FILTERS.map((item) => (
                <button
                  key={item.id}
                  type="button"
                  role="tab"
                  aria-selected={listFilter === item.id}
                  className={listFilter === item.id ? "active" : ""}
                  onClick={() => setView(item.view)}
                >
                  <span>{item.label}</span>
                  {item.id === "unread" && unreadBadge != null && <span className="count">{unreadBadge}</span>}
                  {item.id === "all" && allBadge != null && <span className="count">{allBadge}</span>}
                </button>
              ))}
            </div>
          </div>
          <div className="pane-tools">
            {relatedListClaimError && (
              <p className="claim-filter-banner claim-filter-missing" role="status">
                {relatedListClaimError}
              </p>
            )}
            {claimFilter && !relatedList && (
              <p className="claim-filter-banner" role="status">
                Showing email threads for claim {claimFilter}
                <span className="claim-filter-url">{carrierResponsesClaimUrl(claimFilter)}</span>
              </p>
            )}
            {!relatedList && (
            <input
              className="search"
              placeholder={claimFilter ? `Search claim ${claimFilter}` : "Search"}
              value={query}
              onChange={(event) => setQuery(event.target.value)}
            />
            )}
            <button
              className="refresh"
              onClick={() => {
                api.clearMailCache();
                api.invalidateListFetches();
                setReloadKey((value) => value + 1);
              }}
            >
              {relatedList ? "↻" : "Refresh"}
            </button>
          </div>
        </div>
        <div className={`list-select-bar${pickedCount > 0 ? " has-selection" : ""}`}>
          <label className="list-select-label">
            <input
              type="checkbox"
              checked={allPicked}
              disabled={!pagedMessages.length || Boolean(bulkStatus)}
              ref={(el) => {
                if (el) el.indeterminate = somePicked && !allPicked;
              }}
              onChange={() => {
                if (allPicked) {
                  setPickedIds(new Set());
                  setLastClickedIndex(null);
                } else {
                  setPickedIds(new Set(pagedMessages.map((message) => message.id)));
                  setLastClickedIndex(0);
                }
              }}
            />
            <span>{relatedList ? "" : "Select all on this page"}</span>
          </label>
          {pickedCount > 0 && <span className="list-select-count">{pickedCount} selected</span>}
          {pickedCount > 0 && (
            <button
              type="button"
              className="new-email-attach-btn"
              disabled={Boolean(bulkStatus)}
              onClick={() => {
                const known = new Map<string, GraphMessage>();
                for (const message of [...listMessages, ...pagedMessages, ...threadMessages]) {
                  known.set(message.id, message);
                }
                const selected = [...pickedIds]
                  .map((id) => known.get(id))
                  .filter((message): message is GraphMessage => Boolean(message));
                if (!selected.length) return;
                setNewEmailMessages(selected);
              }}
            >
              Create new email and attach
            </button>
          )}
        </div>
        {relatedList && (
          <>
            <p className="related-list-build">Widget build {APP_VERSION}</p>
            <ListPager
              page={safeListPage}
              pageSize={pageSize}
              total={pagerTotal}
              totalKnown={Boolean(pagerTotalKnown)}
              hasMore={hasMore}
              pageItemCount={pagedMessages.length}
              onPage={setListPage}
              onPageSize={changePageSize}
            />
          </>
        )}
        <div className="message-list">
          {loading && !listMessages.length && (
            <div className="list-loading" role="status" aria-live="polite">
              <div className="spinner" aria-hidden="true" />
              <p>{mailFolder === "archive" ? "Loading archived mail from Graph…" : "Loading mail from Graph…"}</p>
              {Array.from({ length: 7 }, (_, index) => (
                <div key={index} className="message-row skeleton-row" aria-hidden="true">
                  <div className="row-check-placeholder" />
                  <div className="avatar skeleton-block" />
                  <div>
                    <p className="skeleton-line wide" />
                    <p className="skeleton-line" />
                    <p className="skeleton-line short" />
                  </div>
                </div>
              ))}
            </div>
          )}
          {loading && listMessages.length > 0 && (
            <div className="list-loading-banner" role="status">
              <span className="spinner" aria-hidden="true" />
              <span>{mailFolder === "archive" ? "Updating archive…" : "Updating inbox…"}</span>
            </div>
          )}
          {listSearching && !loading && listMessages.length === 0 && (
            <div className="list-loading-banner" role="status" aria-live="polite">
              <span className="spinner" aria-hidden="true" />
              <span>Searching Sent Items for Reply-To…</span>
            </div>
          )}
          {bulkStatus && (
            <div className="list-loading-banner" role="status" aria-live="polite">
              <span className="spinner" aria-hidden="true" />
              <span>{bulkStatus}</span>
            </div>
          )}
          {showGraphHostBanner && (
            <div className="status connection-missing-panel" role="alert">
              <p className="widget-build">Widget build {APP_VERSION}</p>
              <p>Mail could not load from Microsoft Graph.</p>
              <ul className="setup-steps">
                <li>
                  Allow <code>login.microsoftonline.com</code> and <code>graph.microsoft.com</code>{" "}
                  on connection <code>zdbconnection</code> (or their HTTP connector)
                </li>
              </ul>
              {errorDetails ? (
                <details className="setup-details">
                  <summary>Technical details</summary>
                  <pre>{errorDetails}</pre>
                </details>
              ) : null}
            </div>
          )}
          {error && !showGraphHostBanner && (
            <div className="status error">
              <p className="widget-build">Widget build {APP_VERSION}</p>
              {error}
            </div>
          )}
          {!loading && !error && listMessages.length === 0 && !listSearching && (
            <div className="status">
              {!relatedList && <p className="widget-build">Widget build {APP_VERSION}</p>}
              {relatedListClaimError ? (
                relatedListClaimError
              ) : !usersReady ? (
                "Loading users…"
              ) : listFilter === "unread" ? (
                selectedUser ? (
                  <>
                    <p>
                      {mailFolder === "archive"
                        ? "No unread archived messages for this recipient."
                        : "No unread inbound messages for this recipient."}
                    </p>
                    {searchedEmails.length > 0 && (
                      <p className="status-debug">Searched original Reply-To: {searchedEmails.join(", ")}</p>
                    )}
                  </>
                ) : mailFolder === "archive" ? (
                  "No unread archived messages."
                ) : (
                  "No unread inbound messages."
                )
              ) : selectedUser ? (
                <>
                  <p>
                    {mailFolder === "archive"
                      ? "No archived messages for this recipient."
                      : "No inbound messages for this recipient."}
                  </p>
                  {searchedEmails.length > 0 && (
                    <p className="status-debug">Searched original Reply-To: {searchedEmails.join(", ")}</p>
                  )}
                </>
              ) : mailFolder === "archive" ? (
                "No archived messages."
              ) : relatedList ? (
                <>
                  <p className="widget-build">Widget build {APP_VERSION}</p>
                  <p>No email threads for this claim.</p>
                </>
              ) : (
                "No inbound messages."
              )}
            </div>
          )}
          {pagedMessages.map((message, index) => {
            const name = displayName(message.from);
            const picked = pickedIds.has(message.id);
            return (
              <div
                key={`${message.mailbox || ""}:${message.id}`}
                role="button"
                tabIndex={0}
                className={`message-row${selectedId === message.id ? " selected" : ""}${picked ? " picked" : ""}${message.isRead ? "" : " unread"}`}
                onClick={(event) => {
                  if (event.shiftKey) {
                    event.preventDefault();
                    selectRange(index);
                    return;
                  }
                  if (event.ctrlKey || event.metaKey) {
                    event.preventDefault();
                    togglePicked(message.id);
                    setLastClickedIndex(index);
                    return;
                  }
                  openMessage(message, index);
                }}
                onKeyDown={(event) => {
                  if (event.key === "Enter" || event.key === " ") {
                    event.preventDefault();
                    openMessage(message, index);
                  }
                }}
                onContextMenu={(event) => {
                  event.preventDefault();
                  event.stopPropagation();
                  const nextIds = picked ? [...pickedIds] : [message.id];
                  if (!picked) setPickedIds(new Set([message.id]));
                  setLastClickedIndex(index);
                  const itemCount = nextIds.length > 1 ? 1 : 2;
                  const maxX = Math.max(8, window.innerWidth - 220);
                  const maxY = Math.max(8, window.innerHeight - (itemCount * 40 + 28));
                  setContextMenu({
                    x: Math.min(event.clientX, maxX),
                    y: Math.min(event.clientY, maxY),
                    ids: nextIds,
                    mailbox: message.mailbox || mailbox,
                  });
                }}
              >
                <label
                  className="row-check"
                  onClick={(event) => event.stopPropagation()}
                  onKeyDown={(event) => event.stopPropagation()}
                >
                  <input
                    type="checkbox"
                    checked={picked}
                    disabled={Boolean(bulkStatus)}
                    aria-label={`Select ${name}`}
                    onClick={(event) => event.stopPropagation()}
                    onChange={() => {
                      togglePicked(message.id);
                      setLastClickedIndex(index);
                    }}
                  />
                </label>
                <div className="avatar" style={{ background: senderColor(name) }}>
                  {initials(name)}
                </div>
                <div className="row-copy">
                  <p className="from">{name}</p>
                  <p className="subject">{message.subject || "(no subject)"}</p>
                  <p className="preview">{message.bodyPreview}</p>
                </div>
                <div className="meta">
                  <span>{formatListDate(message.receivedDateTime)}</span>
                  {!message.isRead && <span className="dot" />}
                </div>
                {mailFolder !== "archive" && (
                  <button
                    type="button"
                    className="archive-btn"
                    title="Archive"
                    aria-label="Archive this email"
                    onClick={(event) => {
                      event.preventDefault();
                      event.stopPropagation();
                      void archiveInboxMessage(message);
                    }}
                    onMouseDown={(event) => event.stopPropagation()}
                    onKeyDown={(event) => event.stopPropagation()}
                  >
                    <svg viewBox="0 0 16 16" aria-hidden="true">
                      <path
                        fill="currentColor"
                        d="M2 2.5h12l1 3H1l1-3zm1 4h10v8H3v-8zm2 1.5v1h6v-1H5z"
                      />
                    </svg>
                  </button>
                )}
                {mailFolder === "archive" && (
                  <button
                    type="button"
                    className="unarchive-btn"
                    title="Move to Inbox"
                    aria-label="Move this email back to Inbox"
                    onClick={(event) => {
                      event.preventDefault();
                      event.stopPropagation();
                      void unarchiveArchivedMessage(message);
                    }}
                    onMouseDown={(event) => event.stopPropagation()}
                    onKeyDown={(event) => event.stopPropagation()}
                  >
                    <svg viewBox="0 0 16 16" aria-hidden="true">
                      <path
                        fill="currentColor"
                        d="M8 2.2 4.6 5.6h2.1v4.2h2.6V5.6h2.1L8 2.2zM2 11.2h12V13H2v-1.8z"
                      />
                    </svg>
                  </button>
                )}
              </div>
            );
          })}
        </div>
        {!relatedList && (
          <ListPager
            page={safeListPage}
            pageSize={pageSize}
            total={pagerTotal}
            totalKnown={Boolean(pagerTotalKnown)}
            hasMore={hasMore}
            pageItemCount={pagedMessages.length}
            onPage={setListPage}
            onPageSize={changePageSize}
          />
        )}
      </section>

      <section className="reading-pane">
        {!selectedId && !loading && (
          <div className="reading-empty">
            <h3>{relatedList ? "Select an item to read" : mailFolder === "archive" ? "Select an archived message" : "Select an inbound message"}</h3>
            <p>{relatedList ? "No item selected" : "Choose a message to read the original sent email and the carrier reply."}</p>
          </div>
        )}
        {selectedId && !paneReady && !detailError && (
          <div className="reading-loading" role="status" aria-live="polite">
            <div className="spinner" aria-hidden="true" />
            <p>Loading conversation…</p>
          </div>
        )}
        {selectedId && detailError && !isConnectionMissingError(detailError) && (
          <div className="reading-empty">
            <div className="status error">{detailError}</div>
          </div>
        )}
        {selectedId && detailError && isConnectionMissingError(detailError) && detailError !== GRAPH_SETUP_BANNER && (
          <div className="reading-empty">
            <div className="status error">{detailError}</div>
          </div>
        )}
        {paneReady && selected && (
          <article className="letter">
            <header className="letter-head">
              <div className="letter-head-row">
                <h2>{selected.subject || "(no subject)"}</h2>
                {mailFolder === "archive" && (
                  <div className="letter-actions">
                    <button
                      type="button"
                      className="letter-unarchive"
                      title="Move to Inbox"
                      onClick={() => void unarchiveArchivedMessage(selected)}
                    >
                      Move to Inbox
                    </button>
                  </div>
                )}
              </div>
              <div className="people">
                <div className="avatar" style={{ background: senderColor(displayName(selected.from || selected.sender)) }}>
                  {initials(displayName(selected.from || selected.sender))}
                </div>
                <div>
                  <div className="who">{displayName(selected.from || selected.sender)}</div>
                  <div className="addr">{addressOf(selected.from || selected.sender)}</div>
                  <RecipientFields
                    message={selected}
                    extraRows={
                      visibleClaims.length && formatAiSuggestedStatus(visibleClaims) !== "—"
                        ? [["AI suggested status", formatAiSuggestedStatus(visibleClaims)]]
                        : undefined
                    }
                  />
                </div>
                <div className="when">{formatFullDate(selected.receivedDateTime)}</div>
              </div>
            </header>
            {replySentNotice && (
              <div className="stage-success-banner" role="status" aria-live="polite">
                <span>{replySentNotice}</span>
                <button type="button" aria-label="Dismiss" onClick={() => setReplySentNotice(null)}>
                  ×
                </button>
              </div>
            )}
            {stageSuccess && (
              <div className="stage-success-banner" role="status" aria-live="polite">
                <span>{stageSuccess}</span>
                <button type="button" aria-label="Dismiss" onClick={() => setStageSuccess(null)}>
                  ×
                </button>
              </div>
            )}
            {visibleClaims.length > 0 && (
              <div className="claims-bar" aria-label="Related claims">
                <span className="claims-label">Related claims</span>
                {visibleClaims.map((claim) => (
                    <a
                      key={claim.number}
                      className="claim-chip"
                      href={claim.url || dealSearchUrl(claim.number)}
                      target="_blank"
                      rel="noopener"
                      title={
                        claim.dealName ||
                        (claim.dealId
                          ? `Open claim ${claim.number} in Zoho CRM`
                          : `Search CRM for ${claim.number}`)
                      }
                    >
                      {claim.number}
                    </a>
                ))}
                {!relatedList && (
                <div className="claims-bar-actions" ref={actionsRef}>
                  <button
                    type="button"
                    className="actions-btn"
                    aria-haspopup="menu"
                    aria-expanded={actionsOpen}
                    title="Claim actions"
                    onClick={() => setActionsOpen((open) => !open)}
                  >
                    Actions
                  </button>
                  {actionsOpen && (
                    <div className="actions-menu" role="menu">
                      <button
                        type="button"
                        role="menuitem"
                        className="change-stage-btn confidence-btn"
                        title="Set Claim Confidence in Zoho CRM"
                        onClick={() => {
                          setActionsOpen(false);
                          setConfidenceModalOpen(true);
                        }}
                      >
                        Claim Confidence
                      </button>
                      <button
                        type="button"
                        role="menuitem"
                        className="change-stage-btn"
                        title="Change Claim(s) Stage in Zoho CRM"
                        onClick={() => {
                          setActionsOpen(false);
                          setStageModalOpen(true);
                        }}
                      >
                        Change Claim(s) Stage
                      </button>
                      <a
                        role="menuitem"
                        className="bulk-updater-btn"
                        href={bulkUpdaterUrl(visibleClaims.map((claim) => claim.number))}
                        target="_blank"
                        rel="noopener noreferrer"
                        title="Open these claims in the Bulk Updater"
                        onClick={() => setActionsOpen(false)}
                      >
                        Open the Bulk Updater
                      </a>
                    </div>
                  )}
                </div>
                )}
              </div>
            )}
            <div className="thread">
              {threadMessages.map((item) => {
                const outbound = isFromMailbox(item, selectedMailbox);
                const isOriginal = item.id === originalOutboundId;
                const isLatestInbound = item.id === latestInboundId;
                const body = isOriginal ? richestBody(item, true) : richestBody(item);
                return (
                  <div
                    key={item.id}
                    className={`bubble${isOriginal ? " original" : ""}${isLatestInbound ? " latest" : ""}`}
                  >
                    <div className="bubble-head">
                      <div className="bubble-bar">
                        <span className="bubble-who">
                          <span>{displayName(item.from || item.sender)}</span>
                          {isOriginal && <span className="bubble-tag original">Original</span>}
                          {outbound && !isOriginal && <span className="bubble-tag sent">Sent</span>}
                        </span>
                        <span className="bubble-head-meta">
                          <span>{formatFullDate(item.receivedDateTime)}</span>
                          {!outbound && (
                            <button
                              type="button"
                              className="outlook-reply-all"
                              title="Reply All"
                              onClick={() => openReplyAll(item)}
                            >
                              <svg viewBox="0 0 20 20" aria-hidden="true">
                                <path
                                  fill="currentColor"
                                  d="M2.2 9.3 8 4.4v2.7c5.2.2 8.4 2.3 9.6 6.3-1.8-2.6-4.7-3.9-9.6-4V12L2.2 9.3z"
                                />
                                <path
                                  fill="currentColor"
                                  d="M10.8 6.2c1.4.5 2.5 1.3 3.3 2.3A8.6 8.6 0 0 1 16 13.2h1.7a10 10 0 0 0-1.8-5.4c-1-1.4-2.5-2.5-4.4-3.2v1.6z"
                                />
                              </svg>
                              Reply all
                            </button>
                          )}
                        </span>
                      </div>
                      <RecipientFields message={item} showFrom />
                    </div>
                    <MessageBody body={body} />
                    {(attachmentsById[item.id] || []).length > 0 && (
                      <div className="attachments">
                        {(attachmentsById[item.id] || []).map((file) => {
                          const href = file.url || api.attachmentUrl(selectedMailbox, item.id, file.id, file.url);
                          const label = `${file.name || "Attachment"}${file.size ? ` (${Math.ceil(file.size / 1024)} KB)` : ""}`;
                          return href ? (
                            <a key={file.id} href={href} target="_blank" rel="noreferrer">
                              {label}
                            </a>
                          ) : (
                            <span key={file.id}>{label}</span>
                          );
                        })}
                      </div>
                    )}
                    {!outbound && composeReplyId === item.id && (
                      <div className="reply-compose">
                        <label className="reply-compose-field">
                          <span>To</span>
                          <input
                            type="text"
                            value={composeTo}
                            onChange={(event) => setComposeTo(event.target.value)}
                            placeholder="Add recipients"
                            title="Edit Reply All recipients"
                            disabled={composeReplySending}
                          />
                        </label>
                        <label className="reply-compose-field">
                          <span>Cc</span>
                          <input
                            type="text"
                            value={composeCc}
                            onChange={(event) => setComposeCc(event.target.value)}
                            placeholder="Add Cc"
                            disabled={composeReplySending}
                          />
                        </label>
                        <label className="reply-compose-field">
                          <span>Reply-To</span>
                          <input
                            type="text"
                            value={composeReplyToLine}
                            onChange={(event) => setComposeReplyToLine(event.target.value)}
                            placeholder="Add Reply-To"
                            disabled={composeReplySending}
                          />
                        </label>
                        <textarea
                          value={composeReplyText}
                          onChange={(event) => setComposeReplyText(event.target.value)}
                          placeholder="Write your reply…"
                          disabled={composeReplySending}
                          autoFocus
                        />
                        <div className="reply-attach">
                          <input
                            ref={composeFileInputRef}
                            type="file"
                            multiple
                            hidden
                            onChange={(event) => {
                              const picked = Array.from(event.target.files || []);
                              event.target.value = "";
                              const tooBig = picked.find((file) => file.size > 25 * 1024 * 1024);
                              if (tooBig) {
                                setComposeReplyError(`${tooBig.name} is larger than 25 MB.`);
                                return;
                              }
                              setComposeReplyError(null);
                              setComposeFiles((current) => [...current, ...picked]);
                            }}
                          />
                          <button
                            type="button"
                            className="reply-attach-add"
                            disabled={composeReplySending}
                            onClick={() => composeFileInputRef.current?.click()}
                          >
                            Add attachment
                          </button>
                          {composeFiles.length > 0 && (
                            <ul className="reply-attach-list">
                              {composeFiles.map((file, index) => (
                                <li key={`${file.name}-${file.size}-${index}`}>
                                  <span>
                                    {file.name}
                                    {file.size ? ` (${Math.ceil(file.size / 1024)} KB)` : ""}
                                  </span>
                                  <button
                                    type="button"
                                    className="reply-attach-remove"
                                    disabled={composeReplySending}
                                    onClick={() => setComposeFiles((current) => current.filter((_, i) => i !== index))}
                                  >
                                    Remove
                                  </button>
                                </li>
                              ))}
                            </ul>
                          )}
                        </div>
                        <div className="reply-signature-preview">
                          <p className="reply-signature-label">Signature</p>
                          <div
                            ref={composeSignatureRef}
                            className="reply-signature-html"
                            contentEditable={!composeReplySending}
                            suppressContentEditableWarning
                            role="textbox"
                            aria-label="Edit signature"
                            title="Edit signature"
                            onInput={() => {
                              setCrmSignatureHtml(composeSignatureRef.current?.innerHTML || "");
                            }}
                          />
                        </div>
                        {composeReplyError && <p className="reply-compose-error">{composeReplyError}</p>}
                        <div className="reply-compose-actions">
                          <button
                            type="button"
                            className="reply-compose-send"
                            disabled={composeReplySending}
                            onClick={() => void sendReplyAll(item)}
                          >
                            {composeReplySending ? "Sending…" : "Send"}
                          </button>
                          <button
                            type="button"
                            className="reply-compose-cancel"
                            disabled={composeReplySending}
                            onClick={() => {
                              setComposeReplyId(null);
                              setComposeReplyError(null);
                              setComposeFiles([]);
                            }}
                          >
                            Cancel
                          </button>
                        </div>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </article>
        )}
      </section>
      </>
      )}
      {contextMenu && (
        <div
          className="context-menu"
          role="menu"
          style={{ left: contextMenu.x, top: contextMenu.y }}
          onClick={(event) => event.stopPropagation()}
        >
          {contextMenu.ids.length === 1 && (
            <button type="button" role="menuitem" onClick={() => markMessageUnread(contextMenu)}>
              Mark as unread
            </button>
          )}
          {mailFolder === "archive" ? (
            <button
              type="button"
              role="menuitem"
              disabled={Boolean(bulkStatus)}
              onClick={() => void moveMessagesByIds("inbox", contextMenu.ids)}
            >
              {contextMenu.ids.length > 1 ? `Move ${contextMenu.ids.length} to Inbox` : "Move to Inbox"}
            </button>
          ) : (
            <button
              type="button"
              role="menuitem"
              disabled={Boolean(bulkStatus)}
              onClick={() => void moveMessagesByIds("archive", contextMenu.ids)}
            >
              {contextMenu.ids.length > 1 ? `Archive ${contextMenu.ids.length} emails` : "Archive"}
            </button>
          )}
        </div>
      )}
      {newEmailMessages && newEmailMessages.length > 0 && (
        <NewEmailModal
          mailbox={mailbox}
          claimNumber={claimFilter}
          messages={newEmailMessages}
          user={zohoUser}
          onClose={() => setNewEmailMessages(null)}
          onSent={(sent) => {
            setNewEmailMessages(null);
            setPickedIds(new Set());
            setReplySentNotice("Email sent.");
            if (sent?.id) {
              pendingSelectIdRef.current = sent.id;
              setMessages((rows) => [sent, ...rows.filter((row) => row.id !== sent.id)]);
              setSelectedId(sent.id);
            }
            api.clearMailCache();
            api.invalidateListFetches();
            claimThreadIdsRef.current = null;
            setReloadKey((value) => value + 1);
          }}
        />
      )}
      {!relatedList && stageModalOpen && visibleClaims.length > 0 && (
        <ChangeClaimStageModal
          claims={visibleClaims}
          user={zohoUser}
          onClose={() => setStageModalOpen(false)}
          onSuccess={() => {
            setStageModalOpen(false);
            setStageSuccess(CLAIM_STAGE_SUCCESS);
          }}
        />
      )}
      {!relatedList && confidenceModalOpen && visibleClaims.length > 0 && (
        <ClaimConfidenceModal
          claims={visibleClaims}
          user={zohoUser}
          onClose={() => setConfidenceModalOpen(false)}
          onSuccess={() => {
            setConfidenceModalOpen(false);
            setStageSuccess(CLAIM_CONFIDENCE_SUCCESS);
          }}
        />
      )}
    </div>
  );
}
