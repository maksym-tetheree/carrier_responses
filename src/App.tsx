import { useEffect, useMemo, useState } from "react";
import * as api from "./api";
import type { AttachmentMeta } from "./api";
import { addressOf, displayName, formatFullDate, formatListDate, initials, isRecipient, senderColor } from "./format";
import { ACTIVE_USER_OPTIONS } from "./activeUsers";
import type { GraphFolder, GraphMessage, ViewId } from "./types";

const VIEWS: { id: ViewId; label: string }[] = [
  { id: "inbound", label: "Inbound" },
  { id: "unread", label: "Unread" },
  { id: "responses", label: "Responses" },
  { id: "sent", label: "Sent" },
];

function htmlDoc(content: string, contentType?: string) {
  if (contentType === "text") {
    const escaped = content
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;");
    return `<pre style="font:14px/1.5 Segoe UI,sans-serif;white-space:pre-wrap;padding:16px;margin:0">${escaped}</pre>`;
  }
  return `<base target="_blank"><style>body{font:15px/1.55 Segoe UI,sans-serif;color:#1c1b19;margin:16px;word-wrap:break-word}img{max-width:100%;height:auto}a{color:#2f6fad}</style>${content}`;
}

function MessageBody({ body }: { body?: GraphMessage["body"] | GraphMessage["uniqueBody"] }) {
  const srcDoc = htmlDoc(body?.content || "<p>(No content)</p>", body?.contentType);
  return (
    <iframe
      className="body-frame"
      sandbox="allow-popups allow-popups-to-escape-sandbox allow-same-origin"
      srcDoc={srcDoc}
      title="Email body"
      onLoad={(event) => {
        const frame = event.currentTarget;
        const height = frame.contentDocument?.documentElement.scrollHeight;
        if (height) frame.style.height = `${Math.min(Math.max(height + 16, 160), 900)}px`;
      }}
    />
  );
}

export default function App() {
  const [version, setVersion] = useState("1.0.0");
  const [mailbox, setMailbox] = useState("");
  const [view, setView] = useState<ViewId>("inbound");
  const [query, setQuery] = useState("");
  const [debouncedQuery, setDebouncedQuery] = useState("");
  const [reloadKey, setReloadKey] = useState(0);
  const [messages, setMessages] = useState<GraphMessage[]>([]);
  const [folder, setFolder] = useState<GraphFolder | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [thread, setThread] = useState<GraphMessage[]>([]);
  const [attachments, setAttachments] = useState<AttachmentMeta[]>([]);
  const [loading, setLoading] = useState(true);
  const [detailLoading, setDetailLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [syncedAt, setSyncedAt] = useState<Date | null>(null);
  const [selectedUser, setSelectedUser] = useState("");

  const replyToUsers = ACTIVE_USER_OPTIONS;
  const visibleMessages = useMemo(() => {
    if (!selectedUser) return messages;
    return messages.filter((message) => isRecipient(message, selectedUser));
  }, [messages, selectedUser]);
  const selected = visibleMessages.find((message) => message.id === selectedId) || thread[thread.length - 1];
  const unreadCount = useMemo(
    () => visibleMessages.filter((message) => message.isRead === false).length,
    [visibleMessages],
  );
  const selectedMailbox = selected?.mailbox || mailbox;

  useEffect(() => {
    api
      .getHealth()
      .then((health) => {
        setVersion(health.version);
        if (health.mailbox) setMailbox(health.mailbox);
      })
      .catch(() => undefined);
  }, []);

  useEffect(() => {
    const timer = window.setTimeout(() => setDebouncedQuery(query), 400);
    return () => window.clearTimeout(timer);
  }, [query]);

  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    setError(null);
    api
      .getMessages(view, debouncedQuery, selectedUser)
      .then((data) => {
        if (cancelled) return;
        setMessages(data.value || []);
        setFolder(data.folder);
        setSyncedAt(new Date());
        if (data.mailboxes?.[0]) setMailbox(data.mailboxes[0]);
        setSelectedId((current) => {
          if (current && data.value?.some((message) => message.id === current)) return current;
          return data.value?.[0]?.id || null;
        });
      })
      .catch((err: Error) => {
        if (!cancelled) {
          setError(err.message);
          setMessages([]);
        }
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [view, debouncedQuery, reloadKey, selectedUser]);

  useEffect(() => {
    setSelectedId((current) => {
      if (current && visibleMessages.some((message) => message.id === current)) return current;
      return visibleMessages[0]?.id || null;
    });
  }, [selectedUser, visibleMessages]);

  useEffect(() => {
    if (!selectedId) {
      setThread([]);
      setAttachments([]);
      return;
    }
    const box = messages.find((item) => item.id === selectedId)?.mailbox || mailbox;
    if (!box) return;
    let cancelled = false;
    setDetailLoading(true);
    const load = async () => {
      const detail = await api.getMessage(box, selectedId);
      let conversation: GraphMessage[] = [detail];
      if (detail.conversationId) {
        try {
          const data = await api.getConversation(box, detail.conversationId);
          if (data.value?.length) conversation = data.value;
        } catch {
          conversation = [detail];
        }
      }
      let files: AttachmentMeta[] = [];
      if (detail.hasAttachments) {
        try {
          const data = await api.getAttachments(box, selectedId);
          files = (data.value || []).filter((item) => !item.isInline);
        } catch {
          files = [];
        }
      }
      if (!cancelled) {
        setThread(conversation);
        setAttachments(files);
      }
      if (detail.isRead === false) {
        api.markRead(box, selectedId).then(() => {
          setMessages((items) =>
            items.map((item) => (item.id === selectedId ? { ...item, isRead: true } : item)),
          );
        }).catch(() => undefined);
      }
    };
    load()
      .catch((err: Error) => {
        if (!cancelled) setError(err.message);
      })
      .finally(() => {
        if (!cancelled) setDetailLoading(false);
      });
    return () => {
      cancelled = true;
    };
    // messages is intentionally omitted to avoid reloading the thread on mark-as-read.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectedId, mailbox]);

  const title =
    view === "responses"
      ? "Latest responses"
      : view === "unread"
        ? "Unread inbound"
        : view === "sent"
          ? "Sent correspondence"
          : "Inbound messages";

  return (
    <div className="app">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark">CI</div>
          <div>
            <h1>Correspondance</h1>
            <p>Graph inbound mail</p>
          </div>
        </div>
        <div className="mailbox-box">
          <label>Mailbox</label>
          <div className="mailbox-value">{mailbox || "Discovering from Graph…"}</div>
        </div>
        <div className="mailbox-box">
          <label htmlFor="user-filter">User</label>
          <select
            id="user-filter"
            className="user-select"
            value={selectedUser}
            onChange={(event) => setSelectedUser(event.target.value)}
          >
            <option value="">All users</option>
            {replyToUsers.map((user) => (
              <option key={user.address.toLowerCase()} value={user.address}>
                {user.label}
              </option>
            ))}
          </select>
        </div>
        <nav className="nav">
          {VIEWS.map((item) => (
            <button
              key={item.id}
              className={view === item.id ? "active" : ""}
              onClick={() => setView(item.id)}
            >
              <span>{item.label}</span>
              {item.id === "unread" && <span className="count">{folder?.unreadItemCount ?? unreadCount}</span>}
              {item.id === "inbound" && view === "inbound" && <span className="count">{visibleMessages.length}</span>}
            </button>
          ))}
        </nav>
        <div className="sidebar-foot">
          <span>v{version}</span>
          <span>{syncedAt ? formatListDate(syncedAt.toISOString()) : "Not synced"}</span>
        </div>
      </aside>

      <section className="list-pane">
        <div className="pane-head">
          <h2>{title}</h2>
          <div className="pane-tools">
            <input
              className="search"
              placeholder="Search correspondence"
              value={query}
              onChange={(event) => setQuery(event.target.value)}
            />
            <button className="refresh" onClick={() => setReloadKey((value) => value + 1)}>
              Refresh
            </button>
          </div>
        </div>
        <div className="message-list">
          {loading && <div className="status">Loading mail from Graph…</div>}
          {error && <div className="status error">{error}</div>}
          {!loading && !error && visibleMessages.length === 0 && (
            <div className="status">
              {selectedUser ? "No inbound messages for this recipient." : "No inbound messages from Graph."}
            </div>
          )}
          {visibleMessages.map((message) => {
            const name = displayName(message.from);
            return (
              <button
                key={`${message.mailbox || ""}:${message.id}`}
                className={`message-row${selectedId === message.id ? " selected" : ""}${message.isRead ? "" : " unread"}`}
                onClick={() => setSelectedId(message.id)}
              >
                <div className="avatar" style={{ background: senderColor(name) }}>
                  {initials(name)}
                </div>
                <div>
                  <p className="from">{name}</p>
                  <p className="subject">{message.subject || "(no subject)"}</p>
                  <p className="preview">{message.bodyPreview}</p>
                </div>
                <div className="meta">
                  <span>{formatListDate(message.receivedDateTime)}</span>
                  {!message.isRead && <span className="dot" />}
                </div>
              </button>
            );
          })}
        </div>
      </section>

      <section className="reading-pane">
        {!selected && (
          <div className="reading-empty">
            <h3>Select an inbound message</h3>
            <p>Choose a message to read the latest inbound mail and its thread.</p>
          </div>
        )}
        {selected && (
          <article className="letter">
            <header className="letter-head">
              <h2>{selected.subject || "(no subject)"}</h2>
              <div className="people">
                <div className="avatar" style={{ background: senderColor(displayName(selected.from)) }}>
                  {initials(displayName(selected.from))}
                </div>
                <div>
                  <div className="who">{displayName(selected.from)}</div>
                  <div className="addr">{addressOf(selected.from)}</div>
                </div>
                <div className="when">{formatFullDate(selected.receivedDateTime)}</div>
              </div>
            </header>
            {detailLoading && <div className="status">Opening conversation…</div>}
            <div className="thread">
              {(thread.length ? thread : [selected]).map((item, index, list) => (
                <div key={item.id} className={`bubble${index === list.length - 1 ? " latest" : ""}`}>
                  <div className="bubble-bar">
                    <span>{displayName(item.from)}</span>
                    <span>{formatFullDate(item.receivedDateTime)}</span>
                  </div>
                  <MessageBody body={item.uniqueBody?.content ? item.uniqueBody : item.body} />
                  {index === list.length - 1 && attachments.length > 0 && (
                    <div className="attachments">
                      {attachments.map((file) => (
                        <a
                          key={file.id}
                          href={api.attachmentUrl(selectedMailbox, selected.id, file.id)}
                          target="_blank"
                          rel="noreferrer"
                        >
                          {file.name} {file.size ? `(${Math.ceil(file.size / 1024)} KB)` : ""}
                        </a>
                      ))}
                    </div>
                  )}
                </div>
              ))}
            </div>
          </article>
        )}
      </section>
    </div>
  );
}
