# Carrier Responses

A Zoho CRM widget that shows **inbound carrier replies** to **correspondence@condata.com**, plus the original outbound and the rest of that conversation. Operators read threads, open related claims, and archive finished mail. The widget does not send mail.

| Item | Detail |
| --- | --- |
| Version | **1.1.0** (this document) |
| Next development release | **1.2.0** (middle digit; prefer `npm run release:minor`) |
| Production | Separate version line — do not assume it matches development |
| Audiences | [For users](#for-users) · [For the tech team](#for-the-tech-team) |

---

## For users

### Open the widget

Open the **Carrier Responses** tab in Zoho CRM. Nothing is installed on a PC.

Confirm **1.1.0** in the top bar (right side, next to the signed-in CRM name) and next to the **Inbox** / **Archived** heading. Empty and error states also show **Widget build 1.1.0**.

### User dropdown

The **User** control is at the top left. It lists **Zoho CRM Active Users** in the roles **Carrier Management Manager** and **Carrier Management Analyst**. Labels are full names. If two people share a name, the email appears in parentheses.

| Choice | What you see |
| --- | --- |
| **All Users** | Every inbound carrier reply in the current folder (Inbox or Archived). |
| A named person | Only inbound replies that belong to that person. Ownership is the **Reply-To on the original outbound** from correspondence@ — not who the carrier addressed. |

If your CRM login email matches someone in that list, the dropdown **locks** on you. You cannot switch to All Users or another person. If there is no match, the default is **All Users** and the dropdown stays unlocked.

The dropdown is searchable: type a name or email, then press Enter or pick a row.

### Inbox and Archived

**Inbox | Archived** switches the Microsoft 365 mailbox folders (Inbox and Archive). Switching cancels the previous folder’s load so you should not sit on a spinner when moving from Archived back to Inbox.

### Search, unread, and paging

- **Search** filters the current folder (subject, preview, sender). The list updates after a short pause while you type.
- **All** and **Unread** apply to the current folder.
- Opening a message marks it read. Right-click a single row to **Mark as unread**.
- Page sizes: **10 / 20 / 50**. Default **20**. The browser remembers the choice. Each page asks Microsoft for that many messages.

| User filter | All / Unread badges |
| --- | --- |
| **All Users**, no search | Folder totals from Microsoft. |
| A named user | How many matching messages have been loaded so far, with **+** if another page exists. Not a full historical count. |

### Read a thread

Click a row **without** Ctrl, Cmd, or Shift. Checkboxes and modifier-clicks only select rows; they do not open the thread. A spinner shows **Loading conversation…** until the thread is ready.

- Replies first, newest at the top.
- Original outbound from correspondence@ is tagged **Original**. Other mail from correspondence@ is tagged **Sent**.
- Each card shows **From**, **To**, and **Reply-To** (plus Cc / Bcc when present). An empty Reply-To is an em dash (—).
- Inline images (`cid:`) resolve when the thread opens. Unresolved images show a placeholder.
- File attachments appear on the latest inbound message.

### Related claims

When claim numbers are found in the thread, a **Related claims** bar appears.

- Each chip opens the matching **Deal** on the CRM canvas. If no deal is found, the chip opens CRM search for that number.
- **Open the Bulk Updater** opens the Creator Bulk Updater form with those claim numbers in the `Claims` parameter, comma-separated.

### Archive and restore

Archive and restore **move** the message in the mailbox. They do not change read/unread by themselves.

| Action | How |
| --- | --- |
| Archive one | Hover an Inbox row and use the archive control, or right-click → **Archive**. Confirm. |
| Restore one | Hover an Archived row and use **Move to Inbox**, use **Move to Inbox** in the reading pane, or right-click. Confirm. |
| Select several | Row checkboxes, **Select all on this page**, Ctrl/Cmd-click, or Shift-click for a range. |
| Bulk archive / restore | Right-click the selection. Confirm. Progress shows as “Moving *n* of *m*…”. Failures stay on screen. |

### Tips

- **Refresh** reloads the current folder and clears the short-lived Sent Items index used for per-user matching.
- Bounce / “Undeliverable” notices are omitted from the inbound list.
- If the list is empty for a named user, the empty state shows which original Reply-To addresses were searched.

---

## For the tech team

### Architecture

The published widget is static HTML, CSS, and JavaScript in a Zoho iframe. Mail and CRM calls run in the browser. Azure credentials are **not** packaged in the zip.

```mermaid
flowchart LR
  W[Carrier Responses widget]
  OV["CRM org variable graph"]
  ZDB[zdbconnection]
  AZ[Azure client-credentials JWT]
  G[Microsoft Graph]
  MB["correspondence@ mailbox"]
  CRM[CRM Active Users and Deals]

  W --> OV
  W -->|CORS fallback| ZDB
  OV --> AZ
  ZDB --> AZ
  AZ --> G
  G --> MB
  ZDB --> CRM
```

**Mail path (published widget)**

1. `ZOHO.CRM.API.getOrgVariable("graph")` reads the Organization Variable (Setup → Developer Space → Variables). The value is a client-credentials JSON document.
2. Request an Azure **client-credentials** access token (form POST; credentials in the body, not on the URL; `param_type: 1` when going through the connection).
3. Call **Microsoft Graph** for `correspondence@condata.com` with that token as `Authorization: Bearer …` (a Microsoft JWT, never a Zoho token).

The browser may try the token and Graph calls directly. If the browser is blocked (CORS or network), the same calls go through **`zdbconnection`**. Connection hops time out after 20 seconds.

`zdbconnection` is also used for CRM Active Users and Deal search. Graph is never used for users or deals.

If mail fails with a host-allow message, authorize **login.microsoftonline.com** and **graph.microsoft.com** on **zdbconnection** (or its HTTP connector), then Refresh.

### Mailbox rules

| Rule | Detail |
| --- | --- |
| Mailbox | **correspondence@condata.com** |
| Folders | Graph well-known `inbox` and `archive` |
| List contents | **Inbound only.** Drafts and messages **from** the shared mailbox are excluded. |
| Delivery status | Excluded: subject starting with “Undeliverable”, or from mailer-daemon / postmaster / Microsoft Exchange. |
| Date window | **None.** There is no last-7-days filter. |

**All Users** shows all inbound messages in the current folder. A named user is a Reply-To match on the original outbound (below). The mailbox address itself is ignored as a Reply-To match.

### Per-user matching

When a user is selected:

1. Build a **Sent Items Reply-To index** for that person’s email and CRM aliases (mailbox address stripped).
2. Keep originals **from correspondence@** whose **Reply-To** includes that person.
3. Collect those originals’ Graph `conversationId` values and any `Thread ID: <digits>` value in the subject.
4. Show inbound Inbox or Archive messages that share a conversation ID or Thread ID.

The widget does **not** open every inbox thread to hunt for originals. It does **not** treat From / To / Cc / Bcc on the inbound as the user filter.

The Sent Items index is cached about **five minutes** and cleared on Refresh. First paint uses a targeted `$search` (`$top=100`, at most two pages / 200 scanned, 8-second timeout per hop). If `$search` finds no Reply-To matches, one listed Sent Items page is tried as a fallback.

### Graph list vs thread

| Surface | Graph behavior |
| --- | --- |
| List | Lean `$select`: id, subject, from, receivedDateTime, bodyPreview, isRead, conversationId, replyTo, toRecipients, ccRecipients, hasAttachments. **Never** `$select` `body` or `uniqueBody` on collection GETs. |
| Unread | Prefer `$filter=isRead eq false` plus `$orderby=receivedDateTime desc`. If Graph rejects the combo, retry without `$orderby`, then without `$filter` (client-side unread + fill). |
| Search | Graph `$search`. `$search` cannot be combined with `$orderby` or `$filter`. Unread + search filters `isRead` client-side and fills from `nextLink`. |
| Thread on open | Conversation by `conversationId` (all folders + Sent Items), Thread ID / claim-number backfill for the original if needed, then **hydrate bodies** with a per-message GET. |
| CID images | On open, list attachments (`contentBytes` / `contentId`) and rewrite `cid:` URLs in HTML. |

Graph list jobs and thread/detail jobs are queued separately. Switching Inbox | Archived (or filter / user / page size) increments a generation and **cancels** stale list and detail jobs so Archive → Inbox cannot hang behind a leftover conversation GET.

### Paging

- UI page sizes: **10 / 20 / 50**. Default **20**. Persisted as `carrierResponses_pageSize`.
- Graph `$top` **equals** the UI page size. One Graph page per UI page.
- Later pages follow `@odata.nextLink`. Leftover rows after inbound / DSN (or Reply-To) filters fill the current page.
- Extra `nextLink` hops (up to four) only refill the current page after filters drop rows. All Users, no search, first page uses no fill hops.
- The widget does **not** prefetch a 2000-message list buffer.
- A `nextLink` that belongs to the other folder is discarded on Inbox | Archived switch.

### Archive move API

Archive and restore are Graph **move**, not a category or a local flag. They do not PATCH `isRead`.

```
POST /users/{mailbox}/messages/{id}/move
{ "destinationId": "archive" }   // or "inbox"
```

If Graph rejects the well-known name (400 / 404), the widget resolves the folder id and retries with that id.

### Claims, deals, Bulk Updater

1. Prefer claim numbers from the **original outbound** body (then subject). If none, scan the rest of the thread.
2. Valid claim form: seven digits starting with `10` (`10` + five digits). Labeled lists and “claim / claim number” prose are preferred over a loose scan. `Thread ID` values are masked so they are not treated as claims.
3. Resolve each number to a CRM Deal: `ZOHO.CRM.API.searchRecord` first, then `zdbconnection` `GET /crm/v2/Deals/search` (`Deal_Name` equals, then starts-with, then word), then COQL (`select id, Deal_Name from Deals where …`).
4. Chip URL: Deal canvas when a deal id is found; otherwise CRM search `…/search?searchword={claim}`.
5. **Open the Bulk Updater** uses:

`https://creatorapp.zoho.com/zohoadmin_condata/stage-bulk-updater/#Form:Updater_Form?Claims=` plus comma-separated claim numbers.

### Widget zip

Build with `npm run widget:zip`. The zip root must be:

```
plugin-manifest.json
app/widget.html
app/css/styles.css
app/js/config.js
app/js/widget.js
app/translations/en.json
```

| Rule | Detail |
| --- | --- |
| Zip layout | **No wrapping folder.** `plugin-manifest.json` and `app/` sit at the zip root. |
| Manifest | Widget URL `/app/widget.html`. Location `crm_home_dashboard`. Name **Carrier Responses**. |
| CSS | Relative `href="css/styles.css"` (version query allowed). **No `crossorigin`** on the stylesheet link. Inbox CSS is also inlined as a `<style>` fallback. |
| Do not pack | README, Deluge (`.dg`), `connectors`, `node_modules`, `.env`, or secrets. |
| Packed `config.js` | `zdbconnection` for CRM, Graph connection empty, **no** Express / tunnel / localhost API URL. |
| Packed `widget.js` | Must not mention `carrier_graph_proxy`, `FUNCTIONS.execute`, or a CRM function execute URL. |
| `connect-src` | CRM, `login.microsoftonline.com`, `graph.microsoft.com`, and Creator. Do not whitelist a tunnel or localhost origin. |

### Versioning

| Environment | Rule |
| --- | --- |
| Development / local | Bump the **middle** digit. Current: **1.1.0**. Next: **1.2.0**. Prefer `npm run release:minor`. |
| Production | Independent version line. Do not assume it matches development. |

`package.json` and `widget/plugin-manifest.json` both carry the version. Vite injects `__APP_VERSION__` into the UI. After upload, confirm the visible number in the top bar matches the zip (for example `Carrier-Responses-v1.1.0-standalone.zip`).

### Do not restore

These are **not** the current mail path. Do not bring them back as required production design:

- Local **Express** as the widget’s mail API
- A **Cloudflare** (or other) tunnel from a PC
- An extra Zoho CRM Function for mail (including Deluge `carrier_graph_proxy`)
- A last-7-days Graph date window
- Prefetching the whole mailbox (or a 2000-message list buffer)
- Scanning 1000 Sent Items before the first inbox page
- Opening every inbox thread to find originals
- A second Graph connection named `msgraph`

Local Express exists only for developers running the Vite app on a workstation (`import.meta.env.DEV`). It is not used in the published zip.

### Known limits

- This is **not** a full historical dump of the mailbox. Each list page is one Graph page of the selected size.
- For a **selected user**, Sent Items Reply-To search is **capped** (about 100 per request, at most two pages / 200 scanned, 8-second timeout per hop). Originals outside that scan are not indexed, so their replies are not listed for that user.
- **All Users** is closer to “what is in this folder now,” but still page-sized.
- Claim chips depend on numbers found in the thread and on Deal name search. A missing chip or a search-only chip means no matching Deal was resolved.
- The User list only includes eligible Carrier Management roles. If the signed-in user is not in that list, the dropdown stays on All Users and unlocked.

---

*Documented from Carrier Responses 1.1.0 source. Next development version: 1.2.0.*
