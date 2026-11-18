# Carrier Responses

Carrier Responses is an Outlook-style inbox inside Zoho CRM. It shows **inbound carrier replies** to the shared mailbox **correspondence@condata.com**, together with the original outbound email and any later messages in the same conversation.

Operators use it to read a thread, see related claim numbers, open those deals in CRM, and archive mail they have finished with. It does not send mail.

This page describes **version 1.1.0**.

---

## Who uses it and where it lives

The app is a **Zoho CRM widget** (home / dashboard web tab) named **Carrier Responses**. People in Carrier Management open it from CRM. There is nothing to install on a PC.

The product version is shown in two places:

- Top-right of the widget, next to the signed-in CRM name
- Next to the **Inbox** / **Archived** heading

Empty and error states also show **Widget build 1.1.0**.

Each development release bumps the **middle** digit: **1.1.0 → 1.2.0 → 1.3.0**. Production and development can carry different version numbers. After an upload, confirm the number in the widget matches the zip you published.

---

## How to use it

### User filter

The **User** control sits at the top left.

| Choice | What you see |
| --- | --- |
| **All Users** | Every inbound carrier reply in the current folder (Inbox or Archived). |
| A named user | Only inbound replies that belong to that person (see [How mail is chosen](#how-mail-is-chosen)). |

The list is **Zoho CRM Active Users** in the roles **Carrier Management Manager** and **Carrier Management Analyst**. Labels are full names; the filter value is the person’s email (plus any alias emails stored on their CRM user).

If the signed-in CRM login email matches someone in that list, the dropdown **locks** on that person. They cannot switch to All Users or another user. If there is no match, the default is **All Users** and the dropdown stays unlocked.

### Inbox and Archived

Use **Inbox | Archived** to switch folders. These are the mailbox’s Inbox and Archive folders in Microsoft 365, not a local list.

Switching folders **cancels** the previous folder’s in-flight mail requests so the new list can load. If that cancel is missing, Archive → Inbox can sit on a spinner. Version 1.1.0 includes this cancel.

### Search, All / Unread, and the pager

- **Search** filters the current folder (subject, preview, and sender). Typing is applied after a short pause.
- **All** and **Unread** apply to the current folder. Opening a message marks it read. Right-click a single row to **Mark as unread**.
- The pager offers **10 / 20 / 50** messages per page. The default is **20**. The choice is remembered in the browser. Each page asks Microsoft Graph for that many messages (`$top` equals the page size).

With **All Users** and no search, the All / Unread badges use the folder totals from Graph. With a selected user, the badge is how many matching messages have been loaded so far, with **+** if another page exists. That is not a full historical count.

**Refresh** reloads mail and clears the short-lived Sent Items index used for per-user matching.

### Open a thread

Select a row to open the conversation on the right.

- Messages are listed **newest first** (replies at the top).
- The original outbound from correspondence@ is tagged **Original**.
- Other mail from correspondence@ is tagged **Sent**.
- Each card shows **From**, **To**, and **Reply-To** (and Cc / Bcc when present). An empty Reply-To shows as an em dash.
- Attachments appear on the latest inbound message.

### Related claims and Bulk Updater

When claim numbers are found in the thread, a **Related claims** bar appears.

- Each chip opens the matching **Deal** on the CRM canvas when a deal is found.
- If no deal is found, the chip opens CRM search for that number.
- **Open the Bulk Updater** opens the Creator stage Bulk Updater form with those claim numbers in the `Claims` parameter (comma-separated).

### Archive, restore, and bulk select

| Action | How |
| --- | --- |
| Archive one | Hover the Inbox row and use the archive control, or right-click → **Archive**. Confirm the prompt. |
| Restore one | Hover the Archived row and use **Move to Inbox**, use the button in the reading pane, or right-click. Confirm the prompt. |
| Select several | Checkboxes, **Select all on this page**, Ctrl/Cmd-click, or Shift-click for a range. |
| Bulk archive / restore | Right-click the selection. Confirm. Progress shows as “Moving *n* of *m*…”. Failures stay on screen. |

Archive and restore **move** the message in the mailbox (Graph `move`). They do not change read/unread by themselves.

---

## How mail is chosen

### Simple picture

The list is **inbound carrier replies** to correspondence@, not mail the shared mailbox sent.

- **All Users** — every inbound message in Inbox or Archived (drafts and bounce/undeliverable notices are omitted).
- **One user** — only inbound replies that continue a conversation started by correspondence@ **with that user’s address in Reply-To** on the original outbound.

The filter is **not** “this person was on the To line of the inbound.” Many carrier replies go to correspondence@ itself. Ownership is taken from **Reply-To on the original we sent**.

### Precise matching (selected user)

1. Search **Sent Items** for originals **from correspondence@** whose **Reply-To** includes that user (or an alias on their CRM user).
2. Collect those originals’ Microsoft **conversation IDs** and any **Thread ID:** value in the subject.
3. Show inbound Inbox or Archive messages that share a conversation ID or Thread ID.

The widget does **not** open every inbox thread to hunt for originals.

### Why counts differ per user

| Situation | Why the list looks different |
| --- | --- |
| All Users vs a named user | All Users is the folder. A named user is only threads whose original Reply-To matches that person. |
| Two people on the same thread | A thread appears for a user only if they were on the original Reply-To. |
| Older mail missing for a user | The Sent Items search used to find originals is **capped**. Originals outside that scan are not indexed, so their replies are not listed for that user. |
| Badge says *n*+ | More matching pages exist; the badge is not a full mailbox total. |
| Bounce / “Undeliverable” | Those are excluded from the inbound list. |

---

## How it talks to mail and CRM

The published widget is static HTML, CSS, and JavaScript in a Zoho iframe. Mail and CRM calls run **in the browser**, using the CRM widget SDK and the existing connection **zdbconnection**. Azure client credentials are **not** packaged in the zip.

### Organization variable `graph`

CRM already has an Organization Variable named **`graph`** (Setup → Developer Space → Variables). It holds a JSON client-credentials document (tenant, application id, secret, scope, grant type). The widget reads it with `ZOHO.CRM.API.getOrgVariable("graph")`.

Do not put that JSON in the widget zip. Do not create a CRM function to proxy mail.

### Token and Microsoft Graph

1. Read `graph`.
2. Request an Azure **client-credentials** access token (form POST to Microsoft login, credentials in the body, not on the URL).
3. Call **Microsoft Graph** for `correspondence@condata.com` with that token as `Authorization: Bearer …` (a Microsoft JWT, never a Zoho token).

The browser may try the token and Graph calls directly. If the browser is blocked, the same calls go through **`zdbconnection`**. Connection hops time out after 20 seconds.

If mail fails with a host-allow message, authorize **login.microsoftonline.com** and **graph.microsoft.com** on **zdbconnection** (or its HTTP connector), then Refresh. Do not add a CRM function.

### Graph usage (engineers)

| Need | Graph |
| --- | --- |
| List | Inbox or Archive messages, `$top` = 10 / 20 / 50, lean fields (no body on the list). |
| Unread | `$filter=isRead eq false` when Graph allows it. |
| Search | Graph `$search` (cannot be combined with `$orderby` / `$filter`). |
| Per-user index | Capped Sent Items search, cached about five minutes (cleared on Refresh). |
| Thread | Conversation by `conversationId`, plus Sent Items / Thread ID backfill for the original. |
| Archive / restore | `POST …/messages/{id}/move` with destination Archive or Inbox. |

### CRM users and deals

All CRM data uses Zoho APIs via the SDK and **zdbconnection**. Graph is never used for users or deals.

| Data | How |
| --- | --- |
| Signed-in name | Zoho widget SDK (`getCurrentUser`). |
| User dropdown | Active Users (`/crm/v2/users` or v3, `type=ActiveUsers`), then the two Carrier Management roles. |
| Claim numbers | Parsed from the thread, preferring the **original outbound** body. Numbers match the usual 7-digit claim form (`10` + five digits). |
| Deal chips | Search Deals by name (equals, then starts-with, then word), then COQL if needed. |
| Chip link | Canvas URL `…/crm/org{orgId}/tab/Potentials/{dealId}/canvas/{canvasId}` when a deal id is found; otherwise CRM search `…/search?searchword={claim}`. |
| Bulk Updater | `https://creatorapp.zoho.com/zohoadmin_condata/stage-bulk-updater/#Form:Updater_Form?Claims=` plus comma-separated claim numbers. |

---

## What is not required

For the **published CRM widget**, mail does **not** need:

- A PC left running
- A local Express server
- A Cloudflare (or other) tunnel
- An extra Zoho CRM Function (including any Deluge mail proxy)

Local Express exists only for developers running the Vite app on a workstation. It is not the mail path in the zip.

---

## Releasing a new widget

1. Bump the **middle** version digit (next development release: **1.2.0**).
2. Build the widget zip (`npm run widget:zip`). The packer names the file uniquely, for example `Carrier-Responses-v1.2.0-standalone.zip`.
3. Confirm the zip root is:

```
plugin-manifest.json
app/widget.html
app/css/styles.css
app/js/config.js
app/js/widget.js
app/translations/en.json
```

There must be **no wrapping folder**, no README inside the zip, no Deluge files, and no secrets.

4. Upload that zip as the Carrier Responses widget in Zoho CRM.
5. Open the web tab and confirm the **visible version** matches the zip (top bar and Inbox heading). If CRM cached an older iframe, refresh or re-open the tab.

`plugin-manifest.json` must allow CRM, Microsoft login, Graph, and Creator (`connect-src`), and must **not** whitelist a localhost or tunnel URL.

---

## Known limits

- Each list page fetches **one Graph page** of the selected size (10 / 20 / 50). Extra Graph pages are used only to refill the current page after inbound / bounce filters drop rows. The widget does **not** prefetch the whole mailbox.
- For a **selected user**, Sent Items search is **capped** (about 100 messages per request, at most two pages / 200 scanned, 8-second timeout per hop). It does **not** list every historical email for that person.
- **All Users** is closer to “what is in this folder now,” but still page-sized. Do not treat the UI as a complete archive search of correspondence@.
- Claim chips depend on numbers found in the thread and on Deal name search. A missing chip or a search-only chip means no matching Deal was resolved.
- The User list only includes eligible Carrier Management roles. Other CRM users will not appear; if the signed-in user is not in that list, the dropdown stays on All Users and unlocked.

---

*Documented from Carrier Responses 1.1.0 source. Next development version: 1.2.0.*
