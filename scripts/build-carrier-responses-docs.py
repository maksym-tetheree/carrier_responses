"""Write Carrier Responses widget documentation to Downloads (Word .docx)."""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches

ROOT = Path(__file__).resolve().parents[1]
SHOTS = ROOT / "scripts" / "doc-screenshot" / "output"

WEB_IMAGES: dict[str, tuple[str, str]] = {
    "screen-inbox": (
        "web-inbox-list.png",
        "Web tab — Inbox list with User filter, All / Unread, search, and carrier reply rows (generated from widget build 1.5.0).",
    ),
    "thread-claims": (
        "web-inbox-thread.png",
        "Web tab — selected thread with reading pane and attachment chips (generated harness).",
    ),
    "send-review": (
        "web-send-email.png",
        "Web tab — Send Email wizard (claim lookup, claim table, and carrier contact selection).",
    ),
}

RELATED_IMAGES: dict[str, tuple[str, str]] = {
    "deal-tab": (
        "related-list-inbox.png",
        "Related list — claim-scoped message list with paging (no web-tab User bar or Send Email tabs).",
    ),
    "thread-pane": (
        "related-list-thread.png",
        "Related list — thread reading pane with original outbound and carrier context.",
    ),
}


def ensure_screenshots() -> None:
    capture = ROOT / "scripts" / "capture-correspondence-doc-screenshots.mjs"
    if not capture.is_file():
        return
    subprocess.run(["node", str(capture)], cwd=ROOT, check=True)


def shot_path(filename: str) -> Path:
    return SHOTS / filename


def figure(doc: Document, filename: str, caption: str, width_in: float = 6.35) -> None:
    path = shot_path(filename)
    if not path.is_file():
        para(doc, f"[Screenshot missing: {filename}]")
        return
    picture = doc.add_paragraph()
    picture.alignment = WD_ALIGN_PARAGRAPH.CENTER
    picture.add_run().add_picture(str(path), width=Inches(width_in))
    cap = doc.add_paragraph(caption)
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if cap.runs:
        cap.runs[0].italic = True
    para(doc, "")


def h1(doc: Document, text: str) -> None:
    doc.add_heading(text, level=1)


def h2(doc: Document, text: str) -> None:
    doc.add_heading(text, level=2)


def para(doc: Document, text: str) -> None:
    doc.add_paragraph(text)


def bullet(doc: Document, text: str) -> None:
    p = doc.add_paragraph(text, style="List Paragraph")
    p.paragraph_format.left_indent = p.paragraph_format.left_indent


def build_web_tab_doc() -> Document:
    doc = Document()
    h1(doc, "Correspondence - Web Tab Widget")
    para(
        doc,
        "Version 1.5.0. Zoho CRM web-tab widget (home dashboard and Deal detail)."
        " Carrier Responses is an Outlook-style workspace inside Zoho CRM for the shared mailbox "
        "correspondence@condata.com. Operators read carrier reply threads, work related claims, "
        "archive finished mail, and send new carrier follow-ups. The widget runs from the uploaded "
        "zip in the browser. It does not depend on a PC, Replit, or a local Express server in production.",
    )

    h2(doc, "How to open it")
    bullet(
        doc,
        "Build or obtain the package Carrier-Responses-v1.5.0-standalone.zip "
        "(npm run widget:zip from the Carrier Responses source tree).",
    )
    bullet(
        doc,
        "Upload the zip in Zoho CRM → Setup → Developer Space → Widgets → Create or Update. "
        "Widget name: Carrier Responses.",
    )
    bullet(
        doc,
        "Attach the widget to the CRM home dashboard and/or the Carrier Responses web tab: "
        "https://crm.zoho.com/crm/org796073821/tab/WebTab29",
    )
    bullet(doc, "Open the widget inside Zoho CRM. Outside the CRM iframe, CRM and connection calls do not run.")
    bullet(
        doc,
        "Confirm version 1.5.0 in the top bar (right) and next to the Inbox heading after upload.",
    )
    bullet(
        doc,
        "Mail uses Organization Variable graph (client credentials JSON) and connection zdbconnection "
        "for Microsoft login and Graph when the browser is blocked by CORS. CRM data uses zdbconnection "
        "and the widget SDK only — not Graph.",
    )

    h2(doc, "Screen layout")
    para(
        doc,
        "The top bar shows the User filter (Inbox mode), Inbox | Archived folder switch, build version, "
        "and the signed-in CRM user. Below that, main tabs switch between Inbox and Send Email.",
    )
    bullet(
        doc,
        "Inbox. Lists inbound carrier replies in the current mailbox folder. Selecting a row opens the "
        "conversation in the reading pane.",
    )
    bullet(
        doc,
        "Send Email. A four-step wizard to compose and send mail from correspondence@ with claim context, "
        "carrier contacts, and optional claim PDF attachments.",
    )
    name, caption = WEB_IMAGES["screen-inbox"]
    figure(doc, name, caption)

    h2(doc, "Inbox — user filter and folders")
    bullet(
        doc,
        "User. Lists Zoho CRM Active Users in roles Carrier Management Manager and Carrier Management Analyst. "
        "All Users shows every inbound message in the folder. A named user shows only threads whose original "
        "outbound from correspondence@ had that person's address in Reply-To (not the inbound To line).",
    )
    bullet(
        doc,
        "If the signed-in CRM email matches someone in that list, the User control locks on that person.",
    )
    bullet(
        doc,
        "Inbox | Archived switches Microsoft 365 Inbox and Archive for correspondence@. Switching cancels "
        "in-flight list loads so Archive → Inbox does not hang.",
    )
    bullet(doc, "Search filters subject, preview, and sender after a short debounce.")
    bullet(doc, "All and Unread apply to the current folder. Opening a message marks it read; right-click can mark unread.")
    bullet(doc, "Page size 10, 20, or 50 (default 20). The choice is remembered in the browser.")

    h2(doc, "Inbox — read a thread")
    bullet(doc, "Replies are newest first. The original outbound from correspondence@ is tagged Original; other sent mail is tagged Sent.")
    bullet(doc, "Cards show From, To, Reply-To, and Cc or Bcc when present.")
    bullet(doc, "Inline images (cid:) resolve when the thread opens; attachments appear on the latest inbound message.")
    bullet(
        doc,
        "Related claims. When claim numbers (10 + five or six digits) appear in the thread, chips open the "
        "Deal canvas when a match is found, or CRM search otherwise. Open the Bulk Updater opens Creator "
        "stage-bulk-updater with those claim numbers.",
    )
    bullet(
        doc,
        "Change Claim Stage and Claim Confidence modals update Deals from the thread context (Zoho OAuth via "
        "getappconfigvariable and zdbconnection, not Graph).",
    )
    name, caption = WEB_IMAGES["thread-claims"]
    figure(doc, name, caption)

    h2(doc, "Inbox — archive and bulk actions")
    bullet(doc, "Archive or Move to Inbox uses Microsoft Graph message move — not a local flag.")
    bullet(doc, "Row checkboxes, Select all on this page, and modifier-click support multi-select.")
    bullet(doc, "Create new email and attach starts a compose flow from selected messages.")
    bullet(doc, "Refresh reloads mail and clears the short-lived Sent Items Reply-To index used for per-user matching.")

    h2(doc, "Send Email wizard")
    para(doc, "Send Email is a sidebar plus four steps:")
    bullet(doc, "Step 1 — Enter claim numbers. Paste or type claim numbers; CRM loads matching Deals and carriers.")
    bullet(doc, "Step 2 — Review claim details. Confirm the claim table (open amount, carrier, status).")
    bullet(doc, "Step 3 — Select recipients. Pick To and Cc from carrier contacts on the Carriers module.")
    bullet(doc, "Step 4 — Review & send. Edit subject and body, manage attachments, then Send email.")
    para(
        doc,
        "Default claim PDFs load through CRM function getclaimpdffiles (standalone.getClaimPdfFiles) with the "
        "shared apikey pattern. Oversize PDFs return an error content type; the widget shows a red notice with "
        "claim numbers and does not attach those files. Loading claim PDFs… appears in red next to Attach file "
        "while PDFs are loading. Operators may add other files with Attach file. Send is allowed with an empty "
        "body when recipients and subject are set (signature may supply HTML).",
    )
    para(doc, "Sent folder in the Send Email sidebar lists recent outbound messages from Sent Items for quick reference.")
    name, caption = WEB_IMAGES["send-review"]
    figure(doc, name, caption)

    h2(doc, "Mail and CRM architecture")
    bullet(
        doc,
        "graph org variable → Azure client-credentials token → Graph for correspondence@ (inbox, archive, "
        "sent, send, move). Browser fetch first; zdbconnection fallback with 20-second hop timeouts.",
    )
    bullet(
        doc,
        "zdbconnection must allow login.microsoftonline.com, graph.microsoft.com, accounts.zoho.com, and "
        "www.zohoapis.com.",
    )
    bullet(doc, "No Deluge mail proxy and no Express tunnel in the published zip.")
    bullet(
        doc,
        "Optional CRM functions: getappconfigvariable (Zoho_token_parameters for Deal updates), "
        "getclaimpdffiles (claim PDF attachments on send).",
    )

    h2(doc, "Widget package")
    bullet(doc, "Zip root: plugin-manifest.json and app/ (widget.html, css, js, translations). No wrapping folder.")
    bullet(
        doc,
        "Manifest locations: crm_home_dashboard and crm.record.now. Name Carrier Responses. URL /app/widget.html.",
    )
    bullet(doc, "Development releases bump the middle version digit. Production may use a separate version line.")

    h2(doc, "What this widget does not do")
    bullet(doc, "It does not run as a full historical export of the entire mailbox; each page is one Graph page of the selected size.")
    bullet(
        doc,
        "Per-user Reply-To matching is capped (Sent Items search limits). Originals outside the scan do not "
        "appear for that user.",
    )
    bullet(doc, "It does not use Graph for CRM users, Deals, or carrier contacts.")
    bullet(doc, "It is not the Deal related-list widget; install the separate related-list zip on Deals for claim-scoped threads on a record.")

    return doc


def build_related_list_doc() -> Document:
    doc = Document()
    h1(doc, "Correspondence - Related List Widget")
    para(
        doc,
        "Version 1.73.0-staging. Zoho CRM related-list widget on the Deals module."
        " This is a second package from the same Carrier Responses codebase. It embeds on a Deal record "
        "and lists email threads for that claim only — both outbound originals and inbound carrier replies "
        "linked by Microsoft conversation id or Claim Emails Thread ID fields on the Deal. It does not open "
        "the WebTab29 home tab and does not show the Send Email wizard or the global User filter.",
    )

    h2(doc, "How to install it")
    bullet(
        doc,
        "Build or obtain Carrier-Responses-Related-List-v1.73.0-staging-standalone.zip "
        "(npm run widget:zip:related).",
    )
    bullet(doc, "Zoho CRM → Setup → Developer Space → Widgets → Create or Update. Upload the related-list zip.")
    bullet(doc, "Setup → Customization → Modules and Fields → Deals → Related Lists → Add Related List → Widget → Carrier Responses.")
    bullet(
        doc,
        "Keep the main web-tab zip (for example Carrier-Responses-v1.5.0-standalone.zip) installed separately "
        "for the home dashboard and WebTab29.",
    )
    bullet(
        doc,
        "Open a Deal whose Deal Name is the claim number (10 + five or six digits, for example 1053699).",
    )

    h2(doc, "What appears on the Deal")
    para(
        doc,
        "The related list pane shows the claim number in the header, widget build 1.73.0-staging, All | Unread "
        "filters, paging (10 / 20 / 50), and Refresh. There is no Inbox | Archived switch and no top-level "
        "Inbox / Send Email tabs.",
    )
    bullet(
        doc,
        "On load the widget reads PageLoad Entity and EntityId from the SDK, loads Deal_Name as the claim filter, "
        "and discovers Thread IDs from the Deal's Claim Emails (or equivalent) related list via CRM APIs.",
    )
    bullet(
        doc,
        "The message list is built with relatedListRows: inbound and relevant sent mail that share those "
        "conversation or thread identifiers. Undeliverable and bounce messages are omitted.",
    )
    bullet(
        doc,
        "Selecting a row opens the same thread reading experience as the web tab (original, replies, related "
        "claims bar when numbers are found). Archive controls are limited compared to the full inbox; the list "
        "is scoped to the claim.",
    )
    bullet(
        doc,
        "The iframe height resizes to fit content so the Deal related list does not trap scroll inside a fixed "
        "short frame.",
    )
    name, caption = RELATED_IMAGES["deal-tab"]
    figure(doc, name, caption)
    name, caption = RELATED_IMAGES["thread-pane"]
    figure(doc, name, caption)

    h2(doc, "Empty and error states")
    bullet(doc, "If Deal Name is not a valid claim number, a banner explains the record cannot be used.")
    bullet(doc, "If no threads match, the list shows No email threads for this claim.")
    bullet(
        doc,
        "If Graph or connection setup fails, the same connection-missing guidance as the web tab appears "
        "(allow Graph hosts on zdbconnection).",
    )

    h2(doc, "Mail and CRM architecture")
    bullet(
        doc,
        "Same graph org variable and Graph mailbox correspondence@ as the web-tab widget. Same zdbconnection "
        "fallback pattern.",
    )
    bullet(
        doc,
        "Claim context comes from the Deal record in CRM, not from URL widgetparams or WebTab29 handoff.",
    )
    bullet(
        doc,
        "Manifest location: related_list only. Whitelisted domains match mail, CRM, WorkDrive, and Azure blob "
        "hosts used by shared code paths.",
    )

    h2(doc, "Widget package")
    bullet(doc, "Zip name prefix Carrier-Responses-Related-List-v{version}-standalone.zip.")
    bullet(doc, "Source manifest: widget/related-list/plugin-manifest.json (version line independent of the web-tab package.json version).")
    bullet(doc, "Same app bundle as the web tab (shared widget.js build); only the manifest and widget location differ.")

    h2(doc, "What this widget does not do")
    bullet(doc, "It does not replace the WebTab29 inbox for all correspondence or per-user Reply-To filtering.")
    bullet(doc, "It does not send new carrier batch emails or run the Send Email four-step wizard.")
    bullet(doc, "It does not open WebTab29 in a new tab when you open a Deal (no modal handoff from the related list).")
    bullet(doc, "It does not list mail for claims other than the open Deal's Deal Name.")

    return doc


def main() -> None:
    ensure_screenshots()
    downloads = Path.home() / "Downloads"
    web_path = downloads / "Correspondence - Web Tab Widget.docx"
    rel_path = downloads / "Correspondence - Related List Widget.docx"
    build_web_tab_doc().save(web_path)
    build_related_list_doc().save(rel_path)
    print(f"Wrote {web_path}")
    print(f"Wrote {rel_path}")


if __name__ == "__main__":
    main()