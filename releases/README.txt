Carrier Responses — web tab widget releases

This folder stores the published standalone widget zip for Zoho CRM (home dashboard / WebTab29).

Web tab package (upload this zip in Setup → Developer Space → Widgets):
  Carrier-Responses-v{version}-standalone.zip

Build a new release zip from the repo root:

  npm run widget:zip

That writes the same file here and to your Downloads folder.

The related-list widget is a separate zip: npm run widget:zip:related (not stored in this folder by default).

Do not commit .env or secrets. The zip contains only static app/ + plugin-manifest.json.