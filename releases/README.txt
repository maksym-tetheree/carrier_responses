Carrier Responses — widget release zips

This folder stores published standalone widget zips for Zoho CRM.

Web tab (home dashboard / WebTab29):
  Carrier-Responses-v{version}-standalone.zip
  Build: npm run widget:zip

Related list (Potential Deal Emails on Deals):
  Carrier-Responses-Related-List-v{version}-standalone.zip
  Build: npm run widget:zip:related
  Version comes from widget/related-list/plugin-manifest.json.

Each build also writes the same file to dist/ and your Downloads folder.

Do not commit .env or secrets. Zips contain only static app/ + plugin-manifest.json.