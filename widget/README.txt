Carrier Responses - standalone Zoho widget

This zip is static files in a Zoho iframe (HTML/JS/CSS). Node/Express cannot run inside it.
This zip does NOT contain Azure client secrets. Mail does not use a PC, Express, or a tunnel.
This zip does NOT require a CRM function. Change Claim(s) Stage updates Deals through zdbconnection.

Graph OAuth lives in Zoho CRM as Organization Variable named exactly: graph
(already created). The widget reads it with ZOHO.CRM.API.getOrgVariable("graph").

----------------------------------------------------------------------------
HOW MAIL AND CRM DATA ARE LOADED
----------------------------------------------------------------------------

Graph mail (no CRM function):

  1) ZOHO.CRM.API.getOrgVariable("graph")
     JSON: tenant_id, client_id, client_secret, scope, grant_type
  2) Azure client-credentials token
     POST https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token
     Clean URL — no query string, no secrets in the URL.
     Browser fetch first (may CORS-fail), then zdbconnection:
       method POST, param_type 1 (form),
       headers Content-Type application/x-www-form-urlencoded,
       parameters { grant_type, client_id, client_secret, scope }.
     If the object body is dropped, retry parameters as one form string:
       grant_type=client_credentials&client_id=...&client_secret=...&scope=...
  3) Graph GET graph.microsoft.com with
     headers: { Authorization: "Bearer " + azureJwt }
     The JWT must have two dots. Never a Zoho token.

  Widget call (Batch Pro shape, 20s timeout):

    ZOHO.CRM.CONNECTION.invoke("zdbconnection", {
      url: "https://graph.microsoft.com/v1.0/users/correspondence@condata.com/mailFolders/inbox/messages",
      method: "GET",
      headers: { Authorization: "Bearer " + azureJwt }
    })

  If zdbconnection blocks Microsoft hosts, allow login.microsoftonline.com
  and graph.microsoft.com on connection zdbconnection (or their HTTP connector).
  Do not create a CRM function.

Zoho CRM deals (zdbconnection only — never Graph):

  ZOHO.CRM.CONNECTION.invoke("zdbconnection", {
    url: "https://www.zohoapis.com/crm/v2/Deals/search",
    method: "GET",
    parameters: { criteria: "(Deal_Name:equals:1012345)" }
  })

  Word search uses parameters: { word: "1012345" }.
  Signed-in name: ZOHO.CRM.CONFIG.getCurrentUser (SDK, not Graph).

Claim canvas URL:
  https://crm.zoho.com/crm/org796073821/tab/Potentials/{id}/canvas/5540654000130215213

----------------------------------------------------------------------------
ONE-TIME SETUP
----------------------------------------------------------------------------

Organization Variable graph is already in CRM. Mail does not use a function.

Confirm zdbconnection is Authorized and can reach:
  login.microsoftonline.com
  graph.microsoft.com
  accounts.zoho.com (refresh token → bearer)
  www.zohoapis.com (users and Deals search and Deals update)

Change Claim(s) Stage updates Zoho Deals with a Zoho bearer token:

  1) ZOHO.CRM.FUNCTIONS.execute("getappconfigvariable",
     { variableName: "Zoho_token_parameters" })
     Returns ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_REFRESH_TOKEN for every
     profile (Admin org variables are not readable by all users via getOrgVariable).
  2) POST https://accounts.zoho.com/oauth/v2/token
     grant_type=refresh_token (HTTP.post params, then zdbconnection)
  3) PUT https://www.zohoapis.com/crm/v2/Deals/{id}
     Authorization: Zoho-oauthtoken {access_token}

No CRM Function is required. Do not put OAuth secrets in the widget zip.

Upload this zip as the Carrier Responses home dashboard widget.
Confirm the sidebar / widget shows this build version.

Mailbox: correspondence@condata.com
