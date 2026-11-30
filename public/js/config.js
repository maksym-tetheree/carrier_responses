/**
 * Carrier Responses widget config.
 *
 * Mail (Zoho cloud only — does not use this PC, Express, or a tunnel):
 *   1) ZOHO.CRM.API.getOrgVariable("graph")
 *   2) Azure client-credentials token (browser fetch, then zdbconnection)
 *   3) Graph GET with Authorization: Bearer <azureJwt>
 *
 *   CONNECTION.invoke("zdbconnection", { url, method, param_type?, parameters?, headers? })
 *   Azure helper: param_type 1 multipart/form-data part name "content" (file) +
 *   "filename", or form fields content + filename. Never send data: URIs.
 *   Token POST: login.microsoftonline.com/{tenant}/oauth2/v2.0/token
 *   (clean URL, param_type 1 form body — never credentials on the query string)
 *   Graph URL: graph.microsoft.com — header must be a Microsoft JWT (two dots).
 *   If zdbconnection blocks those hosts, allow them on that connection.
 *
 * Zoho CRM deals + users: CONNECTION.invoke("zdbconnection", { url, method, parameters })
 *   Users: GET /crm/v2/users?type=ActiveUsers (full_name + email). Never Microsoft Graph users.
 *
 * Current user: ZOHO.CRM.CONFIG.getCurrentUser (SDK, not Graph).
 */
window.__CARRIER_GRAPH_FUNCTION__ = "";
window.__CARRIER_GRAPH_CONNECTION__ = "";
window.__CARRIER_GRAPH_MAILBOX__ = "correspondence@condata.com";
window.__CARRIER_ZOHO_CONNECTION__ = "zdbconnection";
window.__CARRIER_ZOHO_WORKDRIVE_CONNECTION__ = "zworkdrive";
window.__CARRIER_ZOHO_API__ = "https://www.zohoapis.com";
window.__CARRIER_ZOHO_ORG_ID__ = "796073821";
window.__CARRIER_ZOHO_CANVAS_ID__ = "5540654000130215213";
window.__CARRIER_ZOHO_CRM_UI__ = "https://crm.zoho.com";
window.__CARRIER_WEB_TAB__ = "WebTab29";
window.__CARRIER_WIDGET_MODE__ = "";
window.__CARRIER_API_BASE__ = "";
window.__CARRIER_API_FALLBACKS__ = [];
window.__CARRIER_PAGES_API__ = "";
