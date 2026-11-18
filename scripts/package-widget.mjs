import { execFileSync } from "child_process";
import fs from "fs";
import os from "os";
import path from "path";
import { fileURLToPath } from "url";

const RELATED = process.argv.includes("--related");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const dist = path.join(root, "dist");
const staging = RELATED
  ? fs.mkdtempSync(path.join(os.tmpdir(), "carrier-related-list-"))
  : path.join(dist, "widget-package");
const relatedManifestSrc = path.join(root, "widget", "related-list", "plugin-manifest.json");
const manifestSrc = RELATED ? relatedManifestSrc : path.join(root, "widget", "plugin-manifest.json");
const pkg = JSON.parse(fs.readFileSync(path.join(root, "package.json"), "utf8"));
const version = RELATED
  ? JSON.parse(fs.readFileSync(relatedManifestSrc, "utf8")).version
  : pkg.version || "0.0.0";
const zipName = RELATED
  ? `Carrier-Responses-Related-List-v${version}-standalone.zip`
  : `Carrier-Responses-v${version}-standalone.zip`;
const distZip = path.join(dist, zipName);
const downloadsDir = path.join(os.homedir(), "Downloads");
const downloadsZip = path.join(downloadsDir, zipName);
const releasesDir = path.join(root, "releases");
const releasesZip = path.join(releasesDir, zipName);
const downloadsReadme = path.join(
  downloadsDir,
  RELATED ? "Carrier-Responses-Related-List-README.txt" : "Carrier-Responses-README.txt",
);

const ALLOWED_FILES = [
  "plugin-manifest.json",
  "app/widget.html",
  "app/css/styles.css",
  "app/js/config.js",
  "app/js/widget.js",
  "app/translations/en.json",
];
const FORBIDDEN_NAME_RE = /(^|\/)(README\.txt|node_modules|deluge|\.dg|connectors)(\/|$)/i;

if (RELATED) {
  execFileSync("npm", ["run", "build:widget"], {
    cwd: root,
    stdio: "inherit",
    env: { ...process.env, WIDGET_VERSION: version },
    shell: true,
  });
}
if (!fs.existsSync(path.join(dist, "index.html"))) {
  throw new Error("Missing dist/index.html. Run `npm run build:widget` first.");
}
if (!fs.existsSync(manifestSrc)) {
  throw new Error(RELATED ? "Missing widget/related-list/plugin-manifest.json" : "Missing widget/plugin-manifest.json");
}

function parseDotEnv() {
  const envPath = path.join(root, ".env");
  const out = {};
  if (!fs.existsSync(envPath)) return out;
  const text = fs.readFileSync(envPath, "utf8");
  for (const line of text.split(/\r?\n/)) {
    if (!line || line.trim().startsWith("#")) continue;
    const eq = line.indexOf("=");
    if (eq < 0) continue;
    const key = line.slice(0, eq).trim();
    let value = line.slice(eq + 1).trim();
    if ((value.startsWith('"') && value.endsWith('"')) || (value.startsWith("'") && value.endsWith("'"))) {
      value = value.slice(1, -1);
    }
    out[key] = value;
  }
  return out;
}

function setWindowConfig(js, key, value) {
  const line = `window.${key} = ${JSON.stringify(String(value ?? ""))};`;
  const re = new RegExp(`window\\.${key}\\s*=\\s*[^;]*;`);
  if (re.test(js)) return js.replace(re, line);
  return `${js.trimEnd()}\n${line}\n`;
}

function setWindowConfigRaw(js, key, raw) {
  const line = `window.${key} = ${raw};`;
  const re = new RegExp(`window\\.${key}\\s*=\\s*[^;]*;`);
  if (re.test(js)) return js.replace(re, line);
  return `${js.trimEnd()}\n${line}\n`;
}

function bakeWidgetConfig(configPath) {
  const env = parseDotEnv();
  const mailbox = env.GRAPH_MAILBOX || "correspondence@condata.com";
  if (!fs.existsSync(configPath)) {
    throw new Error(`Missing ${configPath}`);
  }
  let js = fs.readFileSync(configPath, "utf8");
  js = setWindowConfig(js, "__CARRIER_GRAPH_FUNCTION__", "");
  js = setWindowConfig(js, "__CARRIER_GRAPH_CONNECTION__", "");
  js = setWindowConfig(js, "__CARRIER_ZOHO_CONNECTION__", "zdbconnection");
  js = setWindowConfig(js, "__CARRIER_ZOHO_WORKDRIVE_CONNECTION__", "zworkdrive");
  js = setWindowConfig(js, "__CARRIER_ZOHO_API__", "https://www.zohoapis.com");
  js = setWindowConfig(js, "__CARRIER_GRAPH_MAILBOX__", mailbox);
  js = setWindowConfig(js, "__CARRIER_WEB_TAB__", "WebTab29");
  js = setWindowConfig(js, "__CARRIER_WIDGET_MODE__", RELATED ? "related_list" : "");
  js = setWindowConfig(js, "__CARRIER_API_BASE__", "");
  js = setWindowConfigRaw(js, "__CARRIER_API_FALLBACKS__", "[]");
  js = js.replace(/\r?\nwindow\.__CARRIER_GRAPH_TENANT_ID__\s*=\s*[^;]*;/g, "");
  js = js.replace(/\r?\nwindow\.__CARRIER_GRAPH_CLIENT_ID__\s*=\s*[^;]*;/g, "");
  js = js.replace(/\r?\nwindow\.__CARRIER_GRAPH_CLIENT_SECRET__\s*=\s*[^;]*;/g, "");
  js = js.replace(/\r?\nwindow\.__CARRIER_GRAPH_SCOPE__\s*=\s*[^;]*;/g, "");
  fs.writeFileSync(configPath, js);
  console.log("Packed app/js/config.js with mailbox; mail uses getOrgVariable + zdbconnection, no CRM function.");
}

function posixJoin(...parts) {
  return parts.join("/").replace(/\\/g, "/");
}

fs.rmSync(staging, { recursive: true, force: true });
fs.mkdirSync(path.join(staging, "app", "css"), { recursive: true });
fs.mkdirSync(path.join(staging, "app", "js"), { recursive: true });
fs.mkdirSync(path.join(staging, "app", "translations"), { recursive: true });

const manifest = JSON.parse(fs.readFileSync(manifestSrc, "utf8"));
manifest.version = version;
delete manifest.connectors;
delete manifest.description;
if (RELATED) {
  manifest.modules = manifest.modules || {};
  manifest.modules.widgets = [
    {
      location: "related_list",
      name: "Carrier Responses",
      logo: "https://www.zoho.com/crm/images/logo/zoho-crm-logo.svg",
      url: "/app/widget.html",
    },
  ];
} else if (Array.isArray(manifest.modules?.widgets)) {
  manifest.modules.widgets = manifest.modules.widgets.filter((widget) => widget.location !== "related_list");
  for (const widget of manifest.modules.widgets) {
    widget.name = "Carrier Responses";
    widget.url = "/app/widget.html";
    widget.location = widget.location || "crm_home_dashboard";
    widget.logo = widget.logo || "https://www.zoho.com/crm/images/logo/zoho-crm-logo.svg";
  }
}
fs.writeFileSync(path.join(staging, "plugin-manifest.json"), `${JSON.stringify(manifest, null, 2)}\n`);

const distJs = path.join(dist, "js", "widget.js");
const distConfig = path.join(dist, "js", "config.js");
if (!fs.existsSync(distJs)) throw new Error("Missing dist/js/widget.js");
if (!fs.existsSync(distConfig)) throw new Error("Missing dist/js/config.js");
fs.copyFileSync(distJs, path.join(staging, "app", "js", "widget.js"));
fs.copyFileSync(distConfig, path.join(staging, "app", "js", "config.js"));
bakeWidgetConfig(path.join(staging, "app", "js", "config.js"));

const translationsSrc = path.join(dist, "translations", "en.json");
const translationsDest = path.join(staging, "app", "translations", "en.json");
if (fs.existsSync(translationsSrc)) fs.copyFileSync(translationsSrc, translationsDest);
else fs.writeFileSync(translationsDest, "{}\n");

const readmeSrc = path.join(root, RELATED ? "widget/related-list/README.txt" : "widget/README.txt");
if (fs.existsSync(readmeSrc)) {
  fs.copyFileSync(readmeSrc, downloadsReadme);
}

const srcCss = path.join(root, "src", "styles.css");
const destCss = path.join(staging, "app", "css", "styles.css");
if (!fs.existsSync(srcCss)) {
  throw new Error("Missing src/styles.css — cannot pack widget CSS.");
}
fs.copyFileSync(srcCss, destCss);
const cssText = fs.readFileSync(destCss, "utf8");
if (!cssText.includes(".top-bar") || !/\bbody\b/.test(cssText) || !cssText.includes("background")) {
  throw new Error("Packed app/css/styles.css is missing inbox rules (body / .top-bar / background).");
}
const cssFlat = cssText.replace(/\s+/g, " ");
if (/Times New Roman/.test(cssText) || /font-family:\s*Georgia/.test(cssText)) {
  throw new Error("Packed CSS still has serif heading fonts.");
}
if (!cssFlat.includes("html, body, h1, h2, button, input, *")) {
  throw new Error("Packed CSS must force sans-serif on html, body, h1, h2, button, input, *.");
}
    if (!cssText.includes(".spinner") || !cssText.includes(".context-menu") || !cssText.includes(".claims-bar") || !cssText.includes(".bulk-updater-btn") || !cssText.includes(".change-stage-btn") || !cssText.includes(".actions-btn") || !cssText.includes(".actions-menu") || !cssText.includes(".stage-modal") || !cssText.includes(".stage-claim-table") || !cssText.includes(".stage-claim-extra-box") || !cssText.includes(".stage-extra-control") || !cssText.includes(".stage-edit-panel") || !cssText.includes(".stage-claim-row.dirty") || !cssText.includes(".stage-col-notes") || !cssText.includes("12.5rem") || !cssText.includes("28rem") || !cssText.includes(".stage-success-banner") || !cssText.includes(".file-err") || !cssText.includes(".reading-loading") || !cssText.includes(".user-combobox-search") || !cssText.includes(".user-combobox-locked") || !cssText.includes(".status-debug") || !cssText.includes(".widget-build") || !cssText.includes(".app-version") || !cssText.includes(".pane-version") || !cssText.includes(".archive-btn") || !cssText.includes(".unarchive-btn") || !cssText.includes(".folder-switch") || !cssText.includes(".list-pager") || !cssText.includes(".list-pager-size") || !cssText.includes(".list-select-bar") || !cssText.includes(".row-check") || !cssText.includes(".message-row.picked") || !cssText.includes(".claim-filter-banner")) {
      throw new Error("Packed CSS must include inbox spinner, reading-pane loader, context menu, claims bar, bulk updater button, change-stage button, stage modal, stage success banner, searchable user dropdown, locked user dropdown, empty-state search diagnostic, widget-build version, visible app-version chrome, hover archive button, hover unarchive button, Inbox/Archived folder switch, list pager, multi-select highlight, and claim-filter banner.");
    }
    if (RELATED && !cssText.includes(".related-list-app")) {
      throw new Error("Related-list CSS must include .related-list-app.");
    }
    if (RELATED && !cssText.includes(".related-list-app .top-bar")) {
      throw new Error("Related-list CSS must hide the User / folder top bar.");
    }
    if (RELATED && (!cssText.includes(".outlook-inbox") || !cssText.includes(".outlook-claim"))) {
      throw new Error("Related-list CSS must include the Outlook inbox layout.");
    }
    if (RELATED && cssText.includes("min-height: 1400px")) {
      throw new Error("Related-list CSS must not force a 1400px empty pane.");
    }
    if (RELATED && cssText.includes("min-height: 900px")) {
      throw new Error("Related-list CSS must not force 900px inside the iframe.");
    }
    if (RELATED && !cssText.includes("html.related-list-app") ) {
      throw new Error("Related-list CSS must lock the iframe document so only the Zoho page scrolls.");
    }
    if (RELATED && !cssText.includes(".related-list-app .body-frame")) {
      throw new Error("Related-list CSS must show the original letter in the reading pane.");
    }
    if (RELATED && cssText.includes(".workdrive-frame")) {
      throw new Error("Related-list CSS must not embed the WorkDrive file viewer.");
    }
    if (RELATED && !cssText.includes("position: sticky")) {
      throw new Error("Related-list CSS must lock the thread list so it is not scrollable.");
    }
    if (RELATED && !cssText.includes("overflow-y: auto")) {
      throw new Error("Related-list CSS must scroll only the letter pane.");
    }
    if (RELATED && !cssText.includes("scrollbar-width: thin")) {
      throw new Error("Related-list CSS must show the letter scrollbar.");
    }
    if (RELATED && !cssText.includes(".related-list-app.outlook-inbox .row-copy")) {
      throw new Error("Related-list CSS must keep list text inside the left column.");
    }
    if (RELATED && !cssText.includes(".related-list-app.outlook-inbox .pane-head-row")) {
      throw new Error("Related-list CSS must hide the Inbox / All / Unread header.");
    }

const indexHtml = path.join(dist, "index.html");
const widgetHtml = path.join(staging, "app", "widget.html");
fs.copyFileSync(indexHtml, widgetHtml);

function rewriteWidgetHtml(html, ver, css) {
  html = html.replace(/<link[^>]*rel=["']stylesheet["'][^>]*>\s*/gi, "");
  const inlineCss = css.replace(/<\/style/gi, "<\\/style");
  const assets = [
    `    <link rel="stylesheet" href="css/styles.css?v=${ver}">`,
    "    <style>",
    inlineCss.trimEnd(),
    "    </style>",
  ].join("\n");
  if (!/<\/head>/i.test(html)) {
    throw new Error("widget.html has no </head>; cannot inject CSS.");
  }
  html = html.replace(/<\/head>/i, `${assets}\n  </head>`);
  html = html.replace(/\ssrc="\.\/js\//g, ' src="js/');
  html = html.replace(/\ssrc="\/js\//g, ' src="js/');
  html = html.replace(/\shref="\.\/css\//g, ' href="css/');
  html = html.replace(/(src="js\/config\.js)(?:\?[^"]*)?(")/, `$1?v=${ver}$2`);
  html = html.replace(/(src="js\/widget\.js)(?:\?[^"]*)?(")/, `$1?v=${ver}$2`);
  if (!html.includes(`Carrier Responses v${ver}`)) {
    html = html.replace("<head>", `<head>\n    <!-- Carrier Responses v${ver} -->`);
  }
  return html;
}

let packedHtml = rewriteWidgetHtml(fs.readFileSync(widgetHtml, "utf8"), version, cssText);
if (!packedHtml.includes(`href="css/styles.css?v=${version}"`)) {
  throw new Error("widget.html must link css/styles.css with a relative href (Batch Pro style).");
}
if (/href="\.\/css\//.test(packedHtml) || /href="\/css\//.test(packedHtml) || /href="\/assets\//.test(packedHtml)) {
  throw new Error("widget.html still has an absolute or ./ CSS href that Zoho will not resolve.");
}
if (/rel="stylesheet"[^>]*crossorigin/.test(packedHtml)) {
  throw new Error("widget.html stylesheet link must not use crossorigin (Zoho may drop CORS CSS).");
}
if (!/<style[\s>]/.test(packedHtml) || !packedHtml.includes(".top-bar")) {
  throw new Error("widget.html must inline the inbox CSS as a <style> fallback.");
}
fs.writeFileSync(widgetHtml, packedHtml);

const secretNameHints = [".env", "CLIENT_SECRET", "REFRESH_TOKEN", "GRAPH_CLIENT_SECRET", "ZOHO_CLIENT_SECRET"];
const secretContent = /ZOHO_CLIENT_SECRET\s*=|ZOHO_REFRESH_TOKEN\s*=|GRAPH_CLIENT_SECRET\s*=|refresh_token\s*=\s*["']?1000\./i;
const packedSecretAssign = /window\.__CARRIER_GRAPH_CLIENT_SECRET__\s*=\s*"(?!")[^"]+"/;
const stagedFiles = [];
function walk(dir, prefix = "") {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const rel = prefix ? posixJoin(prefix, entry.name) : entry.name;
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) walk(full, rel);
    else stagedFiles.push({ rel, full });
  }
}
walk(staging);

const stagedRels = stagedFiles.map((file) => file.rel.replace(/\\/g, "/")).sort();
const missing = ALLOWED_FILES.filter((name) => !stagedRels.includes(name));
if (missing.length) {
  throw new Error(`Staging is missing required files: ${missing.join(", ")}`);
}
const extra = stagedRels.filter((rel) => !ALLOWED_FILES.includes(rel));
if (extra.length) {
  throw new Error(`Staging has extra files Zoho would reject: ${extra.join(", ")}`);
}

for (const file of stagedFiles) {
  const rel = file.rel.replace(/\\/g, "/");
  if (FORBIDDEN_NAME_RE.test(rel)) {
    throw new Error(`Refusing to package ${rel}`);
  }
  if (file.rel.split(/[/\\]/).some((part) => secretNameHints.includes(part))) {
    throw new Error(`Refusing to package secret file: ${file.rel}`);
  }
  const text = fs.readFileSync(file.full, "utf8");
  if (packedSecretAssign.test(text)) {
    throw new Error(`Packed ${rel} must not contain a Graph client secret.`);
  }
  if (secretContent.test(text)) {
    throw new Error(`Refusing to package secret content in ${file.rel}`);
  }
  if (rel === "plugin-manifest.json") {
    const packedManifest = JSON.parse(text);
    if (Object.prototype.hasOwnProperty.call(packedManifest, "connectors")) {
      throw new Error("Packed plugin-manifest.json must not include connectors[].");
    }
    const widget = packedManifest.modules?.widgets?.[0];
    if (!widget || widget.url !== "/app/widget.html") {
      throw new Error("Packed plugin-manifest.json url must be /app/widget.html");
    }
    if (widget.name !== "Carrier Responses") {
      throw new Error("Packed plugin-manifest.json widget name must be Carrier Responses");
    }
    const recordWidget = packedManifest.modules?.widgets?.find((item) => item.location === "crm.record.now");
    const relatedWidget = packedManifest.modules?.widgets?.find((item) => item.location === "related_list");
    if (RELATED) {
      if (packedManifest.modules?.widgets?.length !== 1 || relatedWidget?.url !== "/app/widget.html") {
        throw new Error("Related-list zip must contain only a related_list widget at /app/widget.html.");
      }
    } else {
      if (relatedWidget) {
        throw new Error("Main zip must not include related_list. Use the related-list zip.");
      }
      if (!recordWidget || recordWidget.url !== "/app/widget.html") {
        throw new Error("Packed plugin-manifest.json must include a crm.record.now widget so a Deal can open Carrier Responses.");
      }
    }
    const imgSrc = packedManifest.cspDomains?.["img-src"] || [];
    if (!imgSrc.includes("data:") || !imgSrc.includes("https:")) {
      throw new Error("Packed plugin-manifest.json must allow data: and https: in img-src.");
    }
    const connectSrc = packedManifest.cspDomains?.["connect-src"] || [];
    if (!connectSrc.includes("https://login.microsoftonline.com") || !connectSrc.includes("https://graph.microsoft.com")) {
      throw new Error("Packed plugin-manifest.json must allow login.microsoftonline.com and graph.microsoft.com in connect-src.");
    }
    if (!connectSrc.includes("https://accounts.zoho.com")) {
      throw new Error("Packed plugin-manifest.json must allow accounts.zoho.com in connect-src for Zoho OAuth.");
    }
    const listed = packedManifest.whiteListedDomains || [];
    if (!listed.includes("https://accounts.zoho.com")) {
      throw new Error("Packed plugin-manifest.json must whitelist accounts.zoho.com for Zoho OAuth.");
    }
    if (!connectSrc.includes("https://zoho-helper.condata.com")) {
      throw new Error("Packed plugin-manifest.json must allow zoho-helper.condata.com in connect-src for zoho-helper.");
    }
    if (!connectSrc.includes("https://prod-zoho-data-backend.azurewebsites.net")) {
      throw new Error("Packed plugin-manifest.json must allow prod-zoho-data-backend.azurewebsites.net in connect-src for ZDB claims.");
    }
    if (!connectSrc.some((host) => /blob\.core\.windows\.net/i.test(String(host)))) {
      throw new Error("Packed plugin-manifest.json must allow Azure Blob (*.blob.core.windows.net) in connect-src.");
    }
    if (RELATED) {
      const frameSrc = packedManifest.cspDomains?.["frame-src"] || [];
      if (frameSrc.includes("https://workdrive.zoho.com")) {
        throw new Error("Related-list plugin-manifest.json must not embed the WorkDrive file viewer.");
      }
    }
  }
  if (rel === "app/js/config.js") {
    if (/window\.__CARRIER_GRAPH_FUNCTION__\s*=\s*"carrier_graph_proxy"/.test(text)) {
      throw new Error("Packed app/js/config.js must not require a CRM function.");
    }
    if (!/window\.__CARRIER_ZOHO_CONNECTION__\s*=\s*"zdbconnection"/.test(text)) {
      throw new Error("Packed app/js/config.js must use zdbconnection for Zoho CRM.");
    }
    if (!/window\.__CARRIER_ZOHO_WORKDRIVE_CONNECTION__\s*=\s*"zworkdrive"/.test(text)) {
      throw new Error("Packed app/js/config.js must use zworkdrive for WorkDrive downloads.");
    }
    const graphConn = text.match(/window\.__CARRIER_GRAPH_CONNECTION__\s*=\s*"([^"]*)"/);
    if (graphConn && graphConn[1] === "zdbconnection") {
      throw new Error("Packed app/js/config.js still points Graph at zdbconnection.");
    }
    if (/window\.__CARRIER_GRAPH_CONNECTION__\s*=\s*"msgraph"/.test(text)) {
      throw new Error("Packed app/js/config.js must not require connection msgraph.");
    }
    if (/window\.__CARRIER_API_BASE__\s*=\s*"https:\/\//.test(text)) {
      throw new Error("Packed app/js/config.js must not bake an Express or tunnel URL.");
    }
    if (/trycloudflare|127\.0\.0\.1:3001/.test(text)) {
      throw new Error("Packed app/js/config.js must not mention a PC tunnel or localhost API.");
    }
    if (RELATED && !/window\.__CARRIER_WIDGET_MODE__\s*=\s*"related_list"/.test(text)) {
      throw new Error("Related-list config.js must set __CARRIER_WIDGET_MODE__ to related_list.");
    }
    if (!RELATED && /window\.__CARRIER_WIDGET_MODE__\s*=\s*"related_list"/.test(text)) {
      throw new Error("Main zip must not bake related_list widget mode.");
    }
  }
  if (rel === "plugin-manifest.json") {
    if (/trycloudflare|127\.0\.0\.1:3001/.test(text)) {
      throw new Error("Packed plugin-manifest.json must not whitelist a PC tunnel or localhost API.");
    }
  }
  if (rel === "app/js/widget.js") {
    if (/carrier_graph_proxy/.test(text) || /Carrier_Graph_Proxy/.test(text)) {
      throw new Error("Packed widget.js must not mention a CRM function.");
    }
    if (
      (/actions\/execute/.test(text) || /crm\/v\d+\/functions/.test(text)) &&
      !/getappconfigvariable|getclaimpdffiles/.test(text)
    ) {
      throw new Error("Packed widget.js must not call a CRM function execute URL except getappconfigvariable and getclaimpdffiles.");
    }
    if (!RELATED && !/getappconfigvariable/.test(text)) {
      throw new Error("Packed widget.js must load Zoho_token_parameters from getappconfigvariable.");
    }
    if (!RELATED && /carrier_deal_update/.test(text)) {
      throw new Error("Packed widget.js must not call carrier_deal_update. Deal updates use a Zoho bearer token.");
    }
    if (!RELATED && /\.FUNCTIONS/.test(text) && !/getappconfigvariable|getclaimpdffiles/.test(text)) {
      throw new Error("Packed widget.js may only FUNCTIONS.execute getappconfigvariable and getclaimpdffiles.");
    }
    if (!RELATED && (!/oauth\/v2\/token/.test(text) || !/Zoho-oauthtoken/.test(text) || !/refresh_token/.test(text))) {
      throw new Error("Packed widget.js must generate a Zoho bearer token then PUT Deals with Zoho-oauthtoken.");
    }
    if (!RELATED && !/Zoho HTTP\.post token/.test(text)) {
      throw new Error("Packed widget.js must mint the Zoho bearer with HTTP.post params.");
    }
    if (!RELATED && (!/ZOHO_CLIENT_ID/.test(text) || !/ZOHO_CLIENT_SECRET/.test(text) || !/ZOHO_REFRESH_TOKEN/.test(text))) {
      throw new Error("Packed widget.js must load Zoho OAuth from ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, and ZOHO_REFRESH_TOKEN.");
    }
    if (!/getOrgVariable/.test(text) || !/login\.microsoftonline\.com/.test(text) || !/graph\.microsoft\.com/.test(text)) {
      throw new Error("Packed widget.js must load mail via getOrgVariable, Azure token, and Graph.");
    }
    if (!/zdbconnection/.test(text)) {
      throw new Error("Packed widget.js must use zdbconnection for token/Graph when browser fetch is blocked.");
    }
    if (!/zworkdrive/.test(text)) {
      throw new Error("Packed widget.js must use zworkdrive for WorkDrive claim PDF downloads.");
    }
    if (/oauth2\/v2\.0\/token\?/.test(text)) {
      throw new Error("Packed widget.js must POST the Azure token URL with no query string.");
    }
    if (!/param_type/.test(text)) {
      throw new Error("Packed widget.js must send Azure token fields with param_type 1 (form body).");
    }
    if (!/application\/x-www-form-urlencoded/.test(text)) {
      throw new Error("Packed widget.js must send Azure token as application/x-www-form-urlencoded.");
    }
    if (!/Bearer/.test(text) || !/two dots/.test(text)) {
      throw new Error("Packed widget.js must send a Microsoft JWT (two dots) as the Graph Bearer token.");
    }
    if (!/Allow login\.microsoftonline\.com/.test(text) || !/graph\.microsoft\.com/.test(text)) {
      throw new Error("Packed widget.js must tell the user to allow Microsoft hosts on zdbconnection.");
    }
    if (/CONNECTION\.invoke\(\s*["']msgraph["']/.test(text)) {
      throw new Error("Packed widget.js must not invoke connection msgraph.");
    }
    if (/Paste Downloads\/graph_proxy\.dg/.test(text) || /create a second function/.test(text) || /API name is exactly/.test(text)) {
      throw new Error("Packed widget.js must not tell the user to create or paste a CRM function.");
    }
    if (!/Widget build/.test(text)) {
      throw new Error("Packed widget.js must show Widget build in the inbox error/empty header.");
    }
    if (!/app-version/.test(text) || !/pane-version/.test(text)) {
      throw new Error("Packed widget.js must show a visible product version in the top bar and next to Inbox.");
    }
    if (!text.includes(version)) {
      throw new Error(`Packed widget.js must include product version ${version}.`);
    }
    if (!RELATED && (!/Reply All/.test(text) || !/createReplyAll/.test(text))) {
      throw new Error("Main widget.js must include Reply All for response emails.");
    }
    if (!RELATED && (!/Edit Reply All recipients/.test(text) || !/Add recipients/.test(text) || !/Edit signature/.test(text))) {
      throw new Error("Main widget.js must allow editing Reply All recipients and the signature.");
    }
    if (RELATED) {
      if (!/Reply All/.test(text) || !/createReplyAll/.test(text)) {
        throw new Error("Related-list widget.js must include Reply All for response emails.");
      }
      if (!/www\.condata\.com/.test(text) || !/e34b3b/.test(text) || !/files-accl\.zohoexternal\.com/.test(text)) {
        throw new Error("Related-list widget.js must append the Condata CRM user signature HTML.");
      }
      if (!/Add attachment/.test(text) || !/fileAttachment/.test(text)) {
        throw new Error("Related-list widget.js must attach files on Reply All.");
      }
      if (!/Create new email and attach/.test(text) || !/message\/rfc822/.test(text)) {
        throw new Error("Related-list widget.js must create a new email with selected .eml attachments.");
      }
      if (!/Unique recipients from attached emails/.test(text)) {
        throw new Error("Related-list widget.js must prepopulate unique recipients from attached emails.");
      }
      if (!/full thread/.test(text) || !/Previous messages below/.test(text)) {
        throw new Error("Related-list widget.js must attach one full-thread .eml per selection.");
      }
      if (!/Claim Number:/.test(text)) {
        throw new Error("Related-list widget.js must stamp the claim number so refresh can pull the sent email.");
      }
      if (!/Loading emails as attachments\.\.\./.test(text)) {
        throw new Error("Related-list widget.js must show Loading emails as attachments...");
      }
      if (!/Follow_Up_Date/.test(text)) {
        throw new Error("Related-list widget.js must update Deals Follow_Up_Date after send.");
      }
      if (!/keep only this claim/.test(text)) {
        throw new Error("Related-list widget.js must keep emails for this claim number only.");
      }
      if (!/related-list-app/.test(text) || !/This Deal has no claim number/.test(text)) {
        throw new Error("Related-list widget.js must stay on the Deal and report a missing claim number.");
      }
      if (!/outlook-inbox/.test(text) || !/Select an item to read/.test(text)) {
        throw new Error("Related-list widget.js must use the Outlook inbox layout.");
      }
      if (!/Zoho page scroll only/.test(text) || !/Related list resize failed/.test(text) || !/900/.test(text)) {
        throw new Error("Related-list widget.js must size the app iframe to 900px and keep the thread list locked.");
      }
      if (!/attachments after email paint/.test(text)) {
        throw new Error("Related-list widget.js must load the letter first and attachments after.");
      }
      if (!/Showing email threads for claim/.test(text)) {
        throw new Error("Related-list widget.js must show email threads for the Deal claim.");
      }
      if (!/Claim Emails related list/.test(text) || !/claim Thread ID list all threads outbound without responses/.test(text)) {
        throw new Error("Related-list widget.js must show every Claim Emails thread, including outbound without replies.");
      }
      if (!/Claim_Emails/.test(text) || !/crm-thread:/.test(text)) {
        throw new Error("Related-list widget.js must show Claim Emails rows when Graph no longer has the message.");
      }
      if (!/No email threads for this claim/.test(text)) {
        throw new Error("Related-list widget.js must load threads from the Deal claim, not the hidden search box.");
      }
      if (!/related list first folder/.test(text) || !/keep only this claim/.test(text)) {
        throw new Error("Related-list widget.js must paint claim threads as soon as the first Graph folder returns.");
      }
      if (!/include archived as well/.test(text) || !/include archived conversation/.test(text)) {
        throw new Error("Related-list widget.js must show archived correspondence in the list and the open thread.");
      }
      if (!/include crm inbound delivered eml/.test(text)) {
        throw new Error("Related-list widget.js must keep CRM inbound delivered .eml replies in the thread.");
      }
      if (!/show real emails from workdrive eml body/.test(text) || !/workdrive\/api\/v1\/download/.test(text)) {
        throw new Error("Related-list widget.js must render WorkDrive .eml bodies in the thread.");
      }
      if (!/Range:\s*`?bytes=0-/.test(text) && !/bytes=0-/.test(text)) {
        throw new Error("Related-list widget.js must download only the letter head of the WorkDrive .eml.");
      }
      if (/workdrive-frame/.test(text) || /workdriveEmbedUrl/.test(text)) {
        throw new Error("Related-list widget.js must not embed the WorkDrive file viewer.");
      }
      if (!/carrier email results/i.test(text)) {
        throw new Error("Related-list widget.js must hide Carrier Email Results rows.");
      }
      if (
        !/\\s\*,\\s\*10/.test(text) &&
        !text.includes("10\\\\d{5,6}(?:\\\\s*,\\\\s*10")
      ) {
        throw new Error("Related-list widget.js must read comma-separated claim lists from the original email.");
      }
      if (!/filesById/.test(text) || !/"attachments"/.test(text)) {
        throw new Error("Related-list widget.js must show Graph file attachments on each thread bubble.");
      }
    } else if (!/Showing email threads for claim/.test(text) || !/WebTab29/.test(text)) {
      throw new Error("Packed widget.js must open WebTab29 from a Deal claim link and show those email threads.");
    }
    if (/WebTab28/.test(text) || /widgetparams/.test(text)) {
      throw new Error("Packed widget.js must open WebTab29 only and must not use ?widgetparams=.");
    }
    if (/WebTab29\?claim=/.test(text) || /tab\/\$\{[^}]+\}\?claim=/.test(text)) {
      throw new Error("Packed widget.js must not use ?claim= on WebTab29 (Zoho Invalid URL).");
    }
    if (!/#claim=/.test(text)) {
      throw new Error("Packed widget.js must open WebTab29 with #claim= so CRM accepts the Deal link.");
    }
    if (!/10\\d\{5,6\}/.test(text) && !/10\d{5,6}/.test(text)) {
      throw new Error("Packed widget.js must accept 7- and 8-digit claim numbers such as 10132120.");
    }
    if (!/\\bcase\(\?:/.test(text)) {
      throw new Error("Packed widget.js must not treat Case # numbers as related claims.");
    }
    if (!/carrier\\s\+claim\\s\+numbers\?/.test(text) && !/carrier\s+claim\s+numbers?/.test(text)) {
      throw new Error("Packed widget.js must not treat Carrier Claim Number values as related claims.");
    }
    if (
      !RELATED &&
      !/Could not update this Deal with the Zoho bearer token/.test(text) &&
      !/Use credentials of login user/.test(text) &&
      !/update must run as zohoadmin/.test(text) &&
      !/You do not have permission to update this claim/.test(text)
    ) {
      throw new Error("Packed widget.js must show a short CRM permission error.");
    }
    if (!RELATED && (!/carrierResponses_webTabClaim/.test(text) || !/_blank/.test(text))) {
      throw new Error("Packed widget.js must open WebTab29 in a new tab from the Deal button.");
    }
    if (/\?api=/.test(text)) {
      throw new Error("Packed widget.js must not tell the user to open the widget with ?api=.");
    }
    if (/trycloudflare|127\.0\.0\.1:3001/.test(text)) {
      throw new Error("Packed widget.js must not depend on a PC tunnel or localhost API.");
    }
    if (!/top-bar/.test(text) || !/user-filter/.test(text)) {
      throw new Error("Packed widget.js must render the User dropdown in a top bar.");
    }
    if (!/All Users/.test(text)) {
      throw new Error("Packed widget.js must include All Users as the default User option.");
    }
    if (!/Search users/.test(text) || !/user-combobox-search/.test(text)) {
      throw new Error("Packed widget.js must include a searchable User dropdown.");
    }
    if (!/No inbound messages for this recipient/.test(text)) {
      throw new Error("Packed widget.js must show the empty recipient inbox message.");
    }
    if (!/Searched original Reply-To/.test(text) || !/status-debug/.test(text)) {
      throw new Error("Packed widget.js must show which original Reply-To emails were searched in the empty inbox state.");
    }
    if (!/original outbound Reply-To/.test(text)) {
      throw new Error("Packed widget.js must filter mail by original outbound Reply-To.");
    }
    if (!/mailFolders\/sentitems/.test(text)) {
      throw new Error("Packed widget.js must load Sent Items for Reply-To matching.");
    }
    if (/receivedDateTime ge/.test(text) || /sentDateTime ge/.test(text) || /last 7 days/.test(text)) {
      throw new Error("Packed widget.js must not use a last-7-days date window.");
    }
    if (!/@odata.nextLink/.test(text)) {
      throw new Error("Packed widget.js must paginate Graph @odata.nextLink.");
    }
    if (!/list \$top=/.test(text)) {
      throw new Error("Packed widget.js must log list $top= from the UI page size.");
    }
    if (!/isRead eq false/.test(text)) {
      throw new Error("Packed widget.js must request unread with $filter=isRead eq false when Graph allows.");
    }
    if (/up to 2000 messages/.test(text) || /LIST_MAX_ITEMS/.test(text) || /maxItems:\s*2000/.test(text)) {
      throw new Error("Packed widget.js must not prefetch 2000 list messages.");
    }
    if (!/list-pager/.test(text) || !/Messages per page/.test(text) || !/carrierResponses_pageSize/.test(text)) {
      throw new Error("Packed widget.js must include a list pager with a persisted page-size dropdown.");
    }
    if (!/\b10\b/.test(text) || !/\b20\b/.test(text) || !/\b50\b/.test(text)) {
      throw new Error("Packed widget.js must offer page sizes 10, 20, and 50.");
    }
    if (!/\$search/.test(text)) {
      throw new Error("Packed widget.js must keep $search for Thread ID backfill.");
    }
    if (!/Sent Items Reply-To list/.test(text) || !/timed out after 8s/.test(text)) {
      throw new Error("Packed widget.js must timeout Sent Items Reply-To list after 8s.");
    }
    if (!/list \+ client replyTo/.test(text) || !/inbox Thread ID \$search/.test(text)) {
      throw new Error("Packed widget.js must list Sent Items and client-filter Reply-To, then fall back to inbox Thread ID $search.");
    }
    if (!/inbox conversation filter without \$orderby/.test(text) || !/InefficientFilter/.test(text)) {
      throw new Error("Packed widget.js must retry conversationId $filter without $orderby after InefficientFilter.");
    }
    if (!/ \$select=/.test(text) || !/\(no body\/uniqueBody\)/.test(text)) {
      throw new Error("Packed widget.js must log lean list $select and omit body/uniqueBody on list queries.");
    }
    if (/SENT_INDEX_MAX_ITEMS=1000|maxItems:\s*1000/.test(text) || /up to 10 pages \/ 1000/.test(text)) {
      throw new Error("Packed widget.js must not scan 1000 Sent Items before the first inbox page.");
    }
    if (!/sent Reply-To index cache/.test(text)) {
      throw new Error("Packed widget.js must cache the Sent Items Reply-To index per user.");
    }
    if (text.includes("unresolvedConvIds") || /do not open every inbox thread/.test(text) === false) {
      throw new Error("Packed widget.js must not open every inbox thread to find originals.");
    }
    if (!/not All Users page/.test(text) || !/list \+ client replyTo/.test(text)) {
      throw new Error("Packed widget.js must fetch a selected-user page separately from All Users via list + client replyTo.");
    }
    if (/participants:/.test(text) && /proxyAddresses/.test(text) && /otherMails/.test(text)) {
      throw new Error("Packed widget.js must not use From/To/CC/BCC/alias broadening as the user filter.");
    }
    if (!/user-combobox-locked/.test(text) || !/Carrier Management users can change User/.test(text)) {
      throw new Error("Packed widget.js must keep the User dropdown unlocked for Carrier Management users.");
    }
    if (!/Carrier Management Manager/.test(text) || !/Carrier Management Analyst/.test(text)) {
      throw new Error("Packed widget.js must filter CRM users by Carrier Management Manager and Analyst roles.");
    }
    if (!/No eligible users/.test(text)) {
      throw new Error("Packed widget.js must show a no eligible users note when the role filter is empty.");
    }
    if (!/cid:/.test(text) || !/contentId/.test(text) || !/;base64,/.test(text)) {
      throw new Error("Packed widget.js must rewrite cid: inline images from Graph attachment contentBytes.");
    }
    if (!/data:image\/svg\+xml/.test(text) || !/data-cr-placeholder/.test(text) || !/font-size:0/.test(text)) {
      throw new Error("Packed widget.js must replace unresolved images with an SVG placeholder.");
    }
    if (!/reading-loading/.test(text)) {
      throw new Error("Packed widget.js must show a reading-pane spinner until the conversation is ready.");
    }
    if (/API override/i.test(text)) {
      throw new Error("Packed widget.js must not show the API override field.");
    }
    if (/Store Organization Variable named graph/i.test(text)) {
      throw new Error("Packed widget.js must not tell the user to create org variable graph.");
    }
    if (!/hung \/ no response after 20s/.test(text)) {
      throw new Error("Packed widget.js must timeout Graph hops after 20s.");
    }
    if (!/Thread ID/.test(text) || !/sentitems/.test(text)) {
      throw new Error("Packed widget.js must load Sent Items and match Thread ID for the original outbound.");
    }
    if (!/\/api\/messages\//.test(text) || !/\/conversation/.test(text) || !/\/claims/.test(text)) {
      throw new Error("Packed widget.js must call /api/messages/:id/conversation and /api/messages/:id/claims on open.");
    }
    if (!/searchRecord/.test(text) || !/Deals\/search/.test(text) || !/zdbconnection/.test(text)) {
      throw new Error("Packed widget.js must search Deals via ZOHO.CRM.API.searchRecord first, then zdbconnection.");
    }
    if (!/Deal_Name:equals/.test(text) || !/Deal_Name:starts_with/.test(text) || !/Claim_Number:equals/.test(text)) {
      throw new Error("Packed widget.js must search Deals by Deal_Name and Claim_Number.");
    }
    if (!/searchword/.test(text) || !/select id, Deal_Name, AI_Status_suggestion from Deals/.test(text)) {
      throw new Error("Packed widget.js must fall back to CRM searchword chips and COQL Deal lookup including AI_Status_suggestion.");
    }
    if (!/AI_Status_suggestion/.test(text) || !/getRecord/.test(text)) {
      throw new Error("Packed widget.js must read Deals field AI_Status_suggestion via search records or getRecord / Deals/{id}.");
    }
    if (!/AI suggested status/.test(text) || !/letter-head/.test(text)) {
      throw new Error("Packed widget.js must render AI suggested status on the open email letter-head.");
    }
    if (!/"Enter"/.test(text) && !/'Enter'/.test(text)) {
      throw new Error("Packed widget.js must commit the User search on Enter or type-ahead pick.");
    }
    if (!/noopener/.test(text)) {
      throw new Error("Packed widget.js claim links must use rel=noopener.");
    }
    if (!/Open the Bulk Updater/.test(text) || !/bulk-updater-btn/.test(text)) {
      throw new Error("Packed widget.js must render Open the Bulk Updater on the related claims bar.");
    }
    if (!/"Actions"/.test(text) && !/'Actions'/.test(text) || !/actions-btn/.test(text) || !/actions-menu/.test(text)) {
      throw new Error("Packed widget.js must render an Actions menu for Claim Confidence, Change Claim(s) Stage, and Bulk Updater.");
    }
    if (!/Change Claim\(s\) Stage/.test(text) || !/change-stage-btn/.test(text) || !/stage-modal/.test(text)) {
      throw new Error("Packed widget.js must render Change Claim(s) Stage next to the Bulk Updater and open a modal.");
    }
    if (!/each claim separately/.test(text) || !/stage-claim-row/.test(text) || !/stage-claim-table/.test(text)) {
      throw new Error("Packed widget.js must show Change Claim(s) Stage as a table with one row per claim.");
    }
    if (/More fields for claim/.test(text) || /stage-claim-extra-for/.test(text)) {
      throw new Error("Change Claim(s) Stage extra fields must not show More fields for claim or ↳ for labels.");
    }
    if (!/stage-claim-extra-claim/.test(text) || !/stage-claim-extra-box/.test(text) || !/stage-edit-panel/.test(text)) {
      throw new Error("Change Claim(s) Stage extra fields must open in the right-hand panel, not a second table row.");
    }
    if (!/stage-edit-panel/.test(text) || !/Edit extra fields/.test(text)) {
      throw new Error("Change Claim(s) Stage must open a right-hand panel when extra fields are edited.");
    }
    if (!/Loading current claim stages/.test(text) || !/stage-confidence-value/.test(text) || !/Confidence %/.test(text)) {
      throw new Error("Change Claim(s) Stage must load current Claim_Stage, situational status, and Confidence %.");
    }
    if (!/prod-zoho-data-backend.azurewebsites.net/.test(text) || !/\/api\/cpas\/claims\//.test(text) || !/claim_number__in/.test(text) || !/claim_stage/.test(text)) {
      throw new Error("Packed widget.js must pull Claim_Stage and related fields from ZDB /api/cpas/claims/.");
    }
    if (!/ZDB credentials not found/.test(text)) {
      throw new Error("Packed widget.js must authenticate to ZDB with CRM org variables email and password.");
    }
    if (!/"Cancelled"/.test(text) || !/"Closed"/.test(text) || !/"Voided"/.test(text)) {
      throw new Error("Change Claim(s) Stage must keep CRM Claim_Stage values including Cancelled, Closed, and Voided.");
    }
    if (!/stage-claim-number/.test(text) || !/stage-confidence-value/.test(text) || !/No claim stage changes to save/.test(text)) {
      throw new Error("Change Claim(s) Stage must show read-only Confidence % and highlight edited rows.");
    }
    if (!/Claim Confidence/.test(text) || !/Add Custom Note/.test(text) || !/Specify Expected Closure Month/.test(text)) {
      throw new Error("Packed widget.js must open Claim Confidence with mandatory Confidence % and Expected Closure Month.");
    }
    if (!/-None-/.test(text) || !/"95%"/.test(text) || !/"75%"/.test(text) || !/"50%"/.test(text) || !/"25%"/.test(text)) {
      throw new Error("Packed widget.js must offer Confidence % picklist values matching CRM (-None-, 95%, 75%, 50%, 25%).");
    }
    if (!/Specify Confidence %/.test(text)) {
      throw new Error("Packed widget.js must require Confidence % when Approved and Confidence level is Yes.");
    }
    if (!/Claim_Stage/.test(text) || !/new_situational_status/.test(text) || !/new_situational_status_code/.test(text)) {
      throw new Error("Packed widget.js must update Deal Claim_Stage and situational status fields.");
    }
    if (!/CPAS_Users/.test(text) || !/uts_pid/.test(text) || !/Owner:equals:/.test(text)) {
      throw new Error("Packed widget.js must look up CPAS_Users by Owner and write uts_pid and Updated_By.");
    }
    if (!/claim_situational_status_code/.test(text) || !/claim_situational_status_code_definition/.test(text) || !/in_suspense/.test(text)) {
      throw new Error("Packed widget.js must write StageMapping claim_situational_status_code and in_suspense fields.");
    }
    if (!/suspense_process_type/.test(text) || !/suspense_party_responder/.test(text) || !/new_suspense_party_responder/.test(text)) {
      throw new Error("Packed widget.js must write StageMapping suspense process and party responder fields.");
    }
    if (!/Unsent:Carrier Out of Business/.test(text) || !/Approved:Lockbox/.test(text) || !/Pending Close:30-days Out/.test(text) || !/Voided:/.test(text)) {
      throw new Error("Packed widget.js must include Creator StageMapping keys (Unsent through Voided).");
    }
    if (!/insertRecord/.test(text) || !/Bulk Update Note/.test(text)) {
      throw new Error("Packed widget.js must insert Notes after a Deal stage update.");
    }
    if (!RELATED && (!/zoho bearer/.test(text) || !/Zoho-oauthtoken/.test(text))) {
      throw new Error("Packed widget.js must update Deals with a Zoho bearer token.");
    }
    if (!RELATED && !/records\?\\s\+updated/.test(text)) {
      throw new Error("Packed widget.js must treat Zoho 'record updated' as a successful Deal write.");
    }
    if (/signed-in user HTTP\.put/.test(text)) {
      throw new Error("Packed widget.js must not update Deals as the signed-in user.");
    }
    if (!RELATED && !/userAccess/.test(text) && !/user_access/.test(text)) {
      throw new Error("Packed widget.js must request zdbconnection owner credentials for Deal updates.");
    }
    if (!RELATED && /Deals\/actions\//.test(text)) {
      throw new Error("Packed widget.js must not call Deals/actions lock URLs.");
    }
    if (!/\$se_module/.test(text) || !/se_module/.test(text) || !/Note_Title/.test(text) || !/Note_Content/.test(text) || !/Parent_Id/.test(text)) {
      throw new Error("Packed widget.js must insert Notes with Parent_Id, se_module/$se_module, Note_Title, and Note_Content.");
    }
    const sendEmailClaimPdfRead = /send-email-compose/.test(text) && /Send Email/.test(text);
    if (/Add Attachment/.test(text) || (/Claim_Files_X_Claims/.test(text) && !sendEmailClaimPdfRead)) {
      throw new Error("Change Claim(s) Stage must not include file attaching or Claim_Files upload.");
    }
    if (/Azure blob fetch PUT/.test(text) || /Do not PUT Azure Blob through zdbconnection/.test(text)) {
      throw new Error("Packed widget.js must not use browser fetch as the Azure PUT success path.");
    }
    if (/CORS on the storage account/.test(text)) {
      throw new Error("Packed widget.js must not tell the user that blob CORS is the only Azure PUT fix.");
    }
    if (/json-data-uri/.test(text) || /data:application\/pdf;base64/.test(text)) {
      throw new Error("Packed widget.js must not send data: URIs to Azure Blob.");
    }
    if (/browser FormData/.test(text)) {
      throw new Error("Packed widget.js must not use browser FormData to zoho-helper for Azure upload.");
    }
    if (/fetch\(["']https:\/\/zoho-helper\.condata\.com\/api\/v1\/upload-to-azure/.test(text)) {
      throw new Error("Packed widget.js must not browser-fetch upload-to-azure.");
    }
    if (/fileBase64,\s*contentType,\s*path/.test(text) || /file_path: destPath/.test(text)) {
      throw new Error("Packed widget.js must not send fileBase64/path as Azure upload fields.");
    }
    if (/JSON\.stringify\(\s*\{\s*fileBase64\s*:/.test(text)) {
      throw new Error("Packed widget.js must not send fileBase64 as the Azure upload field.");
    }
    if (!/HELPER_TIMEOUT_MS/.test(text) && !/4000/.test(text)) {
      throw new Error("Packed widget.js must timeout zoho-helper payment-queue checks at 4s.");
    }
    if (!/zoho-helper skipped \(timeout, CORS, or network\)/.test(text)) {
      throw new Error("Packed widget.js must skip zoho-helper payment-queue on timeout or CORS instead of hanging Saving.");
    }
    if (!/already failed this submit/.test(text)) {
      throw new Error("Packed widget.js must skip remaining zoho-helper queue calls after the first helper failure.");
    }
    if (!/beginStageSubmitSession/.test(text) && !/helperFailed/.test(text)) {
      throw new Error("Packed widget.js must reset helper skip flags per Change Claim(s) Stage submit.");
    }
    if (/Claim_Files metadata only/.test(text) || /512 \* 1024/.test(text) || /LARGE_CLAIM_FILE_BYTES/.test(text)) {
      throw new Error("Packed widget.js must not skip normal correspondence files as metadata-only Claim_Files.");
    }
    if (!/Claims have been successfully updated/.test(text)) {
      throw new Error("Packed widget.js must show Claims have been successfully updated.");
    }
    if (/successfuly/.test(text)) {
      throw new Error("Packed widget.js must not misspell successfully.");
    }
    if (/Submit continues in staging/.test(text) || /Claim_Files Azure upload is not wired/.test(text) || /attachFile is not available in this session/.test(text)) {
      throw new Error("Packed widget.js must not show staging CORS/attachFile warning spam.");
    }
    if (/[?&]sig=[A-Za-z0-9%+/=]{10,}/.test(text) && /sv=\d{4}-\d{2}-\d{2}/.test(text)) {
      throw new Error("Packed widget.js must not contain an Azure SAS token.");
    }
    if (!/creatorapp\.zoho\.com\/zohoadmin_condata\/stage-bulk-updater\/#Form:Updater_Form\?Claims=/.test(text)) {
      throw new Error("Packed widget.js must open the Creator Bulk Updater form with comma-separated Claims.");
    }
    if (!/noopener noreferrer/.test(text)) {
      throw new Error("Packed widget.js Bulk Updater link must use rel=noopener noreferrer.");
    }
    if (!/crm\/v[23]\/users/.test(text) || !/ActiveUsers/.test(text) || !/\$fields/.test(text)) {
      throw new Error("Packed widget.js must fetch Zoho CRM ActiveUsers via zdbconnection and request role in $fields.");
    }
    if (!/Potentials/.test(text) || !/5540654000130215213/.test(text)) {
      throw new Error("Packed widget.js must link claims to the Zoho Deal canvas URL.");
    }
    if (/graph\.microsoft\.com[^"'`\s]*Deals\/search/.test(text)) {
      throw new Error("Packed widget.js must not use Microsoft Graph for Deals search.");
    }
    if (!/"Reply-To"/.test(text) && !/'Reply-To'/.test(text)) {
      throw new Error("Packed widget.js must render a Reply-To row on thread message cards.");
    }
    if (!/—/.test(text)) {
      throw new Error("Packed widget.js must show an em dash when Reply-To is empty.");
    }
    if (!/Mark as unread/.test(text) || !/context-menu/.test(text)) {
      throw new Error("Packed widget.js must offer right-click Mark as unread.");
    }
    if (!/Select all on this page/.test(text) || !/list-select-bar/.test(text) || !/row-check/.test(text)) {
      throw new Error("Packed widget.js must include page multi-select checkboxes.");
    }
    if (!/shiftKey/.test(text) || !/metaKey/.test(text) || !/ctrlKey/.test(text)) {
      throw new Error("Packed widget.js must support Ctrl/Cmd and Shift multi-select.");
    }
    if (!/ emails\?/.test(text) || !/ to Inbox/.test(text) || !/Archive /.test(text) || !/Move /.test(text)) {
      throw new Error("Packed widget.js must right-click bulk archive Inbox mail and move Archived mail to Inbox.");
    }
    if (!/Moving /.test(text) || !/ failed\./.test(text)) {
      throw new Error("Packed widget.js must show bulk move progress and surface failures.");
    }
    if (!/Archive this email/.test(text) || !/archive-btn/.test(text)) {
      throw new Error("Packed widget.js must offer a confirm-to-archive control on each inbox row.");
    }
    if (!/cannot be archived from Outlook/.test(text)) {
      throw new Error("Packed widget.js must archive read and unread Inbox mail for every user.");
    }
    if (!/mark opened email read failed/.test(text)) {
      throw new Error("Packed widget.js must mark an email read when it is opened.");
    }
    if (!/Move this email back to Inbox/.test(text) || !/unarchive-btn/.test(text)) {
      throw new Error("Packed widget.js must offer a confirm-to-unarchive control on archived rows.");
    }
    if (!/\/move/.test(text) || !/destinationId/.test(text)) {
      throw new Error("Packed widget.js must Graph-move archived mail with destinationId archive.");
    }
    if (!/"inbox"/.test(text) && !/'inbox'/.test(text)) {
      throw new Error("Packed widget.js must Graph-move restored mail with destinationId inbox.");
    }
    if (!/folder-switch/.test(text) || !/Archived/.test(text)) {
      throw new Error("Packed widget.js must offer an Inbox | Archived folder switch.");
    }
    if (/last 7 days/.test(text) || /\|7d/.test(text)) {
      throw new Error("Packed widget.js must not mention a last-7-days mail window.");
    }
    if (!/LIST_FETCH_SUPERSEDED/.test(text) || !/List fetch superseded/.test(text)) {
      throw new Error("Packed widget.js must cancel superseded list fetches when the folder changes.");
    }
    if (!/mailFolders\/archive/.test(text)) {
      throw new Error("Packed widget.js must load Graph mailFolders/archive/messages.");
    }
    if (!/spinner/.test(text) || !/list-loading/.test(text)) {
      throw new Error("Packed widget.js must show a loading spinner while the inbox list fetches.");
    }
  }
}

function writeZip(zipPath) {
  if (fs.existsSync(zipPath)) fs.unlinkSync(zipPath);
  fs.mkdirSync(path.dirname(zipPath), { recursive: true });
  const py = [
    "import json, os, sys, zipfile",
    "from datetime import datetime",
    "spec = json.loads(sys.stdin.read())",
    "zip_path = spec['zip_path']",
    "staging = spec['staging']",
    "files = spec['files']",
    "now = datetime.now().timetuple()[:6]",
    "dirs = []",
    "seen = set()",
    "for rel in files:",
    "    parts = rel.split('/')",
    "    for i in range(len(parts) - 1):",
    "        d = '/'.join(parts[: i + 1]) + '/'",
    "        if d not in seen:",
    "            seen.add(d)",
    "            dirs.append(d)",
    "with zipfile.ZipFile(zip_path, 'w') as zf:",
    "    for rel in files:",
    "        if rel == 'plugin-manifest.json':",
    "            info = zipfile.ZipInfo(rel, now)",
    "            info.compress_type = zipfile.ZIP_DEFLATED",
    "            info.create_system = 3",
    "            info.external_attr = 0o644 << 16",
    "            with open(os.path.join(staging, *rel.split('/')), 'rb') as fh:",
    "                zf.writestr(info, fh.read())",
    "    for d in dirs:",
    "        info = zipfile.ZipInfo(d, now)",
    "        info.compress_type = zipfile.ZIP_STORED",
    "        info.create_system = 3",
    "        info.external_attr = (0o755 << 16) | 0x10",
    "        zf.writestr(info, b'')",
    "    for rel in files:",
    "        if rel == 'plugin-manifest.json':",
    "            continue",
    "        info = zipfile.ZipInfo(rel, now)",
    "        info.compress_type = zipfile.ZIP_DEFLATED",
    "        info.create_system = 3",
    "        info.external_attr = 0o644 << 16",
    "        with open(os.path.join(staging, *rel.split('/')), 'rb') as fh:",
    "            zf.writestr(info, fh.read())",
  ].join("\n");
  execFileSync("python", ["-c", py], {
    input: JSON.stringify({ zip_path: zipPath, staging, files: ALLOWED_FILES }),
    stdio: ["pipe", "inherit", "inherit"],
  });
}

function listZip(zipPath) {
  const py = [
    "import sys, zipfile",
    "z = zipfile.ZipFile(sys.argv[1])",
    "names = [i.filename for i in z.infolist()]",
    "print('ZIP', sys.argv[1])",
    "print('count', len(names))",
    "for n in names:",
    "    print(n)",
  ].join("\n");
  const listing = execFileSync("python", ["-c", py, zipPath], { encoding: "utf8" });
  process.stdout.write(listing);
  const names = listing
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line && !line.startsWith("ZIP ") && !line.startsWith("count "));
  if (!names.length || names[0] !== "plugin-manifest.json") {
    throw new Error(`Zip must start with plugin-manifest.json, got: ${names[0] || "(empty)"}`);
  }
  if (!names.some((name) => name === "app/" || name.startsWith("app/"))) {
    throw new Error("Zip must contain app/ at the root (no wrapping folder).");
  }
  if (!names.includes("app/widget.html")) {
    throw new Error("Zip is missing app/widget.html");
  }
  if (names.some((name) => FORBIDDEN_NAME_RE.test(name))) {
    throw new Error(`Zip contains forbidden entries: ${names.filter((n) => FORBIDDEN_NAME_RE.test(n)).join(", ")}`);
  }
  if (names.some((name) => name.includes("\\"))) {
    throw new Error("Zip entries must use forward slashes.");
  }
  const wrapped = names.filter((name) => !name.startsWith("app/") && name !== "plugin-manifest.json" && name !== "app/");
  if (wrapped.length) {
    throw new Error(`Zip has unexpected root entries: ${wrapped.join(", ")}`);
  }
  return names;
}

writeZip(distZip);
writeZip(downloadsZip);
fs.mkdirSync(releasesDir, { recursive: true });
fs.copyFileSync(distZip, releasesZip);

console.log(`Wrote ${distZip}`);
console.log(`Wrote ${downloadsZip}`);
if (fs.existsSync(releasesZip)) {
  console.log(`Wrote ${releasesZip}`);
}
if (fs.existsSync(downloadsReadme)) {
  console.log(`Wrote ${downloadsReadme} (README, not inside the widget zip)`);
}
console.log(`Plugin / app version: ${version}${RELATED ? " (related list)" : ""}`);
console.log("unzip -l equivalent:");
listZip(downloadsZip);
