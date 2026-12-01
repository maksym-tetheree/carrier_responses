/**
 * Static site for Zoho external widget hosting (GitHub Pages).
 * Output: site/app/widget.html + assets (relative to widget.html).
 */
import { execFileSync } from "child_process";
import dotenv from "dotenv";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import { CLAIM_HASH_BOOTSTRAP, SERVICE_ORIGIN_BOOTSTRAP } from "./widget-html-bootstrap.mjs";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
dotenv.config({ path: path.join(root, ".env") });
const dist = path.join(root, "dist");
const site = path.join(root, "site");
const appDir = path.join(site, "app");
const pkg = JSON.parse(fs.readFileSync(path.join(root, "package.json"), "utf8"));
const version = pkg.version || "0.0.0";

function gitSha() {
  if (process.env.GITHUB_SHA) return String(process.env.GITHUB_SHA).slice(0, 12);
  try {
    return execFileSync("git", ["rev-parse", "--short", "HEAD"], { cwd: root, encoding: "utf8" }).trim();
  } catch {
    return String(Date.now());
  }
}

const cacheKey = gitSha();
/** Pages widget runs inside Zoho CRM only — CRM via SDK, Graph via carrier_graph_proxy (no zoho-helper). */
const pagesApi = process.env.PAGES_API_BASE || process.env.CARRIER_PAGES_API || "";

execFileSync("npm", ["run", "build:widget"], {
  cwd: root,
  stdio: "inherit",
  shell: true,
  env: { ...process.env, WIDGET_VERSION: version },
});

fs.rmSync(site, { recursive: true, force: true });
fs.mkdirSync(path.join(appDir, "css"), { recursive: true });
fs.mkdirSync(path.join(appDir, "js"), { recursive: true });
fs.mkdirSync(path.join(appDir, "translations"), { recursive: true });
fs.writeFileSync(path.join(site, ".nojekyll"), "");
const workflowSrc = path.join(root, "scripts", "github-pages-workflow.yml");
const workflowDir = path.join(site, ".github", "workflows");
fs.mkdirSync(workflowDir, { recursive: true });
fs.copyFileSync(workflowSrc, path.join(workflowDir, "deploy-pages.yml"));

const cssSrc = path.join(root, "src", "styles.css");
const cssDest = path.join(appDir, "css", "styles.css");
fs.copyFileSync(cssSrc, cssDest);

const widgetBundleName = `widget-pages-${version}-${cacheKey}.js`;
const configBundleName = `config-pages-${version}.js`;

for (const name of ["widget.js", "config.js"]) {
  fs.copyFileSync(path.join(dist, "js", name), path.join(appDir, "js", name));
}

const configPath = path.join(appDir, "js", configBundleName);
fs.copyFileSync(path.join(appDir, "js", "config.js"), configPath);
let configText = fs.readFileSync(configPath, "utf8");
configText = `/**\n * GitHub Pages — Zoho SDK + carrier_graph_proxy only (no zoho-helper, no zdbconnection).\n */\n${configText.replace(/^\/\*[\s\S]*?\*\/\s*/, "")}`;
if (!configText.includes("__CARRIER_PAGES_API__")) {
  configText = configText.replace(
    /window\.__CARRIER_API_BASE__\s*=\s*"[^"]*";/,
    `window.__CARRIER_API_BASE__ = "";\nwindow.__CARRIER_PAGES_API__ = "${pagesApi.replace(/"/g, '\\"')}";`,
  );
} else {
  configText = configText.replace(
    /window\.__CARRIER_PAGES_API__\s*=\s*"[^"]*";/,
    `window.__CARRIER_PAGES_API__ = "${pagesApi.replace(/"/g, '\\"')}";`,
  );
}
configText = configText.replace(
  /window\.__CARRIER_GRAPH_FUNCTION__\s*=\s*"[^"]*";/,
  'window.__CARRIER_GRAPH_FUNCTION__ = "carrier_graph_proxy";',
);
if (!/window\.__CARRIER_GRAPH_FUNCTION__\s*=\s*"carrier_graph_proxy"/.test(configText)) {
  configText = configText.replace(
    /window\.__CARRIER_PAGES_API__\s*=\s*"[^"]*";/,
    (line) => `${line}\nwindow.__CARRIER_GRAPH_FUNCTION__ = "carrier_graph_proxy";`,
  );
}
configText = configText.replace(
  /window\.__CARRIER_ZOHO_CONNECTION__\s*=\s*"[^"]*";/,
  'window.__CARRIER_ZOHO_CONNECTION__ = "";',
);
configText = configText.replace(
  /window\.__CARRIER_WIDGET_MODE__\s*=\s*"[^"]*";/,
  'window.__CARRIER_WIDGET_MODE__ = "pages";',
);
if (!/__CARRIER_SKIP_ZDBCONNECTION__/.test(configText)) {
  configText = configText.replace(
    /window\.__CARRIER_WIDGET_MODE__\s*=\s*"pages";/,
    'window.__CARRIER_WIDGET_MODE__ = "pages";\nwindow.__CARRIER_SKIP_ZDBCONNECTION__ = "1";',
  );
}
async function fetchCrmUsersForPages(api, accessToken) {
  const query = new URLSearchParams({
    type: "ActiveUsers",
    per_page: "200",
    $fields: "id,full_name,email,status,role",
  });
  const res = await fetch(`${api}/crm/v2/users?${query}`, {
    headers: { Authorization: `Zoho-oauthtoken ${accessToken}` },
  });
  const data = await res.json();
  if (!res.ok) {
    console.warn("Pages build-time CRM users failed", `http=${res.status}`);
    return [];
  }
  const users = (data.users || [])
    .map((row) => ({
      email: String(row.email || "").trim(),
      name: String(row.full_name || row.Full_Name || "").trim(),
      status: String(row.status || "").trim(),
      role: String(row.role?.name || row.role || "").trim(),
    }))
    .filter((row) => row.email);
  console.log("Pages build-time CRM users", `http=${res.status}`, `count=${users.length}`);
  return users;
}

function parseGraphVariableValue(raw) {
  if (!raw) return null;
  try {
    const value = typeof raw === "string" ? JSON.parse(raw) : raw;
    const rec = value && typeof value === "object" ? value : null;
    if (!rec?.tenant_id || !rec?.client_id || !rec?.client_secret) return null;
    return {
      tenant_id: String(rec.tenant_id),
      client_id: String(rec.client_id),
      client_secret: String(rec.client_secret),
      scope: String(rec.scope || "https://graph.microsoft.com/.default"),
      grant_type: String(rec.grant_type || "client_credentials"),
    };
  } catch {
    return null;
  }
}

async function fetchGraphOrgVariableFromZoho(api, accessToken) {
  const res = await fetch(`${api}/crm/v2/settings/variables`, {
    headers: { Authorization: `Zoho-oauthtoken ${accessToken}` },
  });
  const data = await res.json();
  if (!res.ok) {
    console.warn("Pages build-time CRM variables failed", `http=${res.status}`);
    return null;
  }
  const row = (data.variables || data.data || []).find(
    (item) => String(item.api_name || item.name || "").toLowerCase() === "graph",
  );
  const parsed = parseGraphVariableValue(row?.value);
  console.log(
    "Pages build-time graph org var",
    parsed ? "parsed=yes" : "parsed=no",
    `http=${res.status}`,
    row ? "present=yes" : "present=no",
  );
  return parsed;
}

async function mintGraphAccessTokenForPages(graph) {
  const res = await fetch(
    `https://login.microsoftonline.com/${encodeURIComponent(graph.tenant_id)}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        client_id: graph.client_id,
        client_secret: graph.client_secret,
        scope: graph.scope,
        grant_type: graph.grant_type,
      }),
    },
  );
  const data = await res.json();
  if (!res.ok || !data.access_token) {
    console.warn("Pages build-time Graph token mint failed", `http=${res.status}`, data.error || "-");
    return graph;
  }
  const expiresIn = Number(data.expires_in || 3600);
  console.log("Pages build-time Graph token minted", `http=${res.status}`, `expires_in=${expiresIn}`);
  return {
    ...graph,
    access_token: data.access_token,
    access_token_expires_at: Date.now() + Math.max(120, expiresIn - 120) * 1000,
    access_token_issued_at: Date.now(),
    mailbox: String(process.env.GRAPH_MAILBOX || "correspondence@condata.com").trim(),
  };
}

async function mintZohoAccessTokenForPages(oauth) {
  const accounts = String(oauth.accounts_url || "https://accounts.zoho.com").replace(/\/+$/, "");
  const res = await fetch(`${accounts}/oauth/v2/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      refresh_token: oauth.refresh_token,
      client_id: oauth.client_id,
      client_secret: oauth.client_secret,
      grant_type: "refresh_token",
    }),
  });
  const data = await res.json();
  if (!res.ok || !data.access_token) {
    console.warn("Pages build-time Zoho token mint failed", `http=${res.status}`, data.error || "-");
    return oauth;
  }
  const expiresIn = Number(data.expires_in || 3600);
  const api = String(data.api_domain || oauth.api_url || "https://www.zohoapis.com").replace(/\/+$/, "");
  const access_token_expires_at = Date.now() + Math.max(120, expiresIn - 120) * 1000;
  console.log("Pages build-time Zoho token minted", `http=${res.status}`, `expires_in=${expiresIn}`, "hop=nodejs");
  return {
    ...oauth,
    api_url: api,
    access_token: data.access_token,
    access_token_expires_at,
    access_token_issued_at: Date.now(),
  };
}

const zohoClientId = String(process.env.ZOHO_CLIENT_ID || "").trim();
const zohoClientSecret = String(process.env.ZOHO_CLIENT_SECRET || "").trim();
const zohoRefresh = String(process.env.ZOHO_REFRESH_TOKEN || "").trim();
if (zohoClientId && zohoClientSecret && zohoRefresh) {
  let oauth = {
    client_id: zohoClientId,
    client_secret: zohoClientSecret,
    refresh_token: zohoRefresh,
    accounts_url: String(process.env.ZOHO_ACCOUNTS_URL || "https://accounts.zoho.com").replace(/\/+$/, ""),
    api_url: String(process.env.ZOHO_API_URL || "https://www.zohoapis.com").replace(/\/+$/, ""),
    grant_type: "refresh_token",
  };
  oauth = await mintZohoAccessTokenForPages(oauth);
  configText = configText.replace(/\nwindow\.__CARRIER_ZOHO_OAUTH__\s*=\s*\{[\s\S]*?\};\s*/g, "\n");
  configText += `\nwindow.__CARRIER_ZOHO_OAUTH__ = ${JSON.stringify(oauth)};\n`;
  configText = configText.replace(/\nwindow\.__CARRIER_CRM_USERS__\s*=\s*\[[\s\S]*?\];\s*/g, "\n");
  if (oauth.access_token) {
    const directory = await fetchCrmUsersForPages(oauth.api_url, oauth.access_token);
    configText += `\nwindow.__CARRIER_CRM_USERS__ = ${JSON.stringify(directory)};\n`;
    let graph = await fetchGraphOrgVariableFromZoho(oauth.api_url, oauth.access_token);
    if (!graph && process.env.GRAPH_TENANT_ID && process.env.GRAPH_CLIENT_ID && process.env.GRAPH_CLIENT_SECRET) {
      graph = {
        tenant_id: process.env.GRAPH_TENANT_ID,
        client_id: process.env.GRAPH_CLIENT_ID,
        client_secret: process.env.GRAPH_CLIENT_SECRET,
        scope: process.env.GRAPH_SCOPE || "https://graph.microsoft.com/.default",
        grant_type: process.env.GRAPH_GRANT_TYPE || "client_credentials",
      };
      console.log("Pages graph config from .env fallback");
    }
    if (graph) {
      graph = await mintGraphAccessTokenForPages(graph);
      const publicGraph = {
        tenant_id: graph.tenant_id,
        client_id: graph.client_id,
        scope: graph.scope,
        grant_type: graph.grant_type,
        access_token: graph.access_token,
        access_token_expires_at: graph.access_token_expires_at,
        access_token_issued_at: graph.access_token_issued_at,
        mailbox: graph.mailbox,
      };
      configText = configText.replace(/\nwindow\.__CARRIER_GRAPH_OAUTH__\s*=\s*\{[\s\S]*?\};\s*/g, "\n");
      configText += `\nwindow.__CARRIER_GRAPH_OAUTH__ = ${JSON.stringify(publicGraph)};\n`;
    }
  }
  console.log(
    "Pages OAuth bootstrap",
    "credentials=yes",
    oauth.access_token ? "access_token=yes" : "access_token=no",
  );
} else {
  console.warn("Pages OAuth bootstrap skipped: set ZOHO_CLIENT_ID / ZOHO_CLIENT_SECRET / ZOHO_REFRESH_TOKEN in .env");
}
fs.writeFileSync(configPath, configText);
fs.copyFileSync(path.join(appDir, "js", "widget.js"), path.join(appDir, "js", widgetBundleName));

const translationsSrc = path.join(dist, "translations", "en.json");
const translationsDest = path.join(appDir, "translations", "en.json");
if (fs.existsSync(translationsSrc)) fs.copyFileSync(translationsSrc, translationsDest);
else fs.writeFileSync(translationsDest, "{}\n");

let html = fs.readFileSync(path.join(dist, "index.html"), "utf8");
html = html.replace(/<script src="https:\/\/live\.zwidgets\.com[^>]*><\/script>\s*/gi, "");
html = html.replace(/<script type="module"[^>]*src="[^"]*"><\/script>/gi, "");
html = html.replace(/<script>[\s\S]*?serviceOrigin[\s\S]*?<\/script>\s*/gi, "");
html = html.replace(/<script\s+src="[^"]*config\.js[^"]*">\s*<\/script>\s*/gi, "");
html = html.replace(
  /<\/head>/i,
  `${SERVICE_ORIGIN_BOOTSTRAP}\n    <meta http-equiv="Cache-Control" content="no-cache, no-store, must-revalidate" />\n    <script src="https://live.zwidgets.com/js-sdk/1.5/ZohoEmbededAppSDK.min.js"></script>\n    <script src="js/${configBundleName}"></script>\n  </head>`,
);
if (!html.includes("carrierResponses_claim")) {
  html = html.replace(/<body>/i, `${CLAIM_HASH_BOOTSTRAP}\n  <body>`);
}
html = html.replace(/<link[^>]*rel=["']stylesheet["'][^>]*>\s*/gi, "");
const cssText = fs.readFileSync(cssDest, "utf8");
html = html.replace(
  /<\/head>/i,
  `    <link rel="stylesheet" href="css/styles.css?v=${cacheKey}">\n    <style>\n${cssText.replace(/<\/style/gi, "<\\/style")}\n    </style>\n  </head>`,
);
html = html.replace(/\ssrc="\.\/js\//g, ' src="js/');
html = html.replace(/\ssrc="\/js\//g, ' src="js/');
html = html.replace(
  /<script type="module"[^>]*><\/script>/,
  `<script type="module" src="js/${widgetBundleName}"></script>`,
);
if (!html.includes(widgetBundleName)) {
  html = html.replace(/<\/body>/i, `    <script type="module" src="js/${widgetBundleName}"></script>\n  </body>`);
}
if (!html.includes(`Carrier Responses v${version}`)) {
  html = html.replace("<head>", `<head>\n    <!-- Carrier Responses v${version} -->`);
}

fs.writeFileSync(path.join(appDir, "widget.html"), html);

fs.writeFileSync(
  path.join(site, "index.html"),
  `<!doctype html>
<html lang="en">
  <meta charset="utf-8" />
  <meta http-equiv="refresh" content="0; url=./app/widget.html" />
  <title>Carrier Responses</title>
  <p>Redirecting to <a href="./app/widget.html">app/widget.html</a>.</p>
</html>\n`,
);

fs.writeFileSync(
  path.join(site, "README.txt"),
  `Carrier Responses — GitHub Pages (external Zoho widget)

Widget URL for Zoho CRM External hosting (no user_id in this URL):
  .../correspondence/app/widget.html

Displayed version: ${version} (cache bust: ${cacheKey} on css/js)

Zoho appends user_id when the web tab is configured to append parameters.
`,
);

console.log(`Built GitHub Pages site at ${site}`);
console.log(`Widget version ${version} cache v=${cacheKey}`);
if (pagesApi) console.log(`Pages CRM proxy base: ${pagesApi}`);
else console.log("Pages CRM: Zoho embedded SDK only (no zoho-helper)");