/**
 * Gate GitHub Pages publish: external hosting must not use zdbconnection for Graph/CRM.
 * Run: npm run build:pages && node scripts/test-pages-release.mjs
 */
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const site = path.join(root, "site", "app");
const pkg = JSON.parse(fs.readFileSync(path.join(root, "package.json"), "utf8"));
const version = pkg.version || "0.0.0";
const jsDir = path.join(site, "js");
const widgetHtml = path.join(site, "widget.html");
const configPath = fs
  .readdirSync(jsDir)
  .find((name) => /^config-pages-\d+\.\d+\.\d+\.js$/.test(name));
const widgetPath = fs
  .readdirSync(jsDir)
  .find((name) => /^widget-pages-\d+\.\d+\.\d+-[a-f0-9]+\.js$/.test(name));
if (!configPath || !widgetPath) {
  fail("Missing versioned Pages bundles (config-pages-*.js / widget-pages-*).");
  process.exit(1);
}
const configFull = path.join(jsDir, configPath);
const widgetFull = path.join(jsDir, widgetPath);

function fail(msg) {
  console.error("FAIL", msg);
  process.exitCode = 1;
}
function ok(msg) {
  console.log("ok", msg);
}

const config = fs.readFileSync(configFull, "utf8");
const widget = fs.readFileSync(widgetFull, "utf8");
const html = fs.existsSync(widgetHtml) ? fs.readFileSync(widgetHtml, "utf8") : "";

if (!/window\.__CARRIER_GRAPH_FUNCTION__\s*=\s*"carrier_graph_proxy"/.test(config)) {
  fail("config.js must set __CARRIER_GRAPH_FUNCTION__ = carrier_graph_proxy");
} else ok("config graph proxy function");

if (!/window\.__CARRIER_SKIP_ZDBCONNECTION__\s*=\s*"1"/.test(config)) {
  fail("config.js must set __CARRIER_SKIP_ZDBCONNECTION__ = 1");
} else ok("config skip zdbconnection flag");

if (!/window\.__CARRIER_WIDGET_MODE__\s*=\s*"pages"/.test(config)) {
  fail('config.js must set __CARRIER_WIDGET_MODE__ = "pages"');
} else ok("config pages mode");

if (/window\.__CARRIER_ZOHO_CONNECTION__\s*=\s*"zdbconnection"/.test(config)) {
  fail("config.js must not set __CARRIER_ZOHO_CONNECTION__ to zdbconnection");
} else ok("config empty zoho connection");

if (!/window\.__CARRIER_ZOHO_OAUTH__\s*=\s*\{/.test(config)) {
  fail("config.js must embed __CARRIER_ZOHO_OAUTH__ from build .env for token mint");
} else ok("config Pages Zoho OAuth bootstrap");

if (!/"access_token"\s*:/.test(config) || !/"access_token_expires_at"\s*:/.test(config)) {
  fail("config.js must embed build-time Zoho access_token for Pages (CRM.HTTP cannot reach accounts)");
} else ok("config Pages Zoho access_token at build");

if (!/window\.__CARRIER_CRM_USERS__\s*=\s*\[/.test(config)) {
  fail("config.js must embed __CARRIER_CRM_USERS__ from build-time CRM API");
} else ok("config Pages CRM users bootstrap");

if (!/window\.__CARRIER_GRAPH_OAUTH__\s*=\s*\{/.test(config) || !/"access_token"\s*:/.test(config)) {
  fail("config.js must embed __CARRIER_GRAPH_OAUTH__ with access_token from Zoho org var graph");
} else ok("config Pages Graph bootstrap");

const graphBlock = config.match(/window\.__CARRIER_GRAPH_OAUTH__\s*=\s*(\{[\s\S]*?\});/);
if (graphBlock && /client_secret/.test(graphBlock[1])) {
  fail("config.js must not embed Graph client_secret (GitHub push protection)");
} else if (graphBlock) ok("config Graph secret stripped");

if (/__CARRIER_PAGES_API__\s*=\s*"[^"]*zoho-helper/i.test(config)) {
  fail("config-pages must not point __CARRIER_PAGES_API__ at zoho-helper");
} else ok("config no zoho-helper URL");

if (!/window\.__CARRIER_PAGES_API__\s*=\s*"";/.test(config)) {
  fail("config.js must leave __CARRIER_PAGES_API__ empty (CRM via Zoho SDK)");
} else ok("config empty pages API");

if (!/published Zoho access token/.test(widget)) {
  fail("widget.js must call Zoho CRM with the published access token instead of zdbconnection");
} else ok("widget CRM uses published Zoho access token");

if (!/Do not use zdbconnection|GRAPH_PROXY_REQUIRED|cannot use CONNECTION\.invoke\(zdbconnection\)/.test(widget)) {
  fail("widget.js must block zdbconnection on external hosting");
} else ok("widget blocks zdbconnection");

if (
  !/Pages CRM proxy/.test(widget) &&
  !/Open this app in a Zoho CRM web tab/.test(widget) &&
  !/crm-http/.test(widget)
) {
  fail("widget.js must support Pages CRM proxy or CRM.HTTP in iframe");
} else ok("widget CRM transport");

if (!/actions\/execute/.test(widget)) {
  fail("widget.js must execute CRM functions for Graph proxy");
} else ok("widget CRM function execute path");

if (!/standalone CRM function carrier_graph_proxy/.test(widget)) {
  fail("widget.js must document carrier_graph_proxy for external Graph");
} else ok("widget external Graph banner");

if (html && !new RegExp(`config-pages-${version.replace(/\./g, "\\.")}\\.js`).test(html)) {
  fail(`widget.html must load config-pages-${version}.js`);
} else if (html) ok("widget.html versioned config");

if (html && !/widget-pages-\d+\.\d+\.\d+-[a-f0-9]+\.js/.test(html)) {
  fail("widget.html must load versioned widget-pages bundle");
} else if (html) ok("widget.html versioned widget bundle");

if (html && !/frameorigin/.test(html)) {
  fail("widget.html bootstrap must set frameorigin for Zoho SDK bridge");
} else if (html) ok("widget.html frameorigin bootstrap");

if (html && !/js-sdk\/1\.5\//.test(html)) {
  fail("widget.html must use Zoho embedded SDK 1.5+");
} else if (html) ok("widget.html SDK 1.5");

if (/__CARRIER_ZOHO_CONNECTION__\s*=\s*"zdbconnection"/.test(config)) {
  fail('config-pages must not set ZOHO_CONNECTION to "zdbconnection"');
} else ok("config no zdbconnection connection name");

if (process.exitCode) {
  console.error("\nPages release gate failed.");
} else {
  console.log("\nPages release gate passed.");
}