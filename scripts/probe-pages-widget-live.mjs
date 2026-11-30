/**
 * Smoke test live GitHub Pages widget shell (no Zoho session).
 */
const WIDGET_URL = `https://maksym-tetheree.github.io/correspondence/app/widget.html?probe=${Date.now()}`;

function fail(msg) {
  console.error("FAIL", msg);
  process.exitCode = 1;
}
function ok(msg) {
  console.log("ok", msg);
}

const res = await fetch(WIDGET_URL, { redirect: "follow" });
if (!res.ok) {
  fail(`widget.html HTTP ${res.status}`);
  process.exit(1);
}
const html = await res.text();
ok(`widget.html ${res.status}`);

const widgetScript = html.match(/widget-pages-(\d+\.\d+\.\d+)-([a-f0-9]+)\.js/);
if (!widgetScript) fail("missing versioned widget-pages script");
else ok(`live bundle widget-pages-${widgetScript[1]}-${widgetScript[2]}.js`);

if (!/frameorigin/.test(html)) fail("missing frameorigin bootstrap");
else ok("frameorigin bootstrap");

if (!/js-sdk\/1\.5\//.test(html)) fail("expected Zoho SDK 1.5");
else ok("Zoho SDK 1.5");

const configMatch = html.match(/config-pages-(\d+\.\d+\.\d+)\.js/);
if (!configMatch) fail("missing config-pages script");
else {
  const cfgRes = await fetch(
    `https://maksym-tetheree.github.io/correspondence/app/js/config-pages-${configMatch[1]}.js`,
  );
  const cfg = await cfgRes.text();
  if (!/carrier_graph_proxy/.test(cfg)) fail("config missing graph proxy");
  else ok("config carrier_graph_proxy");
  if (/__CARRIER_ZOHO_CONNECTION__\s*=\s*"zdbconnection"/.test(cfg)) fail("config still has zdbconnection");
  else ok("config no zdbconnection");
}

if (process.exitCode) {
  console.error("\nLive Pages probe failed.");
} else {
  console.log("\nLive Pages probe passed (CRM data requires Zoho Widget Testing).");
}