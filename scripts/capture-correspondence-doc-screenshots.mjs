/**
 * Capture fresh UI screenshots from the built widget (mocked Graph + Zoho).
 * Output: scripts/doc-screenshot/output/*.png
 */
import { execFileSync, spawn } from "child_process";
import fs from "fs";
import http from "http";
import path from "path";
import { fileURLToPath } from "url";
import { graphMockResponse } from "./doc-screenshot/graph-mock.mjs";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const staging = path.join(root, "scripts", "doc-screenshot", "staging");
const output = path.join(root, "scripts", "doc-screenshot", "output");
const dist = path.join(root, "dist");

function rimraf(dir) {
  fs.rmSync(dir, { recursive: true, force: true });
}

function copyDist() {
  rimraf(staging);
  const appCss = path.join(staging, "app", "css");
  const appJs = path.join(staging, "app", "js");
  const appTr = path.join(staging, "app", "translations");
  fs.mkdirSync(appCss, { recursive: true });
  fs.mkdirSync(appJs, { recursive: true });
  fs.mkdirSync(appTr, { recursive: true });
  fs.copyFileSync(path.join(dist, "css", "styles.css"), path.join(appCss, "styles.css"));
  fs.copyFileSync(path.join(dist, "js", "widget.js"), path.join(appJs, "widget.js"));
  fs.copyFileSync(path.join(root, "public", "js", "config.js"), path.join(appJs, "config.js"));
  const en = path.join(root, "public", "translations", "en.json");
  if (fs.existsSync(en)) fs.copyFileSync(en, path.join(appTr, "en.json"));
  fs.copyFileSync(path.join(root, "scripts", "doc-screenshot", "mock-zoho.js"), path.join(staging, "mock-zoho.js"));
  fs.copyFileSync(path.join(root, "scripts", "doc-screenshot", "harness.html"), path.join(staging, "harness.html"));
}

function setWidgetMode(mode) {
  const configPath = path.join(staging, "app", "js", "config.js");
  let text = fs.readFileSync(configPath, "utf8");
  text = text.replace(
    /window\.__CARRIER_WIDGET_MODE__\s*=\s*[^;]*;/,
    `window.__CARRIER_WIDGET_MODE__ = ${JSON.stringify(mode)};`,
  );
  fs.writeFileSync(configPath, text);
}

function startServer(port) {
  const rootDir = staging;
  return new Promise((resolve) => {
    const server = http.createServer((req, res) => {
      let urlPath = decodeURIComponent(req.url?.split("?")[0] || "/");
      if (urlPath === "/") urlPath = "/harness.html";
      const file = path.join(rootDir, urlPath.replace(/^\//, "").replace(/\//g, path.sep));
      if (!file.startsWith(rootDir) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) {
        res.writeHead(404);
        res.end("Not found");
        return;
      }
      const ext = path.extname(file).toLowerCase();
      const types = {
        ".html": "text/html",
        ".js": "text/javascript",
        ".css": "text/css",
        ".json": "application/json",
      };
      res.writeHead(200, { "Content-Type": types[ext] || "application/octet-stream" });
      fs.createReadStream(file).pipe(res);
    });
    server.listen(port, () => resolve(server));
  });
}

async function loadPlaywright() {
  try {
    return await import("playwright");
  } catch {
    console.log("Installing playwright (one-time)…");
    execFileSync("npm", ["install", "--no-save", "playwright@1.49.1"], {
      cwd: root,
      stdio: "inherit",
      shell: true,
    });
    execFileSync("npx", ["playwright", "install", "chromium"], { cwd: root, stdio: "inherit", shell: true });
    return await import("playwright");
  }
}

async function setupRoutes(page) {
  await page.route("**/*", async (route) => {
    const request = route.request();
    const url = request.url();
    if (url.includes("live.zwidgets.com")) {
      return route.fulfill({ status: 200, contentType: "application/javascript", body: "/* sdk skipped */" });
    }
    const mock = graphMockResponse(url, request.method());
    if (mock != null) {
      return route.fulfill({
        status: 200,
        contentType: "application/json",
        body: JSON.stringify(mock),
      });
    }
    return route.continue();
  });
}

async function waitForInbox(page) {
  await page.waitForFunction(
    () => document.querySelectorAll(".message-row:not(.skeleton-row)").length > 0,
    { timeout: 60_000 },
  );
  await page.waitForTimeout(600);
}

async function captureWebTab(playwright, port) {
  setWidgetMode("");
  const browser = await playwright.chromium.launch({ headless: true });
  const page = await browser.newPage({ viewport: { width: 1440, height: 920 } });
  await setupRoutes(page);
  await page.goto(`http://127.0.0.1:${port}/harness.html`, { waitUntil: "networkidle", timeout: 60_000 });
  await waitForInbox(page);
  await page.screenshot({ path: path.join(output, "web-inbox-list.png"), fullPage: false });

  await page.locator(".message-row").first().click();
  await page.waitForSelector(".letter, .thread-stack, .message-card", { timeout: 30_000 }).catch(() => undefined);
  await page.waitForTimeout(1200);
  await page.screenshot({ path: path.join(output, "web-inbox-thread.png"), fullPage: false });

  try {
    const sendTab = page.getByRole("tab", { name: "Send Email" });
    if (await sendTab.count()) {
      await sendTab.click();
      await page.waitForTimeout(800);
      const claimInput = page.getByPlaceholder(/claim number/i).first();
      if (await claimInput.count()) {
        await claimInput.fill("1046944");
        const lookup = page.getByRole("button", { name: /look up/i }).first();
        if (await lookup.count()) await lookup.click();
        await page.waitForTimeout(1200);
        const toStep2 = page.getByRole("button", { name: /continue to recipients|select recipients/i }).first();
        if (await toStep2.count()) await toStep2.click();
        await page.waitForTimeout(1200);
        const toRecipient = page.locator(".send-email-contacts-table input[type=checkbox]").first();
        if (await toRecipient.count()) await toRecipient.check();
        const rowTo = page.locator('.send-email-contacts-table tbody tr input[type="checkbox"]').first();
        if (await rowTo.count()) await rowTo.check();
        const confirmRecipients = page.getByRole("button", { name: /confirm recipients/i });
        await confirmRecipients.click({ timeout: 20_000 });
        await page.waitForTimeout(3000);
      }
      await page.screenshot({ path: path.join(output, "web-send-email.png"), fullPage: false });
    }
  } catch (error) {
    console.warn("Send Email screenshot (partial):", error.message);
    await page.screenshot({ path: path.join(output, "web-send-email.png"), fullPage: false });
  }

  await browser.close();
}

async function captureRelatedList(playwright, port) {
  setWidgetMode("related_list");
  const browser = await playwright.chromium.launch({ headless: true });
  const page = await browser.newPage({ viewport: { width: 1440, height: 920 } });
  await setupRoutes(page);
  await page.goto(`http://127.0.0.1:${port}/harness.html`, { waitUntil: "networkidle", timeout: 60_000 });
  await waitForInbox(page);
  await page.screenshot({ path: path.join(output, "related-list-inbox.png"), fullPage: false });
  await page.locator(".message-row").first().click();
  await page.waitForTimeout(1200);
  await page.screenshot({ path: path.join(output, "related-list-thread.png"), fullPage: false });
  await browser.close();
}

async function main() {
  console.log("Building widget…");
  execFileSync("npm", ["run", "build:widget"], { cwd: root, stdio: "inherit", shell: true });
  copyDist();
  fs.mkdirSync(output, { recursive: true });

  const port = 4179;
  const server = await startServer(port);
  const playwright = await loadPlaywright();

  try {
    await captureWebTab(playwright, port);
    await captureRelatedList(playwright, port);
    console.log("Screenshots written to", output);
  } finally {
    server.close();
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});