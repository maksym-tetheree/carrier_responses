/**
 * Push ./site to github.com/maksym-tetheree/correspondence (main) for GitHub Pages.
 */
import { execFileSync } from "child_process";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const site = path.join(root, "site");
const remote = process.env.CORRESPONDENCE_PAGES_REMOTE || "https://github.com/maksym-tetheree/correspondence.git";

if (!fs.existsSync(path.join(site, "app", "widget.html"))) {
  execFileSync("npm", ["run", "build:pages"], { cwd: root, stdio: "inherit", shell: true });
}

const stampDir = path.join(root, ".tmp-pages-publish");
if (fs.existsSync(stampDir)) fs.rmSync(stampDir, { recursive: true, force: true });
fs.cpSync(site, stampDir, { recursive: true });

function runGit(args, cwd) {
  execFileSync("git", args, { cwd, stdio: "inherit" });
}

runGit(["init"], stampDir);
runGit(["checkout", "-B", "main"], stampDir);
runGit(["add", "-A"], stampDir);
runGit(["commit", "-m", "Publish Carrier Responses widget (GitHub Pages)"], stampDir);
runGit(["remote", "add", "origin", remote], stampDir);
try {
  runGit(["push", "-u", "origin", "main", "--force"], stampDir);
} catch {
  runGit(["push", "-u", "origin", "main"], stampDir);
} finally {
  fs.rmSync(stampDir, { recursive: true, force: true });
}

console.log("Published to", remote);
console.log("Widget: https://maksym-tetheree.github.io/correspondence/app/widget.html");