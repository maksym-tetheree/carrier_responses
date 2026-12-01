import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const app = fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "src", "App.tsx"), "utf8");
const main = fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "src", "main.tsx"), "utf8");

const parallelInApp = /Promise\.all\(\s*\[\s*userTask,\s*directoryTask\s*\]/s.test(app);
const earlyInit =
  /primePagesCrmUsersBootstrap\(\)/.test(main) &&
  /void initZohoWidget\(\)/.test(main) &&
  main.indexOf("createRoot") > main.indexOf("initZohoWidget");

if (!parallelInApp) {
  console.error("FAIL App.tsx must load Zoho user and CRM directory in parallel (Promise.all)");
  process.exit(1);
}
if (!earlyInit) {
  console.error("FAIL main.tsx must prime Pages users and start initZohoWidget before React mount");
  process.exit(1);
}
console.log("ok widget init before CRM users (parallel + early boot)");