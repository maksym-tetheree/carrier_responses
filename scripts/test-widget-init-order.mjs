import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const app = fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "src", "App.tsx"), "utf8");
const initIdx = app.indexOf("await initZohoWidget()");
const usersIdx = app.indexOf("await fetchCrmUsers()");
if (initIdx < 0 || usersIdx < 0) {
  console.error("FAIL missing await initZohoWidget or fetchCrmUsers in App.tsx");
  process.exit(1);
}
if (usersIdx < initIdx) {
  console.error("FAIL fetchCrmUsers must run after initZohoWidget");
  process.exit(1);
}
console.log("ok widget init before CRM users");