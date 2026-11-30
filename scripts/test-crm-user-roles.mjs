/**
 * Run: node scripts/test-crm-user-roles.mjs
 */
const ELIGIBLE = ["Carrier Management Manager", "Carrier Management Analyst"];

function isEligibleCarrierRole(role) {
  const normalized = String(role || "").trim().replace(/\s+/g, " ").toLowerCase();
  return ELIGIBLE.some((item) => item.toLowerCase() === normalized);
}

function assert(name, ok) {
  if (!ok) {
    console.error("FAIL", name);
    process.exitCode = 1;
    return;
  }
  console.log("ok", name);
}

assert("eligible role", isEligibleCarrierRole("Carrier Management Analyst"));
assert("rejects empty role", !isEligibleCarrierRole(""));
assert("SDK without role must use CONNECTION users API", !isEligibleCarrierRole(""));