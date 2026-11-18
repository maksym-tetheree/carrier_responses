/**
 * Counts-only GET /api/messages. No secrets, tokens, bodies, or subjects.
 */
const base = process.argv[2] || "http://127.0.0.1:3011";

async function hit(label, path) {
  const res = await fetch(`${base}${path}`);
  const data = await res.json();
  console.log(
    JSON.stringify({
      case: label,
      status: res.status,
      rows: (data.value || []).length,
      hasMore: Boolean(data.hasMore),
      hasNext: Boolean(data.nextLink),
      leftover: (data.leftover || []).length,
    }),
  );
  return data;
}

const all = await hit("api_all_users", "/api/messages?view=inbound&folder=inbox&top=20");
if (all.nextLink) {
  await hit(
    "api_all_users_page2",
    `/api/messages?view=inbound&folder=inbox&top=20&more=1&next=${encodeURIComponent(all.nextLink)}`,
  );
}
const gustavo = await hit(
  "api_gustavo",
  "/api/messages?view=inbound&folder=inbox&top=20&user=ggarcia@condata.com",
);
if (gustavo.hasMore) {
  const qs = new URLSearchParams({
    view: "inbound",
    folder: "inbox",
    top: "20",
    user: "ggarcia@condata.com",
    more: "1",
  });
  if (gustavo.nextLink) qs.set("next", gustavo.nextLink);
  await hit("api_gustavo_page2", `/api/messages?${qs}`);
}
const brianna = await hit(
  "api_brianna",
  "/api/messages?view=inbound&folder=inbox&top=20&user=blugo@condata.com",
);
console.log(
  JSON.stringify({
    api_gate:
      (all.value || []).length === 20 &&
      Boolean(all.hasMore) &&
      (gustavo.value || []).length === 20 &&
      Boolean(gustavo.hasMore) &&
      (brianna.value || []).length === 20
        ? "pass"
        : "fail",
  }),
);
