import https from "https";

const url = process.argv[2] || "https://127.0.0.1:3001/api/health";
const res = await fetch(url, { dispatcher: new https.Agent({ rejectUnauthorized: false }) }).catch(() => null);
if (!res) {
  const { request } = await import("https");
  await new Promise((resolve) => {
    request(url, { rejectUnauthorized: false }, (response) => {
      let body = "";
      response.on("data", (chunk) => {
        body += chunk;
      });
      response.on("end", () => {
        console.log(JSON.stringify({ status: response.statusCode, body: body.slice(0, 200) }));
        resolve();
      });
    }).on("error", (err) => {
      console.log(JSON.stringify({ ok: false, error: err.message }));
      resolve();
    }).end();
  });
} else {
  console.log(JSON.stringify({ status: res.status, body: (await res.text()).slice(0, 200) }));
}
