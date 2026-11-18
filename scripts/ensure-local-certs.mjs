import { execFileSync, spawnSync } from "child_process";
import fs from "fs";
import path from "path";
import { fileURLToPath, pathToFileURL } from "url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
export const CERT_DIR = path.join(root, "certs");
export const KEY_PATH = path.join(CERT_DIR, "localhost-key.pem");
export const CERT_PATH = path.join(CERT_DIR, "localhost-cert.pem");

function commandExists(command) {
  const probe = process.platform === "win32" ? ["where", command] : ["which", command];
  const result = spawnSync(probe[0], probe.slice(1), { encoding: "utf8", windowsHide: true });
  return result.status === 0 && Boolean(result.stdout?.trim());
}

function opensslPath() {
  if (commandExists("openssl")) return "openssl";
  const candidates = [
    "C:\\Program Files\\Git\\usr\\bin\\openssl.exe",
    "C:\\Program Files (x86)\\Git\\usr\\bin\\openssl.exe",
  ];
  return candidates.find((candidate) => fs.existsSync(candidate)) || null;
}

function writeOpensslConfig(cnfPath) {
  const cnf = `[req]
distinguished_name = req_distinguished_name
x509_extensions = v3_req
prompt = no

[req_distinguished_name]
CN = 127.0.0.1

[v3_req]
basicConstraints = CA:FALSE
keyUsage = digitalSignature, keyEncipherment
extendedKeyUsage = serverAuth
subjectAltName = @alt_names

[alt_names]
IP.1 = 127.0.0.1
IP.2 = ::1
DNS.1 = localhost
`;
  fs.writeFileSync(cnfPath, cnf.replaceAll("\n", "\n"));
}

function generateWithMkcert() {
  execFileSync(
    "mkcert",
    ["-key-file", KEY_PATH, "-cert-file", CERT_PATH, "127.0.0.1", "localhost", "::1"],
    { stdio: "inherit" },
  );
}

function generateWithOpenssl(openssl) {
  const cnfPath = path.join(CERT_DIR, "localhost.cnf");
  writeOpensslConfig(cnfPath);
  execFileSync(
    openssl,
    [
      "req",
      "-x509",
      "-newkey",
      "rsa:2048",
      "-sha256",
      "-days",
      "825",
      "-nodes",
      "-keyout",
      KEY_PATH,
      "-out",
      CERT_PATH,
      "-config",
      cnfPath,
      "-extensions",
      "v3_req",
    ],
    { stdio: "inherit" },
  );
}

export function ensureLocalCerts() {
  if (fs.existsSync(KEY_PATH) && fs.existsSync(CERT_PATH)) {
    console.log(`Using existing TLS certs in ${CERT_DIR}`);
    return { keyPath: KEY_PATH, certPath: CERT_PATH, created: false };
  }

  fs.mkdirSync(CERT_DIR, { recursive: true });

  if (commandExists("mkcert")) {
    try {
      generateWithMkcert();
      console.log("Created local TLS certs with mkcert (already trusted if `mkcert -install` was run).");
      return { keyPath: KEY_PATH, certPath: CERT_PATH, created: true };
    } catch (err) {
      console.warn("mkcert failed, trying openssl:", err.message);
    }
  }

  const openssl = opensslPath();
  if (openssl) {
    generateWithOpenssl(openssl);
    console.log(`Created self-signed TLS certs with openssl at ${CERT_DIR}`);
    console.log("Trust the cert so Chrome will allow the Zoho widget to call the API:");
    console.log(`  certutil -addstore -user Root "${CERT_PATH}"`);
    console.log("Then restart the browser. Or visit https://127.0.0.1:3001/api/health and continue past the warning.");
    return { keyPath: KEY_PATH, certPath: CERT_PATH, created: true };
  }

  throw new Error(
    "Could not generate local TLS certificates. Install mkcert (https://github.com/FiloSottile/mkcert) or Git for Windows (openssl), then retry.",
  );
}

const invokedDirectly =
  Boolean(process.argv[1]) && pathToFileURL(path.resolve(process.argv[1])).href === import.meta.url;
if (invokedDirectly) {
  ensureLocalCerts();
}
