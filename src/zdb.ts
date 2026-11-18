import {
  DEFAULT_ZOHO_CONNECTION,
  ZDB_API_BASE,
  ZDB_EMAIL_ORG_VARIABLE,
  ZDB_PASSWORD_ORG_VARIABLE,
} from "./config";
import { invokeConnection, loadNamedOrgVariableString } from "./zoho";

type ZdbTokenCache = { token: string; expiresAt: number };

let tokenCache: ZdbTokenCache | null = null;
let tokenInflight: Promise<string> | null = null;
let browserFetchBlocked = false;

function asRecord(value: unknown): Record<string, unknown> | null {
  return value && typeof value === "object" && !Array.isArray(value) ? (value as Record<string, unknown>) : null;
}

function unwrapZdbBody(value: unknown): Record<string, unknown> {
  let current = value;
  for (let hop = 0; hop < 4; hop += 1) {
    const rec = asRecord(current);
    if (!rec) return {};
    const nested =
      rec.details ??
      rec.Details ??
      rec.data ??
      rec.Success ??
      rec.success ??
      rec.Content ??
      rec.content;
    if (nested && typeof nested === "object" && !Array.isArray(nested) && !("results" in rec) && !("access" in rec) && !("token" in rec)) {
      current = nested;
      continue;
    }
    return rec;
  }
  return asRecord(current) || {};
}

async function zdbRequest(
  path: string,
  options: {
    method: "GET" | "POST";
    query?: Record<string, string>;
    body?: Record<string, unknown>;
    token?: string;
  },
): Promise<Record<string, unknown>> {
  const query = options.query || {};
  const search = options.method === "GET" && Object.keys(query).length ? `?${new URLSearchParams(query)}` : "";
  const url = `${ZDB_API_BASE}${path}${search}`;
  if (!browserFetchBlocked) {
    try {
      const response = await fetch(url, {
        method: options.method,
        headers: {
          "Content-Type": "application/json",
          ...(options.token ? { Authorization: `Bearer ${options.token}` } : {}),
        },
        body: options.method === "POST" && options.body ? JSON.stringify(options.body) : undefined,
      });
      if (!response.ok) {
        const text = await response.text().catch(() => "");
        throw new Error(`CPAS ${path} failed (${response.status}): ${text.slice(0, 180)}`);
      }
      return unwrapZdbBody(await response.json());
    } catch (error) {
      if (error instanceof Error && /failed \(\d+\)/.test(error.message)) throw error;
      browserFetchBlocked = true;
    }
  }
  const result = await invokeConnection(DEFAULT_ZOHO_CONNECTION, {
    url: `${ZDB_API_BASE}${path}`,
    method: options.method,
    param_type: options.method === "GET" ? 1 : 2,
    parameters: options.method === "GET" ? query : options.body,
    headers: options.token ? { Authorization: `Bearer ${options.token}` } : undefined,
  });
  return unwrapZdbBody(result);
}

async function fetchZdbToken(): Promise<string> {
  const email = await loadNamedOrgVariableString(ZDB_EMAIL_ORG_VARIABLE);
  const password = await loadNamedOrgVariableString(ZDB_PASSWORD_ORG_VARIABLE);
  if (!email || !password) {
    throw new Error("ZDB credentials not found. Configure Zoho CRM Variables with api names email and password.");
  }
  const body = await zdbRequest("/api/auth/token/", {
    method: "POST",
    body: { email, password },
  });
  const token = String(body.access || body.token || "").trim();
  if (!token) throw new Error("ZDB auth response missing access token field");
  tokenCache = { token, expiresAt: Date.now() + 240 * 1000 };
  return token;
}

async function zdbAccessToken(): Promise<string> {
  if (tokenCache && Date.now() < tokenCache.expiresAt) return tokenCache.token;
  if (!tokenInflight) {
    tokenInflight = fetchZdbToken().finally(() => {
      tokenInflight = null;
    });
  }
  return tokenInflight;
}

export async function listZdbClaims(query: Record<string, string>): Promise<Record<string, unknown>[]> {
  const token = await zdbAccessToken();
  const params: Record<string, string> = { page: "1", page_size: "100" };
  for (const [key, value] of Object.entries(query)) {
    if (value != null && value !== "") params[key] = value;
  }
  const body = await zdbRequest("/api/cpas/claims/", { method: "GET", query: params, token });
  const rows = Array.isArray(body.results) ? body.results : Array.isArray(body.data) ? body.data : [];
  return rows.filter((row): row is Record<string, unknown> => Boolean(row && typeof row === "object"));
}

/** Claim_Stage and related CPAS fields from ZDB, keyed by claim number. */
export async function getZdbClaimStageSnapshots(
  claimNumbers: string[],
): Promise<Record<string, Record<string, unknown>>> {
  const unique = [...new Set((claimNumbers || []).map((value) => String(value || "").trim()).filter(Boolean))];
  const out: Record<string, Record<string, unknown>> = {};
  if (!unique.length) return out;

  const batches: string[][] = [];
  for (let index = 0; index < unique.length; index += 40) {
    batches.push(unique.slice(index, index + 40));
  }
  for (const batch of batches) {
    const rows =
      batch.length === 1
        ? await listZdbClaims({ claim_number: batch[0] })
        : await listZdbClaims({ claim_number__in: batch.join(",") });
    for (const row of rows) {
      const number = String(row.claim_number ?? row.Claim_Number ?? "").trim();
      if (number) out[number] = row;
    }
  }
  console.log("[zdb] claim stage snapshots", unique.length, Object.keys(out).length);
  return out;
}
