/** CRM Function API name. Must be a REST API function owned by zohoadmin. */
export const CARRIER_DEAL_UPDATE_FUNCTION = "carrier_deal_update";

export const CARRIER_DEAL_UPDATE_SETUP =
  "Create CRM Function carrier_deal_update as a REST API function owned by zohoadmin. Enable Invoke as REST API, paste the script from widget/deluge/carrier_deal_update.dg, then try again.";

type JsonRecord = Record<string, unknown>;

function asRecord(value: unknown): JsonRecord | null {
  return value && typeof value === "object" && !Array.isArray(value) ? (value as JsonRecord) : null;
}

function parseMaybeJson(value: unknown): unknown {
  if (typeof value !== "string") return value;
  const trimmed = value.trim();
  if (!trimmed) return "";
  try {
    return JSON.parse(trimmed);
  } catch {
    return value;
  }
}

/** Official widget invoke: { arguments: JSON.stringify({ dealId, fieldsJson }) }. */
export function buildCarrierDealUpdateRequest(
  dealId: string,
  fields: Record<string, unknown>,
): { arguments: string } {
  return {
    arguments: JSON.stringify({
      dealId: String(dealId || "").trim(),
      fieldsJson: JSON.stringify(fields || {}),
    }),
  };
}

export function isCarrierDealUpdateRequest(value: unknown): boolean {
  const rec = asRecord(value);
  if (!rec || typeof rec.arguments !== "string") return false;
  const args = parseMaybeJson(rec.arguments);
  const map = asRecord(args);
  return Boolean(map && typeof map.dealId === "string" && typeof map.fieldsJson === "string");
}

function isInvalidFunctionName(value: unknown): boolean {
  const root = asRecord(value);
  if (!root) return false;
  const details = asRecord(root.details) || asRecord(root.Details);
  const code = String(root.code || root.Code || "");
  const apiName = String(details?.api_name || details?.apiName || "");
  return /INVALID_DATA/i.test(code) && apiName === "api_name";
}

export function isFunctionMissingError(value: unknown): boolean {
  if (isInvalidFunctionName(value)) return true;
  const rec = asRecord(value);
  if (rec?.zoho && isInvalidFunctionName(rec.zoho)) return true;
  const blob = `${value instanceof Error ? value.message : ""} ${
    typeof value === "string" ? value : JSON.stringify(value ?? "")
  }`;
  return (
    isInvalidFunctionName(parseMaybeJson(blob)) ||
    /FUNCTION_NOT_FOUND|invalid function|function does not exist|not (?:configured|enabled) as REST|REST API function|"api_name"\s*:\s*"api_name"/i.test(
      blob,
    )
  );
}

export function parseCarrierDealUpdateResult(result: unknown): unknown {
  const root = asRecord(result);
  if (!root) return result;
  const details = asRecord(root.details) || asRecord(root.Details);
  const output = details?.output ?? details?.Output ?? root.output;
  const parsed = parseMaybeJson(output);
  if (parsed !== "" && parsed != null && parsed !== output) return parsed;
  if (parsed && typeof parsed === "object") return parsed;
  const data = Array.isArray(root.data) ? root.data[0] : root.data;
  const nested = asRecord(data);
  if (nested?.details || nested?.output || nested?.code) return parseCarrierDealUpdateResult(nested);
  return result;
}

export function functionExecuteFailed(result: unknown): string | null {
  const root = asRecord(result);
  if (!root) return null;
  const code = String(root.code || root.Code || "");
  const message = String(root.message || root.Message || "");
  if (isFunctionMissingError(root) || isFunctionMissingError(message)) return CARRIER_DEAL_UPDATE_SETUP;
  if (code && !/SUCCESS/i.test(code) && !/^success$/i.test(code)) {
    return message || code;
  }
  return null;
}
