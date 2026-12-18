import { NextRequest, NextResponse } from "next/server";
import { google } from "googleapis";
import { isAdminPassword } from "@/lib/adminAuth";

// Google Sheets connection diagnostics. Rendered per request, never prerendered into a
// static file at build time. Disabled (404) unless DEBUG_SHEETS_ENABLED=1, and then only
// for callers that send the admin password in the `x-admin-password` header (401 otherwise).
// The response never includes key material, the service-account email, the sheet ID or
// any sheet data rows.
export const dynamic = "force-dynamic";

const NO_STORE = { "Cache-Control": "no-store" };

function reply(body: Record<string, unknown>, status = 200) {
  return NextResponse.json(body, { status, headers: NO_STORE });
}

export async function GET(req: NextRequest) {
  if (process.env.DEBUG_SHEETS_ENABLED !== "1") {
    return reply({ error: "Not found" }, 404);
  }
  if (!isAdminPassword(req.headers.get("x-admin-password"))) {
    return reply({ error: "Unauthorized" }, 401);
  }

  const log: Record<string, unknown> = {};
  const secrets: string[] = [];
  // Library error messages can quote their inputs: scrub known secrets, PEM blocks,
  // long base64 runs and email addresses before returning them.
  const safeError = (e: unknown) => {
    let msg = e instanceof Error ? e.message : String(e);
    for (const s of secrets) if (s) msg = msg.split(s).join("[redacted]");
    return msg
      .replace(/-----BEGIN[\s\S]*?(-----END[^-]*-----|$)/g, "[redacted]")
      .replace(/[A-Za-z0-9+/=_-]{40,}/g, "[redacted]")
      .replace(/[^\s@"'<>()]+@[^\s@"'<>()]+/g, "[redacted]")
      .slice(0, 300);
  };

  const jsonEnv = process.env.GOOGLE_SERVICE_ACCOUNT_JSON;
  log.env_var_present = !!jsonEnv;

  if (!jsonEnv) {
    return reply({ error: "GOOGLE_SERVICE_ACCOUNT_JSON is not set", log });
  }

  let creds: Record<string, string>;
  try {
    creds = JSON.parse(jsonEnv);
    log.json_parse = "OK";
  } catch {
    // JSON.parse messages quote part of the input, so the message is not returned.
    log.json_parse = "FAILED";
    return reply({ error: "JSON.parse failed", log });
  }
  log.client_email_present = !!creds.client_email;
  log.private_key_present = !!creds.private_key;
  secrets.push(creds.client_email, creds.private_key);

  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  let auth: any;
  try {
    auth = new google.auth.JWT(
      creds.client_email,
      undefined,
      creds.private_key,
      ["https://www.googleapis.com/auth/spreadsheets"]
    );
    log.auth_build = "OK";
  } catch (e) {
    log.auth_build = "FAILED";
    log.auth_error = safeError(e);
    return reply({ error: "Auth build failed", log });
  }

  const sheetId = process.env.GOOGLE_SHEET_ID;
  const tabName = process.env.GOOGLE_BIZ_TAB_NAME ?? "Customer Domain Name";
  log.sheet_id_configured = !!sheetId;
  log.tab_name = tabName;

  if (!sheetId) {
    return reply({ error: "GOOGLE_SHEET_ID not set", log });
  }
  secrets.push(sheetId);

  try {
    const sheets = google.sheets({ version: "v4", auth });
    const res = await sheets.spreadsheets.values.get({
      spreadsheetId: sheetId,
      range: tabName,
    });
    const rows = res.data.values ?? [];
    const headers = (rows[0] ?? []).map(h => String(h).slice(0, 100));
    log.sheet_read = "OK";
    log.total_rows = rows.length;
    log.header_count = headers.length;
    log.headers = headers;
  } catch (e: unknown) {
    log.sheet_read = "FAILED";
    log.sheet_error = safeError(e);
  }

  return reply({ log });
}
