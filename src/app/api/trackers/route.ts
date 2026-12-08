import { NextRequest, NextResponse } from "next/server";
import { google } from "googleapis";

const SPREADSHEET_ID = "1tDWKr1nD7unYiCJAu76J3Vbi-n69otfJdqAZfN7JXys";

const TAB_RANGES: Record<string, string> = {
  upsells: "Upsells Pending!A3:Z500",
  onboarding: "Onboarding Drop-offs!A3:Z500",
  active3plus: "Active 3+ Invoices!A3:Z500",
  churned: "Inactive - Churned!A3:Z500",
  consolidated: "Consolidated!A3:Z500",
};

export async function GET(req: NextRequest) {
  try {
    const tab = req.nextUrl.searchParams.get("tab") || "upsells";
    const range = TAB_RANGES[tab];
    if (!range) return NextResponse.json({ error: "Invalid tab" }, { status: 400 });

    const credJson = process.env.GOOGLE_SERVICE_ACCOUNT_JSON;
    if (!credJson) return NextResponse.json({ error: "No Google credentials" }, { status: 500 });

    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(credJson),
      scopes: ["https://www.googleapis.com/auth/spreadsheets.readonly"],
    });

    const sheets = google.sheets({ version: "v4", auth });
    const res = await sheets.spreadsheets.values.get({
      spreadsheetId: SPREADSHEET_ID,
      range,
    });

    const values = res.data.values || [];
    if (values.length === 0) return NextResponse.json({ headers: [], rows: [] });

    const headers = values[0] as string[];
    const rows = values.slice(1).filter((r) => r.some((c) => c !== "" && c !== undefined));

    return NextResponse.json({ headers, rows });
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
