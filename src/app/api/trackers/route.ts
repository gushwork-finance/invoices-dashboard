import { NextRequest, NextResponse } from "next/server";
import { google } from "googleapis";
import { readCustomerMetadata, readOnboardingInitialSubs } from "@/lib/sheets";
import { getPlanSnapshots } from "@/lib/stripe";

const SPREADSHEET_ID = "1tDWKr1nD7unYiCJAu76J3Vbi-n69otfJdqAZfN7JXys";
const UPSELL_THRESHOLD = 1.05;
const INR_PER_USD = 95;

const TAB_RANGES: Record<string, string> = {
  upsells: "Upsells Pending!A3:Z500",
  onboarding: "Onboarding Drop-offs!A3:Z500",
  active3plus: "Active 3+ Invoices!A3:Z500",
  churned: "Inactive - Churned!A3:Z500",
  consolidated: "Consolidated!A3:Z500",
};

/** Auto-detect genuine upsells: current Stripe billing vs initial contract value */
async function detectGenuineUpsells(): Promise<{ headers: string[]; rows: string[][] }> {
  const metaMap = await readCustomerMetadata();
  const [snapshots, initialSubMap] = await Promise.all([
    getPlanSnapshots(metaMap),
    readOnboardingInitialSubs(),
  ]);

  const headers = [
    "Domain", "CSM", "Initial Sub/Month (USD)",
    "Current Sub/Month (USD)", "Increase %", "Plan Summary", "Account",
  ];
  const rows: string[][] = [];

  for (const snap of snapshots) {
    const domain = (snap.domain ?? "").toLowerCase().trim();
    if (!domain) continue;

    const statusLower = (snap.customer_status ?? "").toLowerCase();
    if (statusLower.includes("churn") || statusLower.includes("inactive") || statusLower.includes("dropped")) continue;

    const initialInfo = initialSubMap.get(domain);
    if (!initialInfo || !initialInfo.initialSub || initialInfo.initialSub <= 0) continue;

    const initStatusLower = (initialInfo.status ?? "").toLowerCase();
    if (initStatusLower.includes("churn") || initStatusLower.includes("inactive")) continue;

    const currentUsd = snap.currency === "INR" ? snap.plan_value / INR_PER_USD : snap.plan_value;
    const initialUsd = initialInfo.initialSub;

    if (currentUsd > initialUsd * UPSELL_THRESHOLD) {
      const increasePct = Math.round((currentUsd / initialUsd - 1) * 100);
      rows.push([
        domain,
        snap.cs_email || initialInfo.csm,
        Math.round(initialUsd).toString(),
        Math.round(currentUsd).toString(),
        "+" + increasePct + "%",
        snap.plan_summary || "",
        snap.account || "",
      ]);
    }
  }

  rows.sort((a, b) => parseInt(b[4]) - parseInt(a[4]));
  return { headers, rows };
}

export async function GET(req: NextRequest) {
  try {
    const tab = req.nextUrl.searchParams.get("tab") || "upsells";
    const domainFilter = req.nextUrl.searchParams.get("domain")?.toLowerCase();

    // Auto-detect genuine upsells from Stripe (main tab view, no domain filter)
    if (tab === "upsells" && !domainFilter) {
      const result = await detectGenuineUpsells();
      return NextResponse.json(result);
    }

    const credJson = process.env.GOOGLE_SERVICE_ACCOUNT_JSON;
    if (!credJson) return NextResponse.json({ error: "No Google credentials" }, { status: 500 });

    const auth = new google.auth.GoogleAuth({
      credentials: JSON.parse(credJson),
      scopes: ["https://www.googleapis.com/auth/spreadsheets.readonly"],
    });

    const sheets = google.sheets({ version: "v4", auth });

    // Domain filter: search all tabs from Google Sheet (for customer popup)
    if (domainFilter) {
      const result: Record<string, { headers: string[]; rows: string[][] }> = {};
      for (const [tabKey, range] of Object.entries(TAB_RANGES)) {
        const res = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range });
        const values = res.data.values || [];
        if (values.length === 0) { result[tabKey] = { headers: [], rows: [] }; continue; }
        const headers = values[0] as string[];
        const rows = values.slice(1).filter((r) => {
          if (!r.some((c) => c !== "" && c !== undefined)) return false;
          return (r[0] || "").toLowerCase() === domainFilter;
        });
        result[tabKey] = { headers, rows };
      }
      return NextResponse.json(result);
    }

    // Single tab fetch from Google Sheet
    const range = TAB_RANGES[tab];
    if (!range) return NextResponse.json({ error: "Invalid tab" }, { status: 400 });

    const res = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range });
    const values = res.data.values || [];
    if (values.length === 0) return NextResponse.json({ headers: [], rows: [] });

    const headers = values[0] as string[];
        let rows = values.slice(1).filter((r) => r.some((c) => c !== "" && c !== undefined));
        // For PODO tab: only include rows with actual Drop-off status
        if (tab === "onboarding") {
          const statusIdx = (headers as string[]).findIndex((h: string) => h.toLowerCase().includes("status"));
          rows = rows.filter((r) => {
            const status = (statusIdx >= 0 ? r[statusIdx] : r.find((c) => (c ?? "").toLowerCase().includes("drop"))) ?? "";
            return status.toLowerCase().includes("drop");
          });
        }

    return NextResponse.json({ headers, rows });
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
