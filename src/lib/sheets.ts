import { google } from "googleapis";
import type { InvoiceRow, CustomerDSO } from "./stripe";

const INR_PER_USD = 95;
const EUR_PER_USD = 1.17;

function toUsd(amount: number, currency: string): number {
  const c = (currency ?? "").toUpperCase();
  if (c === "INR") return amount / INR_PER_USD;
  if (c === "EUR") return amount * EUR_PER_USD;
  return amount;
}

function getAuth() {
  const jsonEnv = process.env.GOOGLE_SERVICE_ACCOUNT_JSON;
  if (jsonEnv) {
    const creds = JSON.parse(jsonEnv);
    return new google.auth.JWT(creds.client_email, undefined, creds.private_key, ["https://www.googleapis.com/auth/spreadsheets"]);
  }
  const email = process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
  const rawKey = process.env.GOOGLE_PRIVATE_KEY;
  if (!email || !rawKey) throw new Error("Set GOOGLE_SERVICE_ACCOUNT_JSON or GOOGLE_SERVICE_ACCOUNT_EMAIL + GOOGLE_PRIVATE_KEY.");
  return new google.auth.JWT(email, undefined, rawKey.replace(/\\n/g, "\n"), ["https://www.googleapis.com/auth/spreadsheets"]);
}

export interface CustomerMeta { customer_name_sheet: string; domain: string; status: string; business: string; cs_email: string; onboarding_date: string | null; }
export type CustomerMetaMap = Map<string, CustomerMeta>;

function findCol(headers: string[], aliases: string[]): number {
  return headers.findIndex(h => aliases.some(a => h.includes(a)));
}

/** Parses a sheet cell into an ISO "YYYY-MM-DD" date, tolerant of common formats
 *  (Google Sheets date strings, "3/15/2026", "2026-03-15", "March 15, 2026", etc). */
function parseSheetDate(raw: string): string | null {
  if (!raw) return null;
  const d = new Date(raw);
  if (isNaN(d.getTime())) return null;
  return d.toISOString().split("T")[0];
}

export async function readCustomerMetadata(): Promise<CustomerMetaMap> {
  const sheetId = process.env.GOOGLE_BIZ_SHEET_ID ?? process.env.GOOGLE_SHEET_ID;
  if (!sheetId) throw new Error("Missing GOOGLE_SHEET_ID env var.");
  const tabName = process.env.GOOGLE_BIZ_TAB_NAME ?? "Customer Domain Name";
  const auth = getAuth();
  const sheets = google.sheets({ version: "v4", auth });
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: sheetId, range: tabName });
  const rows = res.data.values ?? [];
  if (rows.length < 2) return new Map();
  const headers = rows[0].map((h: string) => String(h).toLowerCase().trim());
  const nameCol   = findCol(headers, ["customer name"]);
  const idCol     = findCol(headers, ["stripe customer id", "customer id", "stripe id"]);
  const domainCol = findCol(headers, ["domain"]);
  const statusCol = findCol(headers, ["status"]);
  const bizCol    = findCol(headers, ["business"]);
  const csCol     = findCol(headers, ["cs name", "cs email"]);
  const onboardCol = findCol(headers, ["onboarding call date", "onboarding date", "onboarding"]);
  if (idCol === -1) { console.warn("[readCustomerMetadata] No customer-ID column found."); return new Map(); }
  const map: CustomerMetaMap = new Map();
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const custId = String(row[idCol] ?? "").trim();
    if (!custId) continue;
    const raw = (c: number) => c >= 0 ? String(row[c] ?? "").trim() : "";
    const clean = (v: string) => ["#N/A","N/A","#VALUE!","#REF!"].includes(v) ? "" : v;
    // Untagged Business defaults to "AI Agents" so every tab (Outstanding, Ledger, Plan Changes) shows a consistent value.
    const business = clean(raw(bizCol)) || "AI Agents";
    const onboarding_date = parseSheetDate(clean(raw(onboardCol)));
    map.set(custId, { customer_name_sheet: clean(raw(nameCol)), domain: clean(raw(domainCol)), status: clean(raw(statusCol)), business, cs_email: clean(raw(csCol)), onboarding_date });
  }
  return map;
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
async function ensureTabExists(sheets: any, sheetId: string, tabName: string) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId: sheetId });
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const exists = (meta.data.sheets ?? []).some((s: any) => s.properties?.title === tabName);
  if (!exists) {
    await sheets.spreadsheets.batchUpdate({ spreadsheetId: sheetId, requestBody: { requests: [{ addSheet: { properties: { title: tabName } } }] } });
  }
}

// ── Plan snapshot & change-log persistence (for upgrade/downgrade tracking) ────
// Vercel functions are stateless between invocations, so the "last known plan"
// per customer is persisted in a Google Sheet tab and diffed against on each check.
export interface PlanSnapshotRow {
  customer_id: string;
  account: string;
  currency: string;
  plan_value: number;
  price_ids: string;
  plan_summary: string;
  checked_at: string;
}

export interface PlanChangeRow {
  detected_at: string;
  customer_id: string;
  account: string;
  customer_name: string;
  domain: string;
  business: string;
  cs_email: string;
  /** "Upgrade" | "Downgrade" | "Currency Switch" (currency switches are excluded from up/down totals) */
  change_type: string;
  previous_value: number;
  new_value: number;
  previous_currency: string;
  new_currency: string;
  previous_plan: string;
  new_plan: string;
}

const SNAPSHOT_TAB = "Plan Snapshots";
const CHANGES_TAB  = "Plan Changes";
const SNAPSHOT_HEADERS = ["Customer ID","Account","Currency","Plan Value","Price IDs","Plan Summary","Checked At"];
const CHANGES_HEADERS  = ["Detected At","Customer ID","Account","Customer Name","Domain","Business","CS Owner","Change Type","Previous Value","New Value","Previous Currency","New Currency","Previous Plan","New Plan"];

function planSheetId(): string {
  const sheetId = process.env.GOOGLE_EXPORT_SHEET_ID ?? process.env.GOOGLE_SHEET_ID;
  if (!sheetId) throw new Error("Missing GOOGLE_EXPORT_SHEET_ID or GOOGLE_SHEET_ID env var.");
  return sheetId;
}

export async function readPlanSnapshots(): Promise<Map<string, PlanSnapshotRow>> {
  const sheetId = planSheetId();
  const auth = getAuth();
  const sheets = google.sheets({ version: "v4", auth });
  const map = new Map<string, PlanSnapshotRow>();
  let rows: string[][];
  try {
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: sheetId, range: SNAPSHOT_TAB });
    rows = (res.data.values ?? []) as string[][];
  } catch {
    // Tab doesn't exist yet — treat as no prior snapshot (first run).
    return map;
  }
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r?.[0]) continue;
    const row: PlanSnapshotRow = {
      customer_id: String(r[0] ?? ""), account: String(r[1] ?? ""), currency: String(r[2] ?? ""),
      plan_value: parseFloat(r[3] ?? "0") || 0, price_ids: String(r[4] ?? ""), plan_summary: String(r[5] ?? ""),
      checked_at: String(r[6] ?? ""),
    };
    map.set(`${row.account}::${row.customer_id}`, row);
  }
  return map;
}

export async function writePlanSnapshots(rows: PlanSnapshotRow[]): Promise<void> {
  const sheetId = planSheetId();
  const auth = getAuth();
  const sheets = google.sheets({ version: "v4", auth });
  await ensureTabExists(sheets, sheetId, SNAPSHOT_TAB);
  const values = [SNAPSHOT_HEADERS, ...rows.map(r => [r.customer_id, r.account, r.currency, r.plan_value, r.price_ids, r.plan_summary, r.checked_at])];
  await sheets.spreadsheets.values.clear({ spreadsheetId: sheetId, range: SNAPSHOT_TAB });
  await sheets.spreadsheets.values.update({ spreadsheetId: sheetId, range: `${SNAPSHOT_TAB}!A1`, valueInputOption: "USER_ENTERED", requestBody: { values } });
}

export async function appendPlanChanges(rows: PlanChangeRow[]): Promise<void> {
  if (!rows.length) return;
  const sheetId = planSheetId();
  const auth = getAuth();
  const sheets = google.sheets({ version: "v4", auth });
  await ensureTabExists(sheets, sheetId, CHANGES_TAB);
  const existing = await sheets.spreadsheets.values.get({ spreadsheetId: sheetId, range: CHANGES_TAB }).catch(() => null);
  const needsHeader = !existing?.data.values || existing.data.values.length === 0;
  const values = rows.map(r => [
    r.detected_at, r.customer_id, r.account, r.customer_name, r.domain, r.business, r.cs_email,
    r.change_type, r.previous_value, r.new_value, r.previous_currency, r.new_currency, r.previous_plan, r.new_plan,
  ]);
  if (needsHeader) {
    await sheets.spreadsheets.values.update({ spreadsheetId: sheetId, range: `${CHANGES_TAB}!A1`, valueInputOption: "USER_ENTERED", requestBody: { values: [CHANGES_HEADERS, ...values] } });
  } else {
    await sheets.spreadsheets.values.append({ spreadsheetId: sheetId, range: CHANGES_TAB, valueInputOption: "USER_ENTERED", insertDataOption: "INSERT_ROWS", requestBody: { values } });
  }
}

export async function readPlanChanges(): Promise<PlanChangeRow[]> {
  const sheetId = planSheetId();
  const auth = getAuth();
  const sheets = google.sheets({ version: "v4", auth });
  let rows: string[][];
  try {
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: sheetId, range: CHANGES_TAB });
    rows = (res.data.values ?? []) as string[][];
  } catch {
    return [];
  }
  const out: PlanChangeRow[] = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r?.[1]) continue;
    out.push({
      detected_at: String(r[0] ?? ""), customer_id: String(r[1] ?? ""), account: String(r[2] ?? ""),
      customer_name: String(r[3] ?? ""), domain: String(r[4] ?? ""), business: String(r[5] ?? ""), cs_email: String(r[6] ?? ""),
      change_type: String(r[7] ?? ""), previous_value: parseFloat(r[8] ?? "0") || 0, new_value: parseFloat(r[9] ?? "0") || 0,
      previous_currency: String(r[10] ?? ""), new_currency: String(r[11] ?? ""), previous_plan: String(r[12] ?? ""), new_plan: String(r[13] ?? ""),
    });
  }
  // Most recent first
  out.sort((a, b) => b.detected_at.localeCompare(a.detected_at));
  return out;
}

export async function exportToSheets(invoices: InvoiceRow[], dso: CustomerDSO[]): Promise<{ url: string }> {
  const sheetId = process.env.GOOGLE_EXPORT_SHEET_ID ?? process.env.GOOGLE_SHEET_ID;
  if (!sheetId) throw new Error("Missing GOOGLE_EXPORT_SHEET_ID env var.");
  const auth = getAuth();
  const sheets = google.sheets({ version: "v4", auth });
  const TAB = "Outstanding Invoices";
  await ensureTabExists(sheets, sheetId, TAB);

  const dsoLookup = new Map<string, { dso_days: number; invoice_count: number }>();
  for (const d of dso) {
    dsoLookup.set(`${d.customer_id}::${d.account}`, { dso_days: d.invoice_count * 30, invoice_count: d.invoice_count });
  }

  interface CustRow { customer_name:string; customer_email:string; domain:string; customer_status:string; business:string; cs_email:string; account:string; b0_30:number; b31_60:number; b61_90:number; b90_180:number; b180plus:number; total:number; invoice_count:number; dso_days:number; }
  const custMap = new Map<string, CustRow>();
  for (const inv of invoices) {
    const usd = toUsd(inv.amount_due, inv.currency);
    const key = `${inv.customer_id}::${inv.account}`;
    if (!custMap.has(key)) {
      const d = dsoLookup.get(key) ?? { dso_days: 0, invoice_count: 0 };
      custMap.set(key, { customer_name: inv.customer_name, customer_email: inv.customer_email, domain: inv.domain ?? "", customer_status: inv.customer_status ?? "", business: inv.business ?? "", cs_email: inv.cs_email ?? "", account: inv.account, b0_30:0, b31_60:0, b61_90:0, b90_180:0, b180plus:0, total:0, invoice_count: d.invoice_count, dso_days: d.dso_days });
    }
    const c = custMap.get(key)!;
    c.total += usd;
    if (inv.aging_bucket === "0-30") c.b0_30 += usd;
    else if (inv.aging_bucket === "31-60") c.b31_60 += usd;
    else if (inv.aging_bucket === "61-90") c.b61_90 += usd;
    else if (inv.aging_bucket === "90-180") c.b90_180 += usd;
      else c.b180plus += usd;
  }

  const rows = Array.from(custMap.values()).sort((a, b) => b.total - a.total);
  const fmt = (n: number) => Math.round(n * 100) / 100;
  const headers = ["Domain","Account Name","Email","Region","Status","Business","CS Owner","0-30 Days (USD)","31-60 Days (USD)","61-90 Days (USD)","90-180 Days (USD)","180+ Days (USD)","Total Outstanding (USD)","DSO (Days)","Invoice Count"];
  const dataRows = rows.map(r => [r.domain, r.customer_name, r.customer_email, r.account, r.customer_status, r.business, r.cs_email, fmt(r.b0_30), fmt(r.b31_60), fmt(r.b61_90), fmt(r.b90_180), fmt(r.b180plus), fmt(r.total), r.dso_days, r.invoice_count]);
  const tot = rows.reduce((a,r) => ({ b0_30:a.b0_30+r.b0_30, b31_60:a.b31_60+r.b31_60, b61_90:a.b61_90+r.b61_90, b90_180:a.b90_180+r.b90_180, b180plus:a.b180plus+r.b180plus, total:a.total+r.total }), {b0_30:0,b31_60:0,b61_90:0,b90_180:0,b180plus:0,total:0});
  const totalsRow = ["TOTAL","","","","","","",fmt(tot.b0_30),fmt(tot.b31_60),fmt(tot.b61_90),fmt(tot.b90_180),fmt(tot.b180plus),fmt(tot.total),"",""];
  const timestamp = new Date().toISOString().replace("T"," ").slice(0,19);
  const allValues = [
    [`Last updated: ${timestamp}`, ...Array(headers.length-1).fill("")],
    Array(headers.length).fill(""),
    headers,
    ...dataRows,
    totalsRow,
];
  // Get numeric sheet tab ID and unmerge header rows before writing
  const spreadsheetMeta = await sheets.spreadsheets.get({ spreadsheetId: sheetId });
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const tabMeta = (spreadsheetMeta.data.sheets ?? []).find((s: any) => s.properties?.title === TAB);
  const tabSheetId = tabMeta?.properties?.sheetId ?? 0;
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: sheetId,
    requestBody: { requests: [{ unmergeCells: { range: { sheetId: tabSheetId, startRowIndex: 0, endRowIndex: 3, startColumnIndex: 0, endColumnIndex: 20 } } }] }
  });
    await sheets.spreadsheets.values.clear({ spreadsheetId: sheetId, range: TAB });
  await sheets.spreadsheets.values.update({ spreadsheetId: sheetId, range: `${TAB}!A1`, valueInputOption: "USER_ENTERED", requestBody: { values: allValues } });
  // Re-apply formatting after every write so it survives all refreshes
  await formatOutstandingInvoicesTab(sheets, sheetId as string, tabSheetId, dataRows.length);
  return { url: `https://docs.google.com/spreadsheets/d/${sheetId}` };
}

async function formatOutstandingInvoicesTab(
  sheets: any,
  spreadsheetId: string,
  tabSheetId: number,
  dataRowCount: number
): Promise<void> {
  const meta = await sheets.spreadsheets.get({
    spreadsheetId,
    fields: "sheets.bandedRanges,sheets.properties"
  });
  const sheetMeta = (meta.data.sheets ?? []).find(
    (s: any) => s.properties?.sheetId === tabSheetId
  );
  const bandedRangeIds: number[] = (sheetMeta?.bandedRanges ?? []).map(
    (b: any) => b.bandedRangeId
  );

  const darkNavy   = { red: 0.102, green: 0.153, blue: 0.267 };
  const white      = { red: 1, green: 1, blue: 1 };
  const lightGray  = { red: 0.937, green: 0.937, blue: 0.937 };
  const lightBlue1 = { red: 0.961, green: 0.973, blue: 0.992 };
  const lightBlue2 = { red: 0.941, green: 0.957, blue: 0.984 };
  const subtotalBlue = { red: 0.824, green: 0.886, blue: 0.957 };

  const requests: any[] = [];

  for (const id of bandedRangeIds) {
    requests.push({ deleteBanding: { bandedRangeId: id } });
  }

  requests.push({
    repeatCell: {
      range: { sheetId: tabSheetId, startRowIndex: 0, endRowIndex: 1 },
      cell: {
        userEnteredFormat: {
          backgroundColor: lightGray,
          textFormat: { italic: true, foregroundColor: { red: 0.4, green: 0.4, blue: 0.4 }, fontSize: 9 }
        }
      },
      fields: "userEnteredFormat"
    }
  });

  requests.push({
    repeatCell: {
      range: { sheetId: tabSheetId, startRowIndex: 2, endRowIndex: 3 },
      cell: {
        userEnteredFormat: {
          backgroundColor: darkNavy,
          textFormat: { bold: true, foregroundColor: white, fontSize: 10 },
          horizontalAlignment: "LEFT",
          verticalAlignment: "MIDDLE"
        }
      },
      fields: "userEnteredFormat"
    }
  });

  const bandEndRow = 3 + dataRowCount; // stop banding before totals row
  requests.push({
    addBanding: {
      bandedRange: {
        range: { sheetId: tabSheetId, startRowIndex: 3, endRowIndex: bandEndRow },
        rowProperties: {
          firstBandColorStyle: { rgbColor: lightBlue1 },
          secondBandColorStyle: { rgbColor: lightBlue2 }
        }
      }
    }
  });

  const totalsRowIndex = 3 + dataRowCount;
  requests.push({
    repeatCell: {
      range: { sheetId: tabSheetId, startRowIndex: totalsRowIndex, endRowIndex: totalsRowIndex + 1 },
      cell: {
        userEnteredFormat: {
          backgroundColor: subtotalBlue,
          textFormat: { bold: true, foregroundColor: darkNavy, fontSize: 10 },
          horizontalAlignment: "LEFT",
          verticalAlignment: "MIDDLE"
        }
      },
      fields: "userEnteredFormat"
    }
  });

  requests.push({
    updateSheetProperties: {
      properties: { sheetId: tabSheetId, gridProperties: { frozenRowCount: 3 } },
      fields: "gridProperties.frozenRowCount"
    }
  });

  requests.push({
    updateDimensionProperties: {
      range: { sheetId: tabSheetId, dimension: "ROWS", startIndex: 0, endIndex: totalsRowIndex + 2 },
      properties: { pixelSize: 28 },
      fields: "pixelSize"
    }
  });

  const colWidths = [220, 220, 180, 100, 110, 110, 180, 120, 120, 120, 120, 120, 140, 90, 100];
  for (let i = 0; i < colWidths.length; i++) {
    requests.push({
      updateDimensionProperties: {
        range: { sheetId: tabSheetId, dimension: "COLUMNS", startIndex: i, endIndex: i + 1 },
        properties: { pixelSize: colWidths[i] },
        fields: "pixelSize"
      }
    });
  }

  if (requests.length > 0) {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: { requests }
    });
  }
}

export interface OnboardingInitialSubInfo {
  initialSub: number; // USD per month (from onboarding tracker col 23)
  csm: string;
  customerName: string;
  status: string;
}

/**
 * Reads the onboarding tracker sheet and returns domain → initial subscription info.
 * The initial subscription is the contractual amount the customer signed up for (USD/month).
 * Column layout: A(0)=Domain, C(2)=Status, X(23)=Initial Subscription Package/Month
 */
export async function readOnboardingInitialSubs(): Promise<Map<string, OnboardingInitialSubInfo>> {
  const sheetId =
    process.env.ONBOARDING_SHEET_ID ?? "1zeAH1yO0FG5U-27rKnqkOvEJrozBmX95yCicAHr-008";
  const auth = getAuth();
  const sheets = google.sheets({ version: "v4", auth });

  let rows: string[][];
  try {
    const res = await sheets.spreadsheets.values.get({
      spreadsheetId: sheetId,
      range: "A1:Z500",
    });
    rows = (res.data.values ?? []) as string[][];
  } catch {
    return new Map();
  }

  if (rows.length < 2) return new Map();

  const headers = rows[0].map((h: string) => String(h).toLowerCase().trim());
  const domainCol = 0; // A: Domain Name
  const statusCol = 2; // C: Status
  const csmCol = findCol(headers, ["cs name", "cs email", "csm", "account manager"]);
  const nameCol = findCol(headers, ["customer name", "business name", "company name"]);
  const initialSubCol = 23; // X: Initial Subscription Package/Month

  const map = new Map<string, OnboardingInitialSubInfo>();

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const rawDomain = String(row[domainCol] ?? "").trim().toLowerCase();
    if (!rawDomain || rawDomain === "domain name" || rawDomain === "domain") continue;

    const rawSub = String(row[initialSubCol] ?? "").replace(/[$,\s]/g, "");
    const initialSub = parseFloat(rawSub);
    if (!initialSub || isNaN(initialSub) || initialSub <= 0) continue;

    const status = String(row[statusCol] ?? "").trim();
    const csm = csmCol >= 0 ? String(row[csmCol] ?? "").trim() : "";
    const customerName = nameCol >= 0 ? String(row[nameCol] ?? "").trim() : "";

    if (!map.has(rawDomain)) {
      map.set(rawDomain, { initialSub, csm, customerName, status });
    }
  }

  return map;
}

// ── Trackers export (one sheet tab per tracker classification) ──────────────
export async function exportTrackersToSheets(
  customers: import("./stripe").CustomerClassification[]
): Promise<{ url: string; tabs: Record<string, number> }> {
  const sheetId = process.env.GOOGLE_EXPORT_SHEET_ID ?? process.env.GOOGLE_SHEET_ID;
  if (!sheetId) throw new Error("Missing GOOGLE_EXPORT_SHEET_ID env var.");
  const auth = getAuth();
  const sheets = google.sheets({ version: "v4", auth });
  type Cust = import("./stripe").CustomerClassification;
  const headers = ["Domain","Customer","CS Owner","Account","Subscription","Paid Invoices","Initial Sub/Month (USD)","Current Sub/Month (USD)","Increase %","Outstanding (USD)","0-30 D","31-60 D","61-90 D","91-180 D","180+ D"];
  const defs: Array<[string, (c: Cust) => boolean]> = [
    ["Tracker - Upsells Pending", c => c.classification === "upsell"],
    ["Tracker - Onboarding Drop-offs", c => c.classification === "podo"],
    ["Tracker - Active 3+", c => c.classification === "active3plus"],
    ["Tracker - New (under 3 paid)", c => c.classification === "new"],
    ["Tracker - Inactive Churned", c => c.classification === "churned"],
["Tracker - Not in Onboarding Tracker", c => c.classification === "unmapped"],
    ["Tracker - Consolidated", () => true],
  ];
  const timestamp = new Date().toISOString().replace("T", " ").slice(0, 19);
  const tabs: Record<string, number> = {};
  for (const [tab, pred] of defs) {
    const rows = customers
      .filter(pred)
      .sort((a, b) => (a.cs_email || "~").localeCompare(b.cs_email || "~") || b.outstanding_total_usd - a.outstanding_total_usd);
    const data = rows.map(c => [
      c.domain || c.customer_name, c.customer_name, c.cs_email, c.account,
      c.subscription_active ? "Active" : "Inactive", c.paid_invoice_count,
      c.initial_plan_usd > 0 ? c.initial_plan_usd : "", c.current_plan_usd > 0 ? c.current_plan_usd : "",
      c.initial_plan_usd > 0 ? "+" + Math.round((c.current_plan_usd / c.initial_plan_usd - 1) * 100) + "%" : "",
      c.outstanding_total_usd, c.d0_30, c.d31_60, c.d61_90, c.d91_180, c.d180plus,
    ]);
    const sum = (f: (c: Cust) => number) => rows.reduce((s, c) => s + f(c), 0);
    const totals = ["TOTAL", rows.length + " customers", "", "", "", "", "", "", "", sum(c => c.outstanding_total_usd), sum(c => c.d0_30), sum(c => c.d31_60), sum(c => c.d61_90), sum(c => c.d91_180), sum(c => c.d180plus)];
    await ensureTabExists(sheets, sheetId, tab);
    await sheets.spreadsheets.values.clear({ spreadsheetId: sheetId, range: tab });
    await sheets.spreadsheets.values.update({
      spreadsheetId: sheetId, range: `${tab}!A1`, valueInputOption: "USER_ENTERED",
      requestBody: { values: [[`Last updated: ${timestamp}`], [], headers, ...data, totals] },
    });
    tabs[tab] = rows.length;
  }
  return { url: `https://docs.google.com/spreadsheets/d/${sheetId}`, tabs };
}

// ── Shared tracker cache (hidden tab in the export sheet) ───────────────────
// Lets every serverless instance read the classified tracker data in ~2s instead of re-pulling Stripe.
const TRACKER_CACHE_TAB = "_tracker_cache";
const TRACKER_CACHE_VERSION = "v7";

export async function readTrackerCache(): Promise<{ customers: import("./stripe").CustomerClassification[]; ts: number } | null> {
  const sheetId = process.env.GOOGLE_EXPORT_SHEET_ID ?? process.env.GOOGLE_SHEET_ID;
  if (!sheetId) return null;
  const sheets = google.sheets({ version: "v4", auth: getAuth() });
  try {
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: sheetId, range: `${TRACKER_CACHE_TAB}!A:A` });
    const rows = (res.data.values ?? []) as string[][];
    if (rows.length < 2) return null;
    const [ver, tsStr] = String(rows[0][0] ?? "").split("|");
    const ts = Number(tsStr);
    if (ver !== TRACKER_CACHE_VERSION || !ts) return null;
    const json = rows.slice(1).map(r => r[0] ?? "").join("");
    return { customers: JSON.parse(json), ts };
  } catch {
    return null;
  }
}

export async function writeTrackerCache(customers: import("./stripe").CustomerClassification[]): Promise<void> {
  const sheetId = process.env.GOOGLE_EXPORT_SHEET_ID ?? process.env.GOOGLE_SHEET_ID;
  if (!sheetId) return;
  const sheets = google.sheets({ version: "v4", auth: getAuth() });
  await ensureTabExists(sheets, sheetId, TRACKER_CACHE_TAB);
  const json = JSON.stringify(customers);
  const values: string[][] = [[`${TRACKER_CACHE_VERSION}|${Date.now()}`]];
  for (let i = 0; i < json.length; i += 40000) values.push([json.slice(i, i + 40000)]);
  await sheets.spreadsheets.values.clear({ spreadsheetId: sheetId, range: `${TRACKER_CACHE_TAB}!A:A` });
  await sheets.spreadsheets.values.update({
    spreadsheetId: sheetId, range: `${TRACKER_CACHE_TAB}!A1`, valueInputOption: "RAW",
    requestBody: { values },
  });
}


// ── Churn form (Plan Changes tracker › Churned tab) ─────────────────────────
// A domain listed there has filled the churn form, so the customer is treated as inactive
// even if it was billed upfront or has no subscription.
export function normDomain(d: string): string {
  return (d ?? "").toLowerCase().trim().replace(/^https?:\/\//, "").replace(/^www\./, "").replace(/\/.*$/, "");
}

export async function readChurnFormDomains(): Promise<Set<string>> {
  const out = new Set<string>();
  const sheetId = process.env.GOOGLE_CHURN_SHEET_ID ?? "11XUP_w6GCosTPhVKlg8VjLNSNUGGCqAm7UrDsoqmSgM";
  try {
    const sheets = google.sheets({ version: "v4", auth: getAuth() });
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: sheetId, range: "Churned!A3:A1000" });
    for (const r of (res.data.values ?? []) as string[][]) {
      const d = normDomain(String(r[0] ?? ""));
      if (d) out.add(d);
    }
  } catch (e) {
    console.warn("[readChurnFormDomains] could not read the churn tracker sheet:", e);
  }
  return out;
}


// ── Customer status from the Onboarding Tracker (fallback when the Customer Domain sheet has none) ──
export async function readOnboardingStatuses(): Promise<{ byId: Map<string, string>; byDomain: Map<string, string> }> {
  const byId = new Map<string, string>();
  const byDomain = new Map<string, string>();
  const sheetId = process.env.GOOGLE_ONBOARDING_SHEET_ID ?? "1zeAH1yO0FG5U-27rKnqkOvEJrozBmX95yCicAHr-008";
  try {
    const sheets = google.sheets({ version: "v4", auth: getAuth() });
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: sheetId, range: "'Onboarding Tracker'!A1:X1500" });
    const rows = (res.data.values ?? []) as string[][];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      const status = String(r[2] ?? "").trim();
      if (!status) continue;
      const id = String(r[22] ?? "").trim();
      const dom = normDomain(String(r[0] ?? ""));
      if (id) byId.set(id, status);
      if (dom) byDomain.set(dom, status);
    }
  } catch (e) {
    console.warn("[readOnboardingStatuses] could not read the onboarding tracker:", e);
  }
  return { byId, byDomain };
}


// ── Upsell / Churn tracker (Plan Changes tracker sheet): Churned, PODO, Upsells, Downgrades tabs ──
// Each map is keyed by Stripe customer ID and by normalised domain; the value is the month / effective date filed.
export interface PlanTracker { churn: Map<string, string>; podo: Map<string, string>; upsell: Map<string, string>; downgrade: Map<string, string>; }

export async function readPlanChangesTracker(): Promise<PlanTracker> {
  const out: PlanTracker = { churn: new Map(), podo: new Map(), upsell: new Map(), downgrade: new Map() };
  // Source of truth: the "Upsell/churn pipeline" form-response sheet, tab "Final State".
  const sheetId = process.env.GOOGLE_CHURN_SHEET_ID ?? "1TM5z8qv5vttBGPgC4kI2gPN-ONavt7iOXmVNHpt4GOw";
  try {
    const sheets = google.sheets({ version: "v4", auth: getAuth() });
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: sheetId, range: "'Final State'!A2:P5000" });
    const rows = (res.data.values ?? []) as string[][];
    type Ev = { kind: string; ts: number; date: string };
    const byKey = new Map<string, Ev[]>();
    for (const r of rows) {
      const status = String(r[15] ?? "").toLowerCase();
      if (status.includes("duplicate")) continue;
      const type = String(r[4] ?? "").trim().toLowerCase();
      const custStatus = String(r[13] ?? "").toLowerCase();
      let kind = "";
      if (type === "upsell") kind = "upsell";
      else if (type === "downgrade") kind = "downgrade";
      else if (type === "podo") kind = "podo";
      else if (type === "churn") kind = custStatus.includes("drop off") ? "podo" : "churn";
      else if (type === "reactivation") kind = "reactivation";
      if (!kind) continue;
      const dRaw = String(r[8] ?? "").trim();
      const dt = new Date(dRaw);
      const ts = isNaN(dt.getTime()) ? 0 : dt.getTime();
      const date = ts ? dt.toISOString().split("T")[0] : (dRaw || "filed");
      const keys: string[] = [];
      const d = normDomain(String(r[2] ?? ""));
      if (d) keys.push(d);
      const id = String(r[10] ?? "").trim();
      if (id.startsWith("cus_") && !id.toLowerCase().endsWith("_dummy")) keys.push(id);
      for (const k of keys) { const a = byKey.get(k) ?? []; a.push({ kind, ts, date }); byKey.set(k, a); }
    }
    for (const [k, evs] of byKey) {
      const latest = (kinds: string[]) => evs.filter(e => kinds.includes(e.kind)).sort((a, b) => b.ts - a.ts)[0];
      const up = latest(["upsell"]); if (up) out.upsell.set(k, up.date);
      const dn = latest(["downgrade"]); if (dn) out.downgrade.set(k, dn.date);
      const back = latest(["upsell", "reactivation"]);
      const ch = latest(["churn"]); const po = latest(["podo"]);
      // A churn / PODO counts only if it is the customer's most recent such event (a later reactivation or upsell reverses it).
      if (ch && (!back || ch.ts >= back.ts)) out.churn.set(k, ch.date);
      if (po && (!back || po.ts >= back.ts)) out.podo.set(k, po.date);
    }
  } catch (e) {
    console.warn("[readPlanChangesTracker] could not read the Upsell/Churn pipeline sheet:", e);
  }
  return out;
}


export interface OnboardingRosterRow {
  domain: string;
  ae: string;
  cs: string;
  status: string;
  onboardingDate: string;
  stripeIds: string[];
  initialSub: number;
  lockIn: string;
}

/**
 * Every row of the Onboarding Tracker (all statuses), with the AE and CS names, the tracker status and the Stripe customer IDs.
 * Column layout: A Domain, B AE Name, C Status, D Onboarding Call Date, F CS Name, W Stripe Customer ID, X Initial Subscription/Month.
 */
export async function readOnboardingRoster(): Promise<OnboardingRosterRow[]> {
  const sheetId =
    process.env.ONBOARDING_SHEET_ID ?? "1zeAH1yO0FG5U-27rKnqkOvEJrozBmX95yCicAHr-008";
  const auth = getAuth();
  const sheets = google.sheets({ version: "v4", auth });
  let rows: string[][];
  try {
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: sheetId, range: "A1:AD2000" });
    rows = (res.data.values ?? []) as string[][];
  } catch {
    return [];
  }
  if (rows.length < 2) return [];
  const headers = rows[0].map((h: string) => String(h).toLowerCase().trim());
  const pick = (names: string[], fallback: number) => {
    const i = findCol(headers, names);
    return i >= 0 ? i : fallback;
  };
  const aeCol = pick(["ae name", "ae"], 1);
  const statusCol = 2;
  const dateCol = pick(["onboarding call date"], 3);
  const csCol = pick(["cs name", "cs email", "csm"], 5);
  const idCol = pick(["stripe customer id"], 22);
  const subCol = 23;
  const lockCol = pick(["lock-in (months)", "lock-in"], 29);
  const out: OnboardingRosterRow[] = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const domain = String(r[0] ?? "").trim();
    if (!domain || domain.toLowerCase() === "domain name" || domain.toLowerCase() === "domain") continue;
    const sub = parseFloat(String(r[subCol] ?? "").replace(/[$,\s]/g, ""));
    out.push({
      domain,
      ae: String(r[aeCol] ?? "").trim(),
      cs: String(r[csCol] ?? "").trim(),
      status: String(r[statusCol] ?? "").trim(),
      onboardingDate: String(r[dateCol] ?? "").trim(),
      stripeIds: String(r[idCol] ?? "").split(/[\s,;]+/).map(x => x.trim()).filter(x => x.startsWith("cus_")),
      initialSub: isNaN(sub) ? 0 : sub,
      lockIn: String(r[lockCol] ?? "").trim(),
    });
  }
  return out;
}
