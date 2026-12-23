import { NextRequest, NextResponse } from "next/server";
import { readCustomerMetadata, readOnboardingInitialSubs, readTrackerCache, writeTrackerCache, readOnboardingStatuses, readPlanChangesTracker } from "@/lib/sheets";
import { getOutstandingWithClassification, CustomerClassification } from "@/lib/stripe";

// ── Tracker cache: in-memory + shared (hidden _tracker_cache sheet tab) ────────
// Every serverless instance reads the shared copy in ~2s instead of re-pulling Stripe.
// Fresh Stripe pull happens at most once per 24h, or when Refresh is clicked (?refresh=true).
interface CacheEntry { customers: CustomerClassification[]; ts: number; }
let _cache: CacheEntry | null = null;
let _inflight: Promise<CustomerClassification[]> | null = null;
const CACHE_TTL_MS = 5 * 60 * 1000; // 5 minutes: same window as /api/invoices so O/S Customers and Trackers stay in step

async function _fetchFresh(): Promise<CustomerClassification[]> {
  if (_inflight) return _inflight; // de-dup concurrent requests on this instance
  _inflight = (async () => {
    const [metaMap, initialSubMap, onbStatus, planTracker] = await Promise.all([
      readCustomerMetadata(),
      readOnboardingInitialSubs(),
      readOnboardingStatuses(),
readPlanChangesTracker(),
]);
    const customers = await getOutstandingWithClassification(metaMap, initialSubMap, new Set<string>(), onbStatus, planTracker);
    _cache = { customers, ts: Date.now() };
    await writeTrackerCache(customers).catch((e) => console.warn("[trackers] shared cache write failed:", e));
    return customers;
  })().finally(() => { _inflight = null; });
  return _inflight;
}

async function getCustomers(): Promise<CustomerClassification[]> {
  if (_cache && Date.now() - _cache.ts <= CACHE_TTL_MS) return _cache.customers;
  const shared = await readTrackerCache().catch(() => null);
  if (shared && Date.now() - shared.ts <= CACHE_TTL_MS) {
    _cache = shared;
    return shared.customers;
  }
  return _fetchFresh();
}
// ────────────────────────────────────────────────────────────────────────────

const HEADERS_BASE = [
  "Domain", "Customer", "CS Owner", "Account",
  "Subscription", "Paid Invoices", "Outstanding ($)",
  "0–30 D", "31–60 D", "61–90 D", "91–180 D", "180+ D", "Check",
];

const HEADERS_UPSELL = [
  "Domain", "Customer", "CS Owner", "Account",
  "Initial Sub/Month ($)", "Current Sub/Month ($)", "Increase %",
  "Outstanding ($)", "0–30 D", "31–60 D", "61–90 D", "91–180 D", "180+ D", "Check",
];

function toRow(c: CustomerClassification): string[] {
  return [
    c.domain || c.customer_name,
    c.customer_name,
    c.cs_email,
    c.account,
    c.subscription_active ? "Active" : "Inactive",
    c.paid_invoice_count.toString(),
    c.outstanding_total_usd.toString(),
    c.d0_30 > 0 ? c.d0_30.toString() : "",
    c.d31_60 > 0 ? c.d31_60.toString() : "",
    c.d61_90 > 0 ? c.d61_90.toString() : "",
    c.d91_180 > 0 ? c.d91_180.toString() : "",
    c.d180plus > 0 ? c.d180plus.toString() : "",
c.check ?? "",
  ];
}

function toUpsellRow(c: CustomerClassification): string[] {
  const pct =
    c.initial_plan_usd > 0
      ? Math.round((c.current_plan_usd / c.initial_plan_usd - 1) * 100)
      : 0;
  return [
    c.domain || c.customer_name,
    c.customer_name,
    c.cs_email,
    c.account,
    c.initial_plan_usd.toString(),
    c.current_plan_usd.toString(),
    "+" + pct + "%",
    c.outstanding_total_usd.toString(),
    c.d0_30 > 0 ? c.d0_30.toString() : "",
    c.d31_60 > 0 ? c.d31_60.toString() : "",
    c.d61_90 > 0 ? c.d61_90.toString() : "",
    c.d91_180 > 0 ? c.d91_180.toString() : "",
    c.d180plus > 0 ? c.d180plus.toString() : "",
c.check ?? "",
  ];
}

export async function GET(req: NextRequest) {
  try {
    const tab = req.nextUrl.searchParams.get("tab") || "consolidated";
    const domainFilter = req.nextUrl.searchParams.get("domain")?.toLowerCase();

    const forceRefresh = req.nextUrl.searchParams.get("refresh") === "true";
    if (forceRefresh) { _cache = null; }

    const customers = forceRefresh ? await _fetchFresh() : await getCustomers();

    // Domain filter — return all tabs for customer popup
    if (domainFilter) {
      const result: Record<string, { headers: string[]; rows: string[][] }> = {};
      const tabFilters: Record<string, (c: CustomerClassification) => boolean> = {
        upsells:    c => c.classification === "upsell"      && (c.domain === domainFilter || c.customer_id === domainFilter),
        onboarding: c => c.classification === "podo"        && (c.domain === domainFilter || c.customer_id === domainFilter),
        churned:    c => c.classification === "churned"     && (c.domain === domainFilter || c.customer_id === domainFilter),
        active3plus:c => c.classification === "active3plus" && (c.domain === domainFilter || c.customer_id === domainFilter),
 new:c => c.classification === "new" && (c.domain === domainFilter || c.customer_id === domainFilter),
unmapped:c => c.classification === "unmapped" && (c.domain === domainFilter || c.customer_id === domainFilter),
        consolidated:c => c.domain === domainFilter         || c.customer_id === domainFilter,
      };
      for (const [tabKey, filterFn] of Object.entries(tabFilters)) {
        const filtered = customers.filter(filterFn);
        result[tabKey] = {
          headers: tabKey === "upsells" ? HEADERS_UPSELL : HEADERS_BASE,
          rows: filtered.map(c => tabKey === "upsells" ? toUpsellRow(c) : toRow(c)),
        };
      }
      return NextResponse.json(result);
    }

    // Single tab response
    let filtered = customers;
    if (tab === "upsells")     filtered = customers.filter(c => c.classification === "upsell");
    else if (tab === "onboarding")  filtered = customers.filter(c => c.classification === "podo");
    else if (tab === "churned")     filtered = customers.filter(c => c.classification === "churned");
    else if (tab === "active3plus") filtered = customers.filter(c => c.classification === "active3plus");
 else if (tab === "new") filtered = customers.filter(c => c.classification === "new");
else if (tab === "unmapped") filtered = customers.filter(c => c.classification === "unmapped");
    // "consolidated" = all customers with outstanding

    const isUpsell = tab === "upsells";
    const res = NextResponse.json({
      headers: isUpsell ? HEADERS_UPSELL : HEADERS_BASE,
      rows: filtered.map(c => isUpsell ? toUpsellRow(c) : toRow(c)),
rowMonths: filtered.map(c => c.by_month ?? {}),
});
    res.headers.set("Cache-Control", "no-store");
    return res;
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
