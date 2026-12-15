import { NextRequest, NextResponse } from "next/server";
import { readCustomerMetadata, readOnboardingInitialSubs } from "@/lib/sheets";
import { getOutstandingWithClassification, CustomerClassification } from "@/lib/stripe";

// ── Stale-while-revalidate cache (24-hour TTL) ─────────────────────────────
// Serves stale data instantly; refreshes in background when TTL expires.
// User never waits after cold start. Data refreshes once per day from Stripe.
interface CacheEntry { customers: CustomerClassification[]; ts: number; }
let _cache: CacheEntry | null = null;
let _refreshing = false;
const CACHE_TTL_MS = 24 * 60 * 60 * 1000; // 24 hours

async function _fetchFresh(): Promise<CustomerClassification[]> {
  const [metaMap, initialSubMap] = await Promise.all([
    readCustomerMetadata(),
    readOnboardingInitialSubs(),
  ]);
  const customers = await getOutstandingWithClassification(metaMap, initialSubMap);
  _cache = { customers, ts: Date.now() };
  return customers;
}

async function getCustomers(): Promise<CustomerClassification[]> {
  if (!_cache) return _fetchFresh(); // cold start — must wait once
  if (Date.now() - _cache.ts > CACHE_TTL_MS && !_refreshing) {
    _refreshing = true;
    _fetchFresh().finally(() => { _refreshing = false; }); // background — don't await
  }
  return _cache.customers; // always instant after cold start
}

// Call this from the "Refresh from Stripe" button endpoint to force a cache bust
async function bustCache() { _cache = null; _refreshing = false; }
// ────────────────────────────────────────────────────────────────────────────

const HEADERS_BASE = [
  "Domain", "Customer", "CS Owner", "Account",
  "Subscription", "Paid Invoices", "Outstanding ($)",
  "0–30 D", "31–60 D", "61–90 D", "91–180 D", "180+ D",
];

const HEADERS_UPSELL = [
  "Domain", "Customer", "CS Owner", "Account",
  "Initial Sub/Month ($)", "Current Sub/Month ($)", "Increase %",
  "Outstanding ($)", "0–30 D", "31–60 D", "61–90 D", "91–180 D", "180+ D",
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
  ];
}

export async function GET(req: NextRequest) {
  try {
    const tab = req.nextUrl.searchParams.get("tab") || "consolidated";
    const domainFilter = req.nextUrl.searchParams.get("domain")?.toLowerCase();

    const forceRefresh = req.nextUrl.searchParams.get("refresh") === "true";
    if (forceRefresh) { _cache = null; _refreshing = false; }

    const customers = await getCustomers();

    // Domain filter — return all tabs for customer popup
    if (domainFilter) {
      const result: Record<string, { headers: string[]; rows: string[][] }> = {};
      const tabFilters: Record<string, (c: CustomerClassification) => boolean> = {
        upsells:    c => c.classification === "upsell"      && (c.domain === domainFilter || c.customer_id === domainFilter),
        onboarding: c => c.classification === "podo"        && (c.domain === domainFilter || c.customer_id === domainFilter),
        churned:    c => c.classification === "churned"     && (c.domain === domainFilter || c.customer_id === domainFilter),
        active3plus:c => c.classification === "active3plus" && (c.domain === domainFilter || c.customer_id === domainFilter),
 new:c => c.classification === "new" && (c.domain === domainFilter || c.customer_id === domainFilter),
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
    // "consolidated" = all customers with outstanding

    const isUpsell = tab === "upsells";
    const res = NextResponse.json({
      headers: isUpsell ? HEADERS_UPSELL : HEADERS_BASE,
      rows: filtered.map(c => isUpsell ? toUpsellRow(c) : toRow(c)),
    });
    res.headers.set("Cache-Control", "s-maxage=86400, stale-while-revalidate=3600");
    return res;
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
