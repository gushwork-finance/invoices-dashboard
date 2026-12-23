import { NextRequest, NextResponse } from "next/server";
import {
  readCustomerMetadata,
  readOnboardingInitialSubs,
  readOnboardingStatuses,
  readOnboardingRoster,
  normDomain,
} from "@/lib/sheets";
import type { OnboardingRosterRow } from "@/lib/sheets";
import { getOutstandingWithClassification, planEvents } from "@/lib/stripe";
import type { CustomerClassification } from "@/lib/stripe";

export const dynamic = "force-dynamic";
export const maxDuration = 300;

// Plan Changes: every upsell, churn, PODO and downgrade (paid or outstanding), classified with the SAME
// rules as the Trackers tab (getOutstandingWithClassification), plus the Onboarding Tracker customers with no Stripe record.
type Tab = "upsells" | "churned" | "podo" | "downgrades" | "notinstripe";
const TABS: Tab[] = ["upsells", "churned", "podo", "downgrades", "notinstripe"];
const UPSELL_THR = 1.05;

const HEADERS = [
  "Domain", "Customer", "AE", "CS Owner", "Account",
  "Status (Onboarding Tracker)", "Status used", "Paid Invoices",
  "Initial Sub/Month ($)", "Current Sub/Month ($)", "Change %", "Outstanding ($)",
  "Onboarded On", "Event Month", "Verify",
];
const HEADERS_UPSELL = [...HEADERS.slice(0, 12), "Pending upsell ($)", ...HEADERS.slice(12)];

interface Built {
  rows: Record<Tab, string[][]>;
  counts: Record<Tab, number>;
  asOf: string;
}

const TTL_MS = 30 * 60 * 1000; // full Stripe scan is heavy, keep it for 30 min (Refresh button forces a rebuild)
let _cache: { data: Built; ts: number } | null = null;
let _inflight: Promise<Built> | null = null;

async function build(): Promise<Built> {
  const [metaMap, initialSubMap, onbStatus, roster] = await Promise.all([
    readCustomerMetadata(),
    readOnboardingInitialSubs(),
    readOnboardingStatuses(),
    readOnboardingRoster(),
  ]);
  const all = await getOutstandingWithClassification(metaMap, initialSubMap, new Set<string>(), onbStatus, undefined, true);

  const rosterById = new Map<string, OnboardingRosterRow>();
  const rosterByDomain = new Map<string, OnboardingRosterRow>();
  for (const r of roster) {
    for (const id of r.stripeIds) if (!rosterById.has(id)) rosterById.set(id, r);
    const k = normDomain(r.domain);
    if (k && !rosterByDomain.has(k)) rosterByDomain.set(k, r);
  }

  const byCust = new Map<string, CustomerClassification[]>();
  for (const c of all) {
    const a = byCust.get(c.customer_id);
    if (a) a.push(c); else byCust.set(c.customer_id, [c]);
  }

  const money = (n: number) => String(Math.round(n));
  const rows: Record<Tab, string[][]> = { upsells: [], churned: [], podo: [], downgrades: [], notinstripe: [] };
  const stripeDomains = new Set<string>();

  for (const [cid, group] of byCust) {
    const c = group.find(g => g.classification === "upsell") ?? group[0];
    const dk = normDomain(c.domain ?? "");
    if (dk) stripeDomains.add(dk);
    const totalOut = group.reduce((s, g) => s + g.outstanding_total_usd, 0);
    const rd = rosterById.get(cid) ?? (dk ? rosterByDomain.get(dk) : undefined);
    const trkStatus = rd?.status || onbStatus.byId.get(cid) || (dk ? onbStatus.byDomain.get(dk) : "") || "";
    const dsStatus = metaMap.get(cid)?.status ?? "";

    const flags: string[] = [];
    if (!trkStatus) flags.push("Not in Onboarding Tracker");
    if (trkStatus && dsStatus && trkStatus.toLowerCase() !== dsStatus.toLowerCase()) flags.push("Customer Domain sheet says " + dsStatus);
    const trkInactive = /churn|inactive|drop off/i.test(trkStatus);
    if (trkStatus && !trkInactive && c.paid_invoice_count === 0) flags.push("Active in tracker but no paid invoice in Stripe");

    const ob = initialSubMap.get((c.domain ?? "").toLowerCase().trim())?.initialSub ?? 0;
    const mrr = new Map<string, number>(); // monthly MRR billed (paid + open), spread over each invoice line's service months (upfront invoices count per month covered)
    const nowYm = new Date().toISOString().slice(0, 7);
    for (const e of (planEvents.get(cid) ?? [])) {
      const d0 = new Date(e.ps * 1000);
      for (let i = 0; i < e.n; i++) {
        const k = new Date(Date.UTC(d0.getUTCFullYear(), d0.getUTCMonth() + i, 1)).toISOString().slice(0, 7);
        if (k > nowYm) break;
        mrr.set(k, (mrr.get(k) ?? 0) + e.m);
      }
    }
    const mk = [...mrr.keys()].sort();
    const mkDone = mk.filter(k => k < nowYm); // the running month may still be partly invoiced
    // Downgrade = MRR fell >5% below its prior level (initial package or post-upsell level) and stayed lower. A one-month dip that reverts (referral credit note) is ignored.
    let dgMonth = "", dgFrom = 0;
    if (!trkInactive && (c.classification === "upsell" || c.classification === "active3plus" || c.classification === "new")) {
      const curV = mrr.get(nowYm) ?? 0;
      for (let i = 1; i < mkDone.length; i++) {
        const p1 = mrr.get(mkDone[i - 1]) ?? 0;
        const p2 = i >= 2 ? (mrr.get(mkDone[i - 2]) ?? 0) : p1;
        const prev = Math.min(p1, p2);
        if (prev <= 0) continue;
        const lo = prev / UPSELL_THR;
        const tail = mkDone.slice(i);
        const held = tail.every(j => { const x = mrr.get(j) ?? 0; return x > 0 && x < lo; });
        if (held && (tail.length >= 2 || (curV > 0 && curV < lo))) { dgMonth = mkDone[i]; dgFrom = prev; break; }
      }
    }
    const tabs: Tab[] = [];
    if (c.classification === "upsell") tabs.push("upsells");
    else if (c.classification === "churned") tabs.push("churned");
    else if (c.classification === "podo") tabs.push("podo");
    if (dgMonth) tabs.push("downgrades");
    for (const tab of tabs) {
    let evtMonth = "";
    if (tab === "upsells") {
      // first month MRR went above the onboarded package and stayed above it
      const hi = c.initial_plan_usd * UPSELL_THR;
      evtMonth = mkDone.find((k, i) => mkDone.slice(i).every(j => (mrr.get(j) ?? 0) > hi)) ?? mk.find(k => (mrr.get(k) ?? 0) > hi) ?? "";
    } else if (tab === "downgrades") {
      evtMonth = dgMonth;
    }
    else if (tab === "churned" || tab === "podo") {
      const od = rd?.onboardingDate ?? "";
      if (/^\d{4}-\d{2}/.test(od)) { const y = Number(od.slice(0, 4)), m = Number(od.slice(5, 7)); evtMonth = new Date(Date.UTC(y, m - 1 + c.paid_invoice_count, 1)).toISOString().slice(0, 7); }
      else if (mk.length) { const [yy, mm] = mk[mk.length - 1].split("-").map(Number); evtMonth = new Date(Date.UTC(yy, mm, 1)).toISOString().slice(0, 7); }
    }

    const base = tab === "downgrades" ? (dgFrom || ob) : c.initial_plan_usd;
    const pct = base > 0 && c.current_plan_usd > 0 ? Math.round((c.current_plan_usd / base - 1) * 100) : null;
    const line = [
      c.domain || rd?.domain || c.customer_name,
      c.customer_name,
      rd?.ae ?? "",
      rd?.cs || c.cs_email || "",
      c.account,
      trkStatus,
      c.customer_status,
      String(c.paid_invoice_count),
      money(base),
      money(c.current_plan_usd),
      pct === null ? "" : (pct >= 0 ? "+" : "") + pct + "%",
      money(totalOut),
    ];
    if (tab === "upsells") line.push(money(c.outstanding_total_usd));
    // Every event must carry a month: fall back to the latest billed month, then the onboarding month, and flag it.
    let est = false;
    if (!evtMonth) { evtMonth = mk.length ? mk[mk.length - 1] : (rd?.onboardingDate ?? "").slice(0, 7); if (evtMonth) est = true; }
    line.push(rd?.onboardingDate ?? "", evtMonth, (est ? [...flags, "Event month estimated (no clear MRR change found)"] : flags).join("; "));
      rows[tab].push(line);
    }
  }

  const stripeCids = new Set<string>(byCust.keys());
  for (const r of roster) {
    if (r.stripeIds.some(id => stripeCids.has(id))) continue;
    if (/pre.?onboarding|to be onboarded/i.test(r.status)) continue; // never became billing customers
    const k = normDomain(r.domain);
    if (k && stripeDomains.has(k)) continue;
    rows.notinstripe.push([
      r.domain, "", r.ae, r.cs, "", r.status, "", "", money(r.initialSub), "", "", "",
      r.onboardingDate, "", "In Onboarding Tracker but no Stripe customer found",
    ]);
  }

  for (const t of TABS) rows[t].sort((a, b) => (a[3] || "~").localeCompare(b[3] || "~") || a[1].localeCompare(b[1]));
  const counts = {} as Record<Tab, number>;
  for (const t of TABS) counts[t] = rows[t].length;
  return { rows, counts, asOf: new Date().toISOString() };
}

async function getBuilt(): Promise<Built> {
  if (_cache && Date.now() - _cache.ts < TTL_MS) return _cache.data;
  if (_inflight) return _inflight;
  _inflight = build()
    .then(d => { _cache = { data: d, ts: Date.now() }; return d; })
    .finally(() => { _inflight = null; });
  return _inflight;
}

export async function GET(req: NextRequest) {
  try {
    const tabParam = req.nextUrl.searchParams.get("tab") || "upsells";
    const tab = (TABS as string[]).includes(tabParam) ? (tabParam as Tab) : "upsells";
    if (req.nextUrl.searchParams.get("refresh") === "true") _cache = null;
    const data = await getBuilt();
    const res = NextResponse.json({
      headers: tab === "upsells" ? HEADERS_UPSELL : HEADERS,
      rows: data.rows[tab],
      counts: data.counts,
      asOf: data.asOf,
    });
    res.headers.set("Cache-Control", "no-store");
    return res;
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
