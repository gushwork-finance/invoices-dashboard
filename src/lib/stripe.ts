import Stripe from "stripe";
import type { CustomerMetaMap } from "./sheets";
import { normDomain, type PlanTracker } from "./sheets";
type OnbStatus = { byId: Map<string, string>; byDomain: Map<string, string> };
export function getStripeClients() {
  const inKey = process.env.STRIPE_IN_SECRET_KEY;
  const usKey = process.env.STRIPE_US_SECRET_KEY;
  if (!inKey || !usKey)
    throw new Error(
      "Missing Stripe keys. Set STRIPE_IN_SECRET_KEY and STRIPE_US_SECRET_KEY."
    );
  return {
    india: new Stripe(inKey, { apiVersion: "2024-04-10", maxNetworkRetries: 6 }),
    us:    new Stripe(usKey, { apiVersion: "2024-04-10", maxNetworkRetries: 6 }),
  };
}
// ── Types ─────────────────────────────────────────────────────────────────────
export type AgingBucket = "0-30" | "31-60" | "61-90" | "90-180" | "180+";
export interface InvoiceRow {
  id: string;
  account: "India" | "US";
  customer_id: string;
  customer_name: string;
  customer_email: string;
  domain: string;
  business: string;
  cs_email: string;
  customer_status: string;
  invoice_number: string;
  status: string;
  amount_due: number;
  /** Tax amount on this invoice (0 if none) */
  tax: number;
  /** Pre-tax subtotal — used as ex-tax base for DSO.
   *  Uses subtotal_excluding_tax (handles inclusive GST), falls back to subtotal, then amount_due */
  subtotal: number;
  currency: string;
  /** ISO date of invoice creation (always set) */
  invoice_date: string;
  /**
   * Effective due date.
   * For autopay customers with no explicit due_date, falls back to invoice_date.
   * For manual customers with no due_date, remains null.
   */
  due_date: string | null;
  /** Days overdue measured from effective due_date */
  days_overdue: number;
  /** Aging bucket from effective due_date */
  aging_bucket: AgingBucket;
  /** Days since invoice was created (always >= 0) */
  days_from_invoice: number;
  /** Aging bucket measured from invoice creation date */
  aging_bucket_from_invoice: AgingBucket;
  invoice_url: string | null;
  invoice_pdf: string | null;
  description: string;
  collection_method: "charge_automatically" | "send_invoice";
  /** Stripe PaymentIntent failure code (null if autopay never attempted or succeeded) */
  failure_code: string | null;
  /** Human-readable Stripe failure message */
  failure_message: string | null;
  /** Card network decline code (more specific than failure_code) */
  decline_code: string | null;
}
export interface CustomerDSO {
  customer_id: string;
  customer_name: string;
  customer_email: string;
  domain: string;
  business: string;
  cs_email: string;
  customer_status: string;
  account: "India" | "US";
  total_outstanding: number;
  currency: string;
  /** DSO = Total Outstanding (ex-tax) / Daily MRR, where Daily MRR = Last Invoice (ex-tax) / 30 */
  dso_days: number;
  /** Sum of (amount_due - tax) across open invoices — for aggregate DSO numerator */
  total_outstanding_ex_tax: number;
  /** Ex-tax amount of most recent open invoice — for aggregate DSO denominator base */
  latest_invoice_amt_ex_tax: number;
  invoice_count: number;
  /** Sum of paid invoices in the last 12 months (native currency) */
  total_sales_12m: number;
  /** Sum of paid invoices in the last 3 months / 90 days (native currency) */
  sales_3m: number;
  collection_method: "charge_automatically" | "send_invoice";
}
// ── AllCustomer types (for the full ledger tab) ────────────────────────────────
export interface AllCustomerInvoiceLine {
  /** Stable identity for matching the "same product" across months: the Stripe Product ID when
   *  available, otherwise a normalized version of the line's description as a fallback. */
  product_key: string;
  /** Human-readable name to display: price nickname, else the line description, else the price ID. */
  name: string;
  /** Amount for this line item, native currency (Stripe's raw line amount — not GST/credit-note adjusted). */
  amount: number;
}
export interface AllCustomerInvoice {
  id: string;
  invoice_number: string;
  /** "paid" | "open" | "void" | "uncollectible" */
  status: string;
  /** Total amount in native currency */
  amount: number;
  /** Tax (e.g. GST) amount included in `amount`, in native currency. 0 if Stripe reports none/unavailable. */
  tax: number;
  /** Total amount credited back via Credit Notes (pre + post payment), native currency. A fully-credited invoice should count as 0 revenue. */
  credited: number;
  /** Amount already paid (native currency) */
  amount_paid: number;
  currency: string;
  /** ISO date of invoice creation */
  invoice_date: string;
  /** ISO date of due date (null if none) */
  due_date: string | null;
  /** ISO date the invoice was actually marked paid (null if not paid, or Stripe has no record) */
  paid_at: string | null;
  /** Start of service period from first line item */
  period_start: string | null;
  /** End of service period from first line item */
  period_end: string | null;
  invoice_url: string | null;
  invoice_pdf: string | null;
  /** Stripe receipt URL (available on paid invoices) */
  receipt_url: string | null;
  description: string;
  collection_method: "charge_automatically" | "send_invoice";
  /** Per-line-item breakdown (product identity + amount) — used to explain WHY a month's total changed:
   *  new product added, a product dropped off, or an existing product's price/amount changed. */
  line_items: AllCustomerInvoiceLine[];
}
export interface AllCustomer {
  customer_id: string;
  customer_name: string;
  customer_email: string;
  domain: string;
  business: string;
  cs_email: string;
  customer_status: string;
  /** From the "Onboarding Call Date" sheet column — used only for onboarding-anchored churn timing in the Monthly Revenue view. */
  onboarding_date: string | null;
  account: "India" | "US";
  collection_method: "charge_automatically" | "send_invoice";
  /** Oldest invoice date found in the 18-month window */
  first_invoice_date: string | null;
  /** Most recent invoice date */
  latest_invoice_date: string | null;
  currency: string;
  /** All invoices in the 18-month window, sorted newest first */
  invoices: AllCustomerInvoice[];
}
// ── Plan snapshot types (for upgrade/downgrade tracking) ───────────────────────
export interface CustomerPlanSnapshot {
  customer_id: string;
  account: "India" | "US";
  customer_name: string;
  customer_email: string;
  domain: string;
  business: string;
  cs_email: string;
  customer_status: string;
  /** Native subscription currency (e.g. "USD", "INR") */
  currency: string;
  /** Sum of (unit_amount * quantity) across all active/trialing subscription items, in native currency (major units) */
  plan_value: number;
  /** Human-readable summary, e.g. "Pro Plan (monthly) x1, Add-on x2" */
  plan_summary: string;
  /** Comma-joined, sorted Stripe price IDs — a stable fingerprint of "what they're subscribed to" */
  price_ids: string;
}

// ── Helpers ───────────────────────────────────────────────────────────────────
const SKIP = new Set(["paid", "void", "draft", "uncollectible"]);
function bucket(d: number): AgingBucket {
  if (d <= 30)  return "0-30";
  if (d <= 60)  return "31-60";
  if (d <= 90)  return "61-90";
  if (d <= 180) return "90-180";
  return "180+";
}
// ── Fetch open invoices ───────────────────────────────────────────────────────
type RawRow = Omit<InvoiceRow, "domain" | "business" | "cs_email" | "customer_status">;
async function fetchOpenInvoices(
  stripe: Stripe,
  account: "India" | "US"
): Promise<RawRow[]> {
  const rows: RawRow[] = [];
  const now = Date.now();
  let hasMore = true;
  let startingAfter: string | undefined;
  while (hasMore) {
    const page = await stripe.invoices.list({
      status: "open",
      limit: 100,
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      expand: ["data.payment_intent"] as any,
      ...(startingAfter ? { starting_after: startingAfter } : {}),
    });
    for (const inv of page.data) {
      if (SKIP.has(inv.status ?? "")) continue;
      const invoiceDateMs = inv.created * 1000;
      // Extract autopay failure reason from the payment intent
      const pi = inv.payment_intent && typeof inv.payment_intent === "object"
        ? (inv.payment_intent as Stripe.PaymentIntent)
        : null;
      const lastErr = pi?.last_payment_error ?? null;
      const cm = (inv.collection_method ?? "send_invoice") as
        | "charge_automatically"
        | "send_invoice";
      const effectiveDueDateMs = inv.due_date
        ? inv.due_date * 1000
        : cm === "charge_automatically"
          ? invoiceDateMs
          : null;
      const daysOverdue =
        effectiveDueDateMs && effectiveDueDateMs < now
          ? Math.floor((now - effectiveDueDateMs) / 86_400_000)
          : 0;
      const daysFromInvoice = Math.max(
        0,
        Math.floor((now - invoiceDateMs) / 86_400_000)
      );
      const cObj =
        typeof inv.customer === "object" && inv.customer !== null
          ? (inv.customer as Stripe.Customer)
          : null;
      const cId =
        typeof inv.customer === "string"
          ? inv.customer
          : (cObj?.id ?? "");
      rows.push({
        id: inv.id,
        account,
        customer_id: cId,
        customer_name: cObj?.name ?? inv.customer_name ?? inv.customer_email ?? "Unknown",
        customer_email: cObj?.email ?? inv.customer_email ?? "",
        invoice_number: inv.number ?? inv.id,
        status: inv.status ?? "open",
        amount_due: inv.amount_due / 100,
        tax: (inv.tax ?? 0) / 100,
        subtotal: (inv.subtotal_excluding_tax ?? inv.subtotal ?? inv.amount_due) / 100,
        currency: inv.currency.toUpperCase(),
        invoice_date: new Date(invoiceDateMs).toISOString().split("T")[0],
        due_date: effectiveDueDateMs
          ? new Date(effectiveDueDateMs).toISOString().split("T")[0]
          : null,
        days_overdue: daysOverdue,
        aging_bucket: bucket(daysOverdue),
        days_from_invoice: daysFromInvoice,
        aging_bucket_from_invoice: bucket(daysFromInvoice),
        invoice_url: inv.hosted_invoice_url ?? null,
        invoice_pdf: inv.invoice_pdf        ?? null,
        description: inv.description ?? "",
        collection_method: cm,
        failure_code:    lastErr?.code         ?? null,
        failure_message: lastErr?.message      ?? null,
        decline_code:    lastErr?.decline_code ?? null,
      });
    }
    hasMore = page.has_more;
    startingAfter =
      page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return rows;
}
// ── Fetch paid invoice totals ─────────────────────────────────────────────────
interface PaidSummary {
  total_12m: number;
  total_3m: number;
  currency: string;
  collection_method: "charge_automatically" | "send_invoice";
  customer_name: string;
  customer_email: string;
  /** Ex-tax amount of the most recent paid invoice — MRR fallback for inactive customers */
  latestPaidAmtExTax: number;
  /** ISO date of the most recent paid invoice */
  latestPaidDate: string;
}
async function fetchPaidSales(
  stripe: Stripe,
  account: "India" | "US"
): Promise<Map<string, PaidSummary>> {
  const map = new Map<string, PaidSummary>();
  const nowSec = Math.floor(Date.now() / 1000);
  const since12m = nowSec - 365 * 24 * 3600;
  const since3m  = nowSec - 90  * 24 * 3600;
  let hasMore = true;
  let startingAfter: string | undefined;
  while (hasMore) {
    const page = await stripe.invoices.list({
      status: "paid",
      limit: 100,
      created: { gte: since12m },
      ...(startingAfter ? { starting_after: startingAfter } : {}),
    });
    for (const inv of page.data) {
      const cObj =
        typeof inv.customer === "object" && inv.customer !== null
          ? (inv.customer as Stripe.Customer)
          : null;
      const cId =
        typeof inv.customer === "string" ? inv.customer : (cObj?.id ?? "");
      const key = `${account}::${cId}`;
      const amount = (inv.amount_paid ?? inv.total ?? 0) / 100;
      const currency = inv.currency.toUpperCase();
      const cm = (inv.collection_method ?? "send_invoice") as
        | "charge_automatically"
        | "send_invoice";
      const cName  = cObj?.name  ?? inv.customer_name  ?? inv.customer_email ?? "Unknown";
      const cEmail = cObj?.email ?? inv.customer_email ?? "";
      const invDate = new Date(inv.created * 1000).toISOString().split("T")[0];
      const paidAmtExTax = (inv.subtotal_excluding_tax ?? inv.subtotal ?? (inv.amount_paid ?? inv.total ?? 0)) / 100;
      if (!map.has(key)) {
        map.set(key, { total_12m: 0, total_3m: 0, currency, collection_method: cm, customer_name: cName, customer_email: cEmail, latestPaidAmtExTax: 0, latestPaidDate: "" });
      }
      const s = map.get(key)!;
      s.total_12m += amount;
      if (inv.created >= since3m) s.total_3m += amount;
      s.collection_method = cm;
      if (!s.latestPaidDate || invDate > s.latestPaidDate) {
        s.latestPaidDate       = invDate;
        s.latestPaidAmtExTax   = paidAmtExTax;
      }
    }
    hasMore = page.has_more;
    startingAfter =
      page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return map;
}
// ── Fetch ALL Stripe customers (regardless of invoice history) ───────────────
async function fetchAllStripeCustomers(
  stripe: Stripe,
  account: "India" | "US"
): Promise<Map<string, Partial<AllCustomer>>> {
  const map = new Map<string, Partial<AllCustomer>>();
  let hasMore = true;
  let startingAfter: string | undefined;
  while (hasMore) {
    const page = await stripe.customers.list({
      limit: 100,
      ...(startingAfter ? { starting_after: startingAfter } : {}),
    });
    for (const cust of page.data) {
      if (!cust.id) continue;
      const key = `${account}::${cust.id}`;
      if (!map.has(key)) {
        map.set(key, {
          customer_id:       cust.id,
          customer_name:     cust.name ?? cust.email ?? "Unknown",
          customer_email:    cust.email ?? "",
          account,
          currency:          cust.currency?.toUpperCase() ?? (account === "India" ? "INR" : "USD"),
          collection_method: "send_invoice",
        });
      }
    }
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return map;
}
// ── Fetch all invoices for the ledger tab ─────────────────────────────────────
async function fetchAllCustomerInvoices(
  stripe: Stripe,
  account: "India" | "US",
  sinceMs: number
): Promise<Map<string, { meta: Partial<AllCustomer>; invoices: AllCustomerInvoice[] }>> {
  const map = new Map<string, { meta: Partial<AllCustomer>; invoices: AllCustomerInvoice[] }>();
  const since = Math.floor(sinceMs / 1000);
  let hasMore = true;
  let startingAfter: string | undefined;
  while (hasMore) {
    const page = await stripe.invoices.list({
      limit: 100,
      created: { gte: since },
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      expand: ["data.charge", "data.lines.data.price"] as any,
      ...(startingAfter ? { starting_after: startingAfter } : {}),
    });
    for (const inv of page.data) {
      if (inv.status === "draft") continue;
      const cObj =
        typeof inv.customer === "object" && inv.customer !== null
          ? (inv.customer as Stripe.Customer)
          : null;
      const cId =
        typeof inv.customer === "string" ? inv.customer : (cObj?.id ?? "");
      if (!cId) continue;
      const key = `${account}::${cId}`;
      const cm = (inv.collection_method ?? "send_invoice") as
        | "charge_automatically"
        | "send_invoice";
      const firstLine = inv.lines?.data?.[0];
      const periodStart = firstLine?.period?.start
        ? new Date(firstLine.period.start * 1000).toISOString().split("T")[0]
        : null;
      const periodEnd = firstLine?.period?.end
        ? new Date(firstLine.period.end * 1000).toISOString().split("T")[0]
        : null;
      const charge =
        inv.charge && typeof inv.charge === "object"
          ? (inv.charge as Stripe.Charge)
          : null;
      const receiptUrl = charge?.receipt_url ?? null;
      const invoiceDate = new Date(inv.created * 1000).toISOString().split("T")[0];
      const dueDateStr = inv.due_date
        ? new Date(inv.due_date * 1000).toISOString().split("T")[0]
        : null;
      const paidAtStr = inv.status_transitions?.paid_at
        ? new Date(inv.status_transitions.paid_at * 1000).toISOString().split("T")[0]
        : null;
      const lineItems: AllCustomerInvoiceLine[] = (inv.lines?.data ?? []).map(line => {
        const price = line.price && typeof line.price === "object" ? line.price : null;
        const productId = price?.product
          ? (typeof price.product === "string" ? price.product : price.product.id)
          : null;
        const productKey = productId ?? ((line.description ?? "").trim().toLowerCase() || `line_${line.id}`);
        const name = price?.nickname ?? line.description ?? price?.id ?? "Item";
        return { product_key: productKey, name, amount: (line.amount ?? 0) / 100 };
      });
      const invoiceRow: AllCustomerInvoice = {
        id: inv.id,
        invoice_number: inv.number ?? inv.id,
        status: inv.status ?? "open",
        amount: (inv.amount_due ?? inv.total ?? 0) / 100,
        tax: (inv.tax ?? 0) / 100,
        credited: ((inv.pre_payment_credit_notes_amount ?? 0) + (inv.post_payment_credit_notes_amount ?? 0)) / 100,
        amount_paid: (inv.amount_paid ?? 0) / 100,
        currency: inv.currency.toUpperCase(),
        invoice_date: invoiceDate,
        due_date: dueDateStr,
        paid_at: paidAtStr,
        period_start: periodStart,
        period_end: periodEnd,
        invoice_url: inv.hosted_invoice_url ?? null,
        invoice_pdf: inv.invoice_pdf ?? null,
        receipt_url: receiptUrl,
        description: inv.description ?? "",
        collection_method: cm,
        line_items: lineItems,
      };
      if (!map.has(key)) {
        map.set(key, {
          meta: {
            customer_id: cId,
            customer_name: cObj?.name ?? inv.customer_name ?? inv.customer_email ?? "Unknown",
            customer_email: cObj?.email ?? inv.customer_email ?? "",
            account,
            currency: inv.currency.toUpperCase(),
            collection_method: cm,
          },
          invoices: [],
        });
      }
      const entry = map.get(key)!;
      entry.invoices.push(invoiceRow);
      entry.meta.collection_method = cm;
    }
    hasMore = page.has_more;
    startingAfter =
      page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return map;
}
// ── Main export: outstanding invoices + DSO ───────────────────────────────────
export async function getAllInvoices(
  metaMap: CustomerMetaMap = new Map()
): Promise<{ invoices: InvoiceRow[]; dso: CustomerDSO[] }> {
  const { india, us } = getStripeClients();
  const [indiaRows, usRows, indiaSales, usSales] = await Promise.all([
    fetchOpenInvoices(india, "India"),
    fetchOpenInvoices(us, "US"),
    fetchPaidSales(india, "India"),
    fetchPaidSales(us, "US"),
  ]);
  const salesMap = new Map([...indiaSales, ...usSales]);
  const invoices: InvoiceRow[] = [...indiaRows, ...usRows].map(inv => {
    const meta = metaMap.get(inv.customer_id);
    return {
      ...inv,
      domain: meta?.domain ?? "",
      business: meta?.business ?? "AI Agents",
      cs_email: meta?.cs_email ?? "",
      customer_status: meta?.status ?? "",
    };
  });
  interface CustAgg {
    customer_id: string; customer_name: string; customer_email: string;
    domain: string; business: string; cs_email: string; customer_status: string;
    account: "India" | "US"; currency: string;
    totalOutstanding: number; count: number;
    total_sales_12m: number; sales_3m: number;
    collection_method: "charge_automatically" | "send_invoice";
    totalOutstandingExTax: number;
    latestInvoiceAmtExTax: number;
    latestInvoiceDate: string;
  }
  const custMap = new Map<string, CustAgg>();
  for (const inv of invoices) {
    const key      = `${inv.account}::${inv.customer_id}::${inv.currency}`;
    const salesKey = `${inv.account}::${inv.customer_id}`;
    const paid     = salesMap.get(salesKey);
    if (!custMap.has(key)) {
      custMap.set(key, {
        customer_id:     inv.customer_id,
        customer_name:   inv.customer_name,
        customer_email:  inv.customer_email,
        domain:          inv.domain,
        business:        inv.business,
        cs_email:        inv.cs_email,
        customer_status: inv.customer_status,
        account:         inv.account,
        currency:        inv.currency,
        totalOutstanding: 0,
        count:            0,
        total_sales_12m:  paid?.total_12m     ?? 0,
        sales_3m:         paid?.total_3m      ?? 0,
        collection_method: inv.collection_method ?? paid?.collection_method ?? "send_invoice",
        totalOutstandingExTax: 0,
        latestInvoiceAmtExTax: 0,
        latestInvoiceDate:     "",
      });
    }
    const c = custMap.get(key)!;
    c.totalOutstanding += inv.amount_due;
    c.count++;
    c.totalOutstandingExTax += inv.subtotal;
    if (!c.latestInvoiceDate || inv.invoice_date > c.latestInvoiceDate) {
      c.latestInvoiceDate     = inv.invoice_date;
      c.latestInvoiceAmtExTax = inv.subtotal;
    }
  }
  // Add paid-only customers (active in last 12m but no open invoices)
  for (const [salesKey, paid] of salesMap.entries()) {
    const parts   = salesKey.split("::");
    const account = parts[0] as "India" | "US";
    const custId  = parts[1];
    const key     = `${account}::${custId}::${paid.currency}`;
    if (custMap.has(key)) continue;
    const meta = metaMap.get(custId);
    custMap.set(key, {
      customer_id:      custId,
      customer_name:    paid.customer_name,
      customer_email:   paid.customer_email,
      domain:           meta?.domain   ?? "",
      business:         meta?.business ?? "AI Agents",
      cs_email:         meta?.cs_email ?? "",
      customer_status:  meta?.status   ?? "",
      account,
      currency:         paid.currency,
      totalOutstanding: 0,
      count:            0,
      total_sales_12m:  paid.total_12m,
      sales_3m:         paid.total_3m,
      collection_method: paid.collection_method,
      totalOutstandingExTax: 0,
      latestInvoiceAmtExTax: 0,
      latestInvoiceDate:     "",
    });
  }
  const dso: CustomerDSO[] = Array.from(custMap.values()).map(c => {
    const salesKey  = `${c.account}::${c.customer_id}`;
    const paidEntry = salesMap.get(salesKey);
    const useOpenAsMrr =
      !paidEntry?.latestPaidDate ||
      (c.latestInvoiceDate && c.latestInvoiceDate >= paidEntry.latestPaidDate);
    const mrrAmtExTax = useOpenAsMrr
      ? c.latestInvoiceAmtExTax
      : (paidEntry?.latestPaidAmtExTax ?? 0);
    const dailyMrr = mrrAmtExTax / 30;
    const dso_days = c.totalOutstandingExTax > 0 && dailyMrr > 0
      ? Math.round(c.totalOutstandingExTax / dailyMrr)
      : 0;
    return {
      customer_id:     c.customer_id,
      customer_name:   c.customer_name,
      customer_email:  c.customer_email,
      domain:          c.domain,
      business:        c.business,
      cs_email:        c.cs_email,
      customer_status: c.customer_status,
      account:         c.account,
      currency:        c.currency,
      total_outstanding: Math.round(c.totalOutstanding * 100) / 100,
      total_outstanding_ex_tax: Math.round(c.totalOutstandingExTax * 100) / 100,
      latest_invoice_amt_ex_tax: Math.round(mrrAmtExTax * 100) / 100,
      dso_days,
      invoice_count:    c.count,
      total_sales_12m:  Math.round(c.total_sales_12m * 100) / 100,
      sales_3m:         Math.round(c.sales_3m * 100) / 100,
      collection_method: c.collection_method,
    };
  });
  dso.sort((a, b) => b.total_outstanding - a.total_outstanding);
  return { invoices, dso };
}
// ── Main export: full customer ledger (all statuses, 18 months) ───────────────
export async function getAllCustomers(
  metaMap: CustomerMetaMap = new Map()
): Promise<AllCustomer[]> {
  const { india, us } = getStripeClients();
  const now = Date.now();
  const since18m = now - 18 * 30 * 24 * 3600 * 1000;

  // Fetch ALL Stripe customers (primary source — no date filter) AND their invoice
  // history in parallel. Every customer in Stripe will appear regardless of whether
  // they have been invoiced yet.
  const [
    indiaCusts,
    usCusts,
    indiaInvMap,
    usInvMap,
  ] = await Promise.all([
    fetchAllStripeCustomers(india, "India"),
    fetchAllStripeCustomers(us, "US"),
    fetchAllCustomerInvoices(india, "India", since18m),
    fetchAllCustomerInvoices(us, "US", since18m),
  ]);

  // Merge: start from the full customer list, overlay invoice data where it exists
  const merged = new Map<string, { meta: Partial<AllCustomer>; invoices: AllCustomerInvoice[] }>();
  for (const [key, custMeta] of new Map([...indiaCusts, ...usCusts]).entries()) {
    const invEntry = indiaInvMap.get(key) ?? usInvMap.get(key);
    merged.set(key, {
      meta: { ...custMeta, ...(invEntry?.meta ?? {}) },
      invoices: invEntry?.invoices ?? [],
    });
  }
  // Also include any invoice entries whose customer was deleted in Stripe
  // (so they no longer appear in customers.list but still have invoices)
  for (const [key, invEntry] of new Map([...indiaInvMap, ...usInvMap]).entries()) {
    if (!merged.has(key)) merged.set(key, invEntry);
  }

  const result: AllCustomer[] = [];
  for (const [, { meta, invoices }] of merged.entries()) {
    const custId = meta.customer_id ?? "";
    if (!custId) continue;
    // Sort newest first
    invoices.sort((a, b) => b.invoice_date.localeCompare(a.invoice_date));
    const dates = invoices.map(i => i.invoice_date).filter(Boolean);
    const latestDate = dates[0] ?? null;
    const firstDate  = dates[dates.length - 1] ?? null;
    const sheetMeta  = metaMap.get(custId);
    result.push({
      customer_id:          custId,
      customer_name:        sheetMeta?.customer_name_sheet ?? meta.customer_name ?? "",
      customer_email:       meta.customer_email ?? "",
      domain:               sheetMeta?.domain   ?? "",
      business:             sheetMeta?.business ?? "AI Agents",
      cs_email:             sheetMeta?.cs_email ?? "",
      customer_status:      sheetMeta?.status   ?? "",
      onboarding_date:      sheetMeta?.onboarding_date ?? null,
      account:              meta.account ?? "India",
      currency:             meta.currency ?? (meta.account === "US" ? "USD" : "INR"),
      collection_method:    meta.collection_method ?? "send_invoice",
      first_invoice_date:   firstDate,
      latest_invoice_date:  latestDate,
      invoices,
    });
  }

  // Sort by latest invoice date descending (customers with no invoices go to the bottom)
  result.sort((a, b) =>
    (b.latest_invoice_date ?? "").localeCompare(a.latest_invoice_date ?? "")
  );
  return result;
}

// ── Fetch subscription-based plan snapshots (for upgrade/downgrade tracking) ──
type RawPlanSnapshot = Omit<CustomerPlanSnapshot, "domain" | "business" | "cs_email" | "customer_status">;

async function fetchPlanSnapshots(
  stripe: Stripe,
  account: "India" | "US"
): Promise<RawPlanSnapshot[]> {
  const map = new Map<string, RawPlanSnapshot & { priceIdSet: Set<string> }>();
  let hasMore = true;
  let startingAfter: string | undefined;
  while (hasMore) {
    const page = await stripe.subscriptions.list({
      status: "all",
      limit: 100,
      expand: ["data.items.data.price", "data.customer"],
      ...(startingAfter ? { starting_after: startingAfter } : {}),
    });
    for (const sub of page.data) {
      if (sub.status === "canceled") continue;
      const cObj =
        typeof sub.customer === "object" && sub.customer !== null
          ? (sub.customer as Stripe.Customer)
          : null;
      const cId = typeof sub.customer === "string" ? sub.customer : (cObj?.id ?? "");
      if (!cId) continue;
      const currency = sub.currency.toUpperCase();
      const items = sub.items.data;
      let itemValue = 0;
      const priceIds: string[] = [];
      const summaryParts: string[] = [];
      for (const item of items) {
        const price = item.price as Stripe.Price | null;
        const unitAmount = (price?.unit_amount ?? 0) / 100;
        const qty = item.quantity ?? 1;
        itemValue += unitAmount * qty;
        if (price?.id) priceIds.push(price.id);
        const interval = price?.recurring?.interval ?? "";
        summaryParts.push(`${price?.nickname ?? price?.id ?? "item"}${interval ? ` (${interval}ly)` : ""} x${qty}`);
      }
      const key = `${account}::${cId}`;
      if (!map.has(key)) {
        map.set(key, {
          customer_id: cId,
          account,
          customer_name: cObj?.name ?? "Unknown",
          customer_email: cObj?.email ?? "",
          currency,
          plan_value: 0,
          plan_summary: "",
          price_ids: "",
          priceIdSet: new Set<string>(),
        });
      }
      const entry = map.get(key)!;
      if (entry.currency === currency || entry.plan_value === 0) {
        entry.currency = currency;
        entry.plan_value += itemValue;
      }
      priceIds.forEach(p => entry.priceIdSet.add(p));
      entry.plan_summary = entry.plan_summary
        ? `${entry.plan_summary}; ${summaryParts.join(", ")}`
        : summaryParts.join(", ");
    }
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return Array.from(map.values()).map(({ priceIdSet, ...rest }) => ({
    ...rest,
    plan_value: Math.round(rest.plan_value * 100) / 100,
    price_ids: Array.from(priceIdSet).sort().join(","),
  }));
}

export async function getPlanSnapshots(
  metaMap: CustomerMetaMap = new Map()
): Promise<CustomerPlanSnapshot[]> {
  const { india, us } = getStripeClients();
  const [indiaSnaps, usSnaps] = await Promise.all([
    fetchPlanSnapshots(india, "India"),
    fetchPlanSnapshots(us, "US"),
  ]);
  return [...indiaSnaps, ...usSnaps].map(s => {
    const meta = metaMap.get(s.customer_id);
    return {
      ...s,
      domain: meta?.domain ?? "",
      business: meta?.business ?? "AI Agents",
      cs_email: meta?.cs_email ?? "",
      customer_status: meta?.status ?? "",
    };
  });
}


// ── Outstanding with Classification (Trackers rebuild) ──────────────────────────

export type TrackerClassification = "upsell" | "podo" | "churned" | "active3plus" | "new" | "unmapped";

export interface CustomerClassification {
  check: string;
  customer_id: string;
  account: "India" | "US";
  customer_name: string;
  domain: string;
  cs_email: string;
  currency: string;
  customer_status: string;
  subscription_active: boolean;
  paid_invoice_count: number;
  current_plan_usd: number;
  initial_plan_usd: number;
  outstanding_total_usd: number;
  d0_30: number;
  d31_60: number;
  d61_90: number;
  d91_180: number;
  d180plus: number;
  classification: TrackerClassification;
  /** Outstanding USD by invoice month (YYYY-MM): [0-30, 31-60, 61-90, 91-180, 180+] */
  by_month: Record<string, number[]>;
}

const _INR_USD = 95;
const _UPSELL_THR = 1.05;

async function _fetchOpenAggs(
  stripe: Stripe,
  account: "India" | "US",
  metaMap: CustomerMetaMap
): Promise<Map<string, { customer_id: string; account: "India" | "US"; customer_name: string; domain: string; cs_email: string; currency: string; customer_status: string; d0_30: number; d31_60: number; d61_90: number; d91_180: number; d180plus: number }>> {
  const result: Map<string, { customer_id: string; account: "India" | "US"; customer_name: string; domain: string; cs_email: string; currency: string; customer_status: string; d0_30: number; d31_60: number; d61_90: number; d91_180: number; d180plus: number }> = new Map();
  const now = Date.now() / 1000;
  let startingAfter: string | undefined;
  let hasMore = true;
  while (hasMore) {
    const page = await stripe.invoices.list({
      status: "open",
      limit: 100,
      ...(startingAfter ? { starting_after: startingAfter } : {}),
    });
    for (const inv of page.data) {
      const cid = typeof inv.customer === "string" ? inv.customer : (inv.customer as Stripe.Customer)?.id ?? "";
      if (!cid) continue;
      const amountDue = (inv.amount_due ?? 0) / 100;
      if (amountDue <= 0) continue;
      const currency = (inv.currency ?? "usd").toUpperCase();
      const amtUsd = currency === "INR" ? amountDue / _INR_USD : amountDue;
      const dueTs = inv.due_date ?? inv.created;
      const daysOver = Math.floor((now - dueTs) / 86400);
      let bkt: "d0_30" | "d31_60" | "d61_90" | "d91_180" | "d180plus";
      if (daysOver <= 30) bkt = "d0_30";
      else if (daysOver <= 60) bkt = "d31_60";
      else if (daysOver <= 90) bkt = "d61_90";
      else if (daysOver <= 180) bkt = "d91_180";
      else bkt = "d180plus";
      if (!result.has(cid)) {
        const meta = metaMap.get(cid);
        result.set(cid, {
          customer_id: cid, account,
          customer_name: inv.customer_name ?? (inv.customer as Stripe.Customer)?.name ?? "Unknown",
          domain: meta?.domain ?? "",
          cs_email: meta?.cs_email ?? "",
          currency,
          customer_status: meta?.status ?? "",
          d0_30: 0, d31_60: 0, d61_90: 0, d91_180: 0, d180plus: 0,
        });
      }
      const e = result.get(cid)!;
      e[bkt] += amtUsd;
    }
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return result;
}

async function _fetchPaidCounts(stripe: Stripe): Promise<Map<string, number>> {
  const map = new Map<string, number>();
  let startingAfter: string | undefined;
  let hasMore = true;
  while (hasMore) {
    const page = await stripe.invoices.list({
      status: "paid",
      limit: 100,
      ...(startingAfter ? { starting_after: startingAfter } : {}),
    });
    for (const inv of page.data) {
      const cid = typeof inv.customer === "string" ? inv.customer : (inv.customer as Stripe.Customer)?.id ?? "";
      if (cid) map.set(cid, (map.get(cid) ?? 0) + 1);
    }
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return map;
}

// Paid-invoice count for only the given customers (far fewer Stripe calls than listing every paid invoice).
async function _fetchPaidCountsFor(stripe: Stripe, ids: string[], info?: Map<string, { coverEnd: number; monthly: number }>): Promise<Map<string, number>> {
  const map = new Map<string, number>();
  let next = 0;
  const worker = async () => {
    while (next < ids.length) {
      const cid = ids[next++];
      let count = 0;
      let startingAfter: string | undefined;
      let hasMore = true;
      while (hasMore) {
        const page = await stripe.invoices.list({ customer: cid, status: "paid", limit: 100, ...(startingAfter ? { starting_after: startingAfter } : {}) });
        count += page.data.length;
if (info) {
  for (const inv of page.data) {
    // Monthly-equivalent value = each line's amount divided by the months in its service period,
    // so an upfront 12-month invoice is compared with the onboarding MRR on a like-for-like basis.
    const cur = (inv.currency ?? "usd").toUpperCase();
    let monthly = 0, cover = 0;
    for (const ln of inv.lines?.data ?? []) {
      const ps = ln.period?.start ?? 0, pe = ln.period?.end ?? 0;
      cover = Math.max(cover, pe);
      const months = Math.max(1, Math.round((pe - ps) / (86400 * 30.44)));
      const amt = (ln.amount ?? 0) / 100;
      monthly += (cur === "INR" ? amt / _INR_USD : amt) / months;
    }
    const prev = info.get(cid);
    if (!prev) info.set(cid, { coverEnd: cover, monthly });
    else {
      prev.coverEnd = Math.max(prev.coverEnd, cover);
      if (prev.monthly <= 0 && monthly > 0) prev.monthly = monthly;
    }
  }
}
        hasMore = page.has_more;
        startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
        if (!page.data.length) hasMore = false;
      }
      map.set(cid, count);
    }
  };
  await Promise.all(Array.from({ length: 3 }, () => worker()));
  return map;
}

// Open-invoice outstanding per customer, split by invoice-creation month (YYYY-MM) and aging bucket.
async function _fetchOpenMonths(stripe: Stripe): Promise<Map<string, Record<string, number[]>>> {
  const out = new Map<string, Record<string, number[]>>();
  const now = Date.now() / 1000;
  let startingAfter: string | undefined;
  let hasMore = true;
  while (hasMore) {
    const page = await stripe.invoices.list({ status: "open", limit: 100, ...(startingAfter ? { starting_after: startingAfter } : {}) });
    for (const inv of page.data) {
      const cid = typeof inv.customer === "string" ? inv.customer : (inv.customer as Stripe.Customer)?.id ?? "";
      if (!cid) continue;
      const amountDue = (inv.amount_due ?? 0) / 100;
      if (amountDue <= 0) continue;
      const cur = (inv.currency ?? "usd").toUpperCase();
      const usd = cur === "INR" ? amountDue / _INR_USD : amountDue;
      const dueTs = inv.due_date ?? inv.created;
      const daysOver = Math.floor((now - dueTs) / 86400);
      const bi = daysOver <= 30 ? 0 : daysOver <= 60 ? 1 : daysOver <= 90 ? 2 : daysOver <= 180 ? 3 : 4;
      const month = new Date(inv.created * 1000).toISOString().slice(0, 7);
      const rec = out.get(cid) ?? {};
      const arr = rec[month] ?? [0, 0, 0, 0, 0];
      arr[bi] += usd;
      rec[month] = arr;
      out.set(cid, rec);
    }
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return out;
}

async function _fetchActivePlanMap(stripe: Stripe, canceled?: Set<string>): Promise<Map<string, number>> {
  const map = new Map<string, number>();
  let startingAfter: string | undefined;
  let hasMore = true;
  while (hasMore) {
    const page = await stripe.subscriptions.list({
      status: "all",
      limit: 100,
      ...(startingAfter ? { starting_after: startingAfter } : {}),
    });
    for (const sub of page.data) {
      if (sub.status === "canceled") { const c0 = typeof sub.customer === "string" ? sub.customer : (sub.customer as Stripe.Customer)?.id ?? ""; if (c0) canceled?.add(c0); continue; }
const cid = typeof sub.customer === "string" ? sub.customer : (sub.customer as Stripe.Customer)?.id ?? "";
      if (!cid) continue;
      const currency = (sub.currency ?? "usd").toUpperCase();
      const total = sub.items.data.reduce((s, item) => { const rc = item.price?.recurring; const ic = rc?.interval_count ?? 1; const f = rc?.interval === "year" ? 1 / (12 * ic) : rc?.interval === "week" ? 52 / 12 / ic : rc?.interval === "day" ? 30 / ic : 1 / ic; return s + ((item.price?.unit_amount ?? 0) / 100) * (item.quantity ?? 1) * f; }, 0);
      const planUsd = currency === "INR" ? total / _INR_USD : total;
      map.set(cid, (map.get(cid) ?? 0) + planUsd);
    }
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return map;
}

async function _fetchOpenInvList(stripe: Stripe): Promise<Map<string, { amt: number; b: number; ym: string; upf: number }[]>> {
  const out = new Map<string, { amt: number; b: number; ym: string; upf: number }[]>();
  const now = Date.now() / 1000;
  let startingAfter: string | undefined;
  let hasMore = true;
  while (hasMore) {
    const page = await stripe.invoices.list({ status: "open", limit: 100, ...(startingAfter ? { starting_after: startingAfter } : {}) });
    for (const inv of page.data) {
      const cid = typeof inv.customer === "string" ? inv.customer : (inv.customer as Stripe.Customer)?.id ?? "";
      if (!cid) continue;
      const due = (inv.amount_due ?? 0) / 100;
      if (due <= 0) continue;
      const cur = (inv.currency ?? "usd").toUpperCase();
      const amt = cur === "INR" ? due / _INR_USD : due;
      const daysOver = Math.floor((now - (inv.due_date ?? inv.created)) / 86400);
      const b = daysOver <= 30 ? 0 : daysOver <= 60 ? 1 : daysOver <= 90 ? 2 : daysOver <= 180 ? 3 : 4;
      const ym = new Date(inv.created * 1000).toISOString().slice(0, 7);
      const arr = out.get(cid) ?? [];
      const _ls = inv.lines?.data ?? [];
      let _tot = 0, _hit = 0;
      for (const ln of _ls) {
        const la = Math.abs(ln.amount ?? 0);
        _tot += la;
        const txt = (ln.description ?? "") + " " + ((ln as unknown as { price?: { nickname?: string | null } }).price?.nickname ?? "");
        if (/\b(meta|ads?|ad spend|crm|dev agent|backlinks?|sdr|email marketing|additional|add-on|add on|extra|upgrade|upsell)\b/i.test(txt)) _hit += la;
      }
      const upf = _tot > 0 && _hit > 0 ? _hit / _tot : -1;
      arr.push({ amt, b, ym, upf });
      out.set(cid, arr);
    }
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return out;
}

// Credit-note aware price baseline: a partial credit note on an invoice means a discount (e.g. referral) was given,
// so the invoice's pre-credit total is the customer's real price and returning to it is NOT an upsell.
let _credBaseCache: { at: number; p: Promise<Map<string, number>> } | null = null;
function _getCredBase(): Promise<Map<string, number>> {
  if (_credBaseCache && Date.now() - _credBaseCache.at < 10 * 60 * 1000) return _credBaseCache.p;
  const p = (async () => {
    const out = new Map<string, number>();
    try {
      const { india, us } = getStripeClients();
      for (const st of [india, us]) {
        let startingAfter: string | undefined;
        let hasMore = true;
        while (hasMore) {
          const page = await st.creditNotes.list({ limit: 100, expand: ["data.invoice"], ...(startingAfter ? { starting_after: startingAfter } : {}) });
          for (const cn of page.data) {
            if (cn.status === "void") continue;
            const inv = cn.invoice as Stripe.Invoice | string | null;
            if (!inv || typeof inv === "string") continue;
            const cid = typeof cn.customer === "string" ? cn.customer : (cn.customer as Stripe.Customer)?.id ?? "";
            if (!cid) continue;
            const gross = (inv.total ?? 0) / 100;
            const credit = (cn.amount ?? 0) / 100;
            if (!(gross > 0) || !(credit > 0) || credit >= gross * 0.9) continue;
            const cur = (cn.currency ?? "usd").toUpperCase();
            const usd = cur === "INR" ? gross / _INR_USD : gross;
            if (usd > (out.get(cid) ?? 0)) out.set(cid, usd);
          }
          hasMore = page.has_more;
          startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
          if (!page.data.length) hasMore = false;
        }
      }
    } catch (e) {
      console.warn("[_getCredBase] could not read credit notes:", e);
    }
    return out;
  })();
  _credBaseCache = { at: Date.now(), p };
  return p;
}

async function _fetchEveryCustomer(stripe: Stripe): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  let startingAfter: string | undefined;
  let hasMore = true;
  while (hasMore) {
    const page = await stripe.customers.list({ limit: 100, ...(startingAfter ? { starting_after: startingAfter } : {}) });
    for (const c of page.data) out.set(c.id, c.name ?? c.email ?? "");
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return out;
}

// Paid-invoice count (and monthly-equivalent value) for EVERY customer, by listing all paid invoices once.
// Per-customer paid-invoice timeline (created time + monthly-equivalent USD), filled only by the all-customers scan; used for upsell/downgrade month.
// Net-of-credit-notes factor: a wrongly raised invoice that was credited back counts as 0, a partly credited one counts for what is left.
function _cfac(inv: Stripe.Invoice): number {
  const tot = inv.total ?? 0;
  const cr = (inv.pre_payment_credit_notes_amount ?? 0) + (inv.post_payment_credit_notes_amount ?? 0);
  return tot > 0 && cr > 0 ? Math.max(0, (tot - cr) / tot) : 1;
}
export const planEvents = new Map<string, { ps: number; n: number; m: number }[]>(); // per invoice line: service start, months covered, monthly-equivalent USD
async function _fetchPaidAllWithInfo(stripe: Stripe, info: Map<string, { coverEnd: number; monthly: number }>): Promise<Map<string, number>> {
  const map = new Map<string, number>();
  let startingAfter: string | undefined;
  let hasMore = true;
  while (hasMore) {
    const page = await stripe.invoices.list({ status: "paid", limit: 100, ...(startingAfter ? { starting_after: startingAfter } : {}) });
    for (const inv of page.data) {
      const cid = typeof inv.customer === "string" ? inv.customer : (inv.customer as Stripe.Customer)?.id ?? "";
      if (!cid) continue;
      map.set(cid, (map.get(cid) ?? 0) + 1);
      const cur = (inv.currency ?? "usd").toUpperCase();
      let monthly = 0, cover = 0;
      for (const ln of inv.lines?.data ?? []) {
        const ps = ln.period?.start ?? 0, pe = ln.period?.end ?? 0;
        cover = Math.max(cover, pe);
        const months = Math.max(1, Math.round((pe - ps) / (86400 * 30.44)));
        const amt = (ln.amount ?? 0) / 100;
        monthly += (cur === "INR" ? amt / _INR_USD : amt) / months;
      }
      let _pe = planEvents.get(cid); if (!_pe) { _pe = []; planEvents.set(cid, _pe); } for (const ln of inv.lines?.data ?? []) { const ps0 = ln.period?.start ?? inv.created; const pe0 = ln.period?.end ?? ps0; const nm = Math.max(1, Math.round((pe0 - ps0) / (86400 * 30.44))); const a0 = (ln.amount ?? 0) / 100; _pe.push({ ps: ps0, n: nm, m: _cfac(inv) * (cur === "INR" ? a0 / _INR_USD : a0) / nm }); }
const prev = info.get(cid);
      if (!prev) info.set(cid, { coverEnd: cover, monthly });
      else {
        prev.coverEnd = Math.max(prev.coverEnd, cover);
        if (prev.monthly <= 0 && monthly > 0) prev.monthly = monthly;
      }
    }
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
  return map;
}

// Open (unpaid) invoices also count as billed MRR for the plan-change month.
async function _collectOpenEvents(stripe: Stripe): Promise<void> {
  let startingAfter: string | undefined;
  let hasMore = true;
  while (hasMore) {
    const page = await stripe.invoices.list({ status: "open", limit: 100, ...(startingAfter ? { starting_after: startingAfter } : {}) });
    for (const inv of page.data) {
      const cid = typeof inv.customer === "string" ? inv.customer : (inv.customer as Stripe.Customer)?.id ?? "";
      if (!cid) continue;
      const cur = (inv.currency ?? "usd").toUpperCase();
      let pe = planEvents.get(cid);
      if (!pe) { pe = []; planEvents.set(cid, pe); }
      for (const ln of inv.lines?.data ?? []) {
        const ps0 = ln.period?.start ?? inv.created;
        const pe0 = ln.period?.end ?? ps0;
        const nm = Math.max(1, Math.round((pe0 - ps0) / (86400 * 30.44)));
        const a0 = (ln.amount ?? 0) / 100;
        pe.push({ ps: ps0, n: nm, m: _cfac(inv) * (cur === "INR" ? a0 / _INR_USD : a0) / nm });
      }
    }
    hasMore = page.has_more;
    startingAfter = page.data.length > 0 ? page.data[page.data.length - 1].id : undefined;
    if (!page.data.length) hasMore = false;
  }
}

export async function getOutstandingWithClassification(
  metaMap: CustomerMetaMap,
  initialSubMap: Map<string, { initialSub: number }>,
  _churnDomains: Set<string> = new Set(),
  onbStatus: OnbStatus = { byId: new Map(), byDomain: new Map() },
  tracker?: PlanTracker,
  includeAll: boolean = false
): Promise<CustomerClassification[]> {
  const { india, us } = getStripeClients();
  if (includeAll) planEvents.clear();
const _perAcct = async (s: Stripe, label: "India" | "US") => {
    const open = await _fetchOpenAggs(s, label, metaMap);
    const canceled = new Set<string>();
    const info = new Map<string, { coverEnd: number; monthly: number }>();
    const subs = await _fetchActivePlanMap(s, canceled);
    const months = await _fetchOpenMonths(s);
    let paid: Map<string, number>;
    if (includeAll) {
      // Plan Changes tab: classify EVERY Stripe customer (paid-up and inactive too) with the same rules as the Trackers.
      const everyone = await _fetchEveryCustomer(s);
      for (const [cid, nm] of everyone) {
        if (open.has(cid)) continue;
        const meta = metaMap.get(cid);
        open.set(cid, { customer_id: cid, account: label, customer_name: nm || "Unknown", domain: meta?.domain ?? "", cs_email: meta?.cs_email ?? "", currency: "USD", customer_status: meta?.status ?? "", d0_30: 0, d31_60: 0, d61_90: 0, d91_180: 0, d180plus: 0 });
      }
      paid = await _fetchPaidAllWithInfo(s, info);
await _collectOpenEvents(s);
    } else {
      paid = await _fetchPaidCountsFor(s, [...open.keys()], info);
    }
    return { open, subs, months, paid, canceled, info };
  };
  const [_I, _U] = await Promise.all([_perAcct(india, "India"), _perAcct(us, "US")]);
  const indiaOpen = _I.open, usOpen = _U.open, indiaSubs = _I.subs, usSubs = _U.subs;
  const indiaMonths = _I.months, usMonths = _U.months, indiaPaid = _I.paid, usPaid = _U.paid;
  const monthsAll = new Map<string, Record<string, number[]>>([...indiaMonths, ...usMonths]);
  const canceledAll = new Set<string>([..._I.canceled, ..._U.canceled]);
  const infoAll = new Map<string, { coverEnd: number; monthly: number }>([..._I.info, ..._U.info]);

  const results: CustomerClassification[] = [];

  const pairs: Array<["India" | "US", Map<string, { customer_id: string; account: "India" | "US"; customer_name: string; domain: string; cs_email: string; currency: string; customer_status: string; d0_30: number; d31_60: number; d61_90: number; d91_180: number; d180plus: number }>, Map<string, number>, Map<string, number>]> = [
    ["India", indiaOpen, indiaPaid, indiaSubs],
    ["US", usOpen, usPaid, usSubs],
  ];

  for (const [, openMap, paidMap, subMap] of pairs) {
    for (const [cid, agg] of openMap) {
      const paidCount = paidMap.get(cid) ?? 0;
      const hasLiveSub = subMap.has(cid);
const inf = infoAll.get(cid);
const currentPlanUsd = hasLiveSub ? (subMap.get(cid) ?? 0) : (inf?.monthly ?? 0);
      // Status comes from the Customer Domain sheet (falling back to the Onboarding Tracker) - never assumed from Stripe.
const rawStatus = (agg.customer_status || onbStatus.byId.get(cid) || onbStatus.byDomain.get(normDomain(agg.domain ?? "")) || "").trim();
const _st = rawStatus.toLowerCase();
const _isDropOff = _st.includes("drop off");
const subscriptionActive = !(_st === "churned" || _st === "inactive" || _isDropOff);
      const domain = (agg.domain ?? "").toLowerCase().trim();
      const initialInfo = domain ? initialSubMap.get(domain) : undefined;
      const initialPlanUsd = Math.max(initialInfo?.initialSub ?? 0, (await _getCredBase()).get(cid) ?? 0);

      let classification: TrackerClassification;
      if (!rawStatus) {
// Not in the Onboarding Tracker / Customer Domain sheet: kept apart, status is never assumed.
classification = "unmapped";
} else if (!subscriptionActive) {
      // Only canceled subscriptions are inactive: <=3 paid = PODO, else churned
      // PODO = churned with 3 or fewer paid invoices (tracked separately); otherwise Churned.
classification = paidCount <= 3 ? "podo" : "churned";
    } else if (initialPlanUsd > 0 && currentPlanUsd > initialPlanUsd * _UPSELL_THR) {
        classification = "upsell";
      } else {
      classification = paidCount >= 3 ? "active3plus" : "new";
    }

      const totalUsd = agg.d0_30 + agg.d31_60 + agg.d61_90 + agg.d91_180 + agg.d180plus;
      results.push({
        customer_id: cid,
        account: agg.account,
        customer_name: agg.customer_name,
        domain: agg.domain,
        cs_email: agg.cs_email,
        currency: agg.currency,
        customer_status: rawStatus,
        check: (() => {
        if (!tracker) return "n/a";
        const _dk = normDomain(agg.domain ?? "");
        const _inChurn = tracker.churn.get(cid) ?? tracker.churn.get(_dk);
        const _inPodo = tracker.podo.get(cid) ?? tracker.podo.get(_dk);
        const _inUp = tracker.upsell.get(cid) ?? tracker.upsell.get(_dk);
        const _inDown = tracker.downgrade.get(cid) ?? tracker.downgrade.get(_dk);
        const _n: string[] = [];
        if (classification === "churned" || classification === "podo") {
          if (!_inChurn && !_inPodo) _n.push("Inactive in sheet/Stripe but not filed in Churn/PODO tracker");
          else if (classification === "churned" && _inPodo && !_inChurn) _n.push("Tracker has PODO but paid>3 so Churn");
          else if (classification === "podo" && _inChurn && !_inPodo) _n.push("Tracker has Churn but paid<=3 so PODO");
        } else if (classification !== "unmapped") {
          if (_inChurn || _inPodo) _n.push("Active in sheet but filed as Churn/PODO in tracker");
          if (!hasLiveSub) _n.push("No live Stripe subscription but sheet Active");
        }
        if (classification === "upsell" && !_inUp) _n.push("Upsell in Stripe, not in Upsell tracker");
        else if (classification !== "upsell" && _inUp) _n.push("Upsell in tracker, not >5% in Stripe");
        if (_inDown) _n.push("Downgrade filed in tracker");
        return _n.join("; ") || "OK";
      })(),
      subscription_active: subscriptionActive,
        paid_invoice_count: paidCount,
        current_plan_usd: Math.round(currentPlanUsd),
        initial_plan_usd: Math.round(initialPlanUsd),
        outstanding_total_usd: Math.round(totalUsd),
        d0_30: Math.round(agg.d0_30),
        d31_60: Math.round(agg.d31_60),
        d61_90: Math.round(agg.d61_90),
        d91_180: Math.round(agg.d91_180),
        d180plus: Math.round(agg.d180plus),
classification,
by_month: monthsAll.get(cid) ?? {},
});
    }
  }

  // Upsell customers: decide per open invoice whether it is an initial-subscription invoice or an upsell invoice.
  // An invoice close to the initial monthly amount = initial; close to the upsell increment = upsell (billed separately);
  // only an invoice larger than the initial amount (upsell clubbed into it) is split into the two parts.
  const _upRows = results.filter(r => r.classification === "upsell" && r.current_plan_usd > 0);
  if (_upRows.length) {
    const { india, us } = getStripeClients();
    const [_li, _lu] = await Promise.all([_fetchOpenInvList(india), _fetchOpenInvList(us)]);
    const _extra: CustomerClassification[] = [];
    const _near = (a: number, b: number) => b > 0 && Math.abs(a - b) <= b * 0.05;
    const _add = (m: Record<string, number[]>, ym: string, b: number, v: number) => { if (!m[ym]) m[ym] = [0, 0, 0, 0, 0]; m[ym][b] += v; };
    const _rnd = (m: Record<string, number[]>) => { const o: Record<string, number[]> = {}; for (const k of Object.keys(m)) o[k] = m[k].map(x => Math.round(x)); return o; };
    for (const r of _upRows) {
      const invs = _li.get(r.customer_id) ?? _lu.get(r.customer_id) ?? [];
      if (!invs.length) continue;
      const initM = r.initial_plan_usd;
      const inc = Math.max(0, r.current_plan_usd - initM);
      const I = [0, 0, 0, 0, 0], U = [0, 0, 0, 0, 0];
      const Im: Record<string, number[]> = {}, Um: Record<string, number[]> = {};
      for (const v of invs) {
        let ip = 0, up = 0;
        if (v.upf >= 0) { up = v.amt * v.upf; ip = v.amt - up; } else if (_near(v.amt, initM)) ip = v.amt;
        else if (_near(v.amt, inc)) up = v.amt;
        else if (initM > 0 && v.amt > initM * _UPSELL_THR) { ip = initM; up = v.amt - initM; }
        else ip = v.amt;
        I[v.b] += ip; U[v.b] += up;
        if (ip) _add(Im, v.ym, v.b, ip);
        if (up) _add(Um, v.ym, v.b, up);
      }
      const sum = (a: number[]) => Math.round(a.reduce((x, y) => x + y, 0));
      const initRow: CustomerClassification = {
        ...r,
        classification: (r.paid_invoice_count >= 3 ? "active3plus" : "new") as TrackerClassification,
        outstanding_total_usd: sum(I),
        d0_30: Math.round(I[0]), d31_60: Math.round(I[1]), d61_90: Math.round(I[2]), d91_180: Math.round(I[3]), d180plus: Math.round(I[4]),
        by_month: _rnd(Im),
      };
      r.outstanding_total_usd = sum(U);
      r.d0_30 = Math.round(U[0]); r.d31_60 = Math.round(U[1]); r.d61_90 = Math.round(U[2]); r.d91_180 = Math.round(U[3]); r.d180plus = Math.round(U[4]);
      r.by_month = _rnd(Um);
      if (initRow.outstanding_total_usd > 0) _extra.push(initRow);
    }
    results.push(..._extra);
    if (!includeAll) for (let i = results.length - 1; i >= 0; i--) if (results[i].classification === "upsell" && results[i].outstanding_total_usd <= 0) results.splice(i, 1);
  }
  return results.sort((a, b) => b.outstanding_total_usd - a.outstanding_total_usd);
}
