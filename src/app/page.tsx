"use client";
import { useEffect, useState, useMemo, useCallback } from "react";
import * as XLSX from "xlsx";
import type { InvoiceRow, AgingBucket, AllCustomer, AllCustomerInvoice } from "@/lib/stripe";
import type { InvoiceDumpRow } from "@/app/api/invoice-dump/route";
import type { CnDumpRow } from "@/app/api/credit-notes/route";

// ── Plan-change (upgrade/downgrade) API types ─────────────────────────────────
interface PlanChangeRow {
  detected_at: string;
  customer_id: string;
  account: string;
  customer_name: string;
  domain: string;
  business: string;
  cs_email: string;
  change_type: string; // "Upgrade" | "Downgrade" | "Currency Switch" | "Plan Changed"
  previous_value: number;
  new_value: number;
  previous_currency: string;
  new_currency: string;
  previous_plan: string;
  new_plan: string;
}
interface PlanCurrentRow {
  customer_id: string;
  account: string;
  customer_name: string;
  domain: string;
  business: string;
  cs_email: string;
  currency: string;
  plan_value: number;
  plan_summary: string;
  status: string; // "Baseline" | "No Change" | "Upgrade" | "Downgrade" | "Currency Switch" | "Plan Changed"
}
interface PlanChangesApiResponse {
  changes: PlanChangeRow[];
  current?: PlanCurrentRow[];
  asOf: string;
  newly_detected?: number;
  subscriptions_found?: number;
}

// ── Collection sequence log ───────────────────────────────────────────────────
interface CollectionEntry {
  id: string;
  date: string;
  seqLabel: string;
  reason: string;
  solution: string;
  notes: string;
  status: "sent" | "responded" | "escalated" | "resolved";
}

// ── API interfaces ─────────────────────────────────────────────────────────────
interface InvoiceRowWithUsd extends InvoiceRow { amount_usd: number; }
interface CustomerDSOWithUsd {
  customer_id: string;
  customer_name: string;
  customer_email: string;
  domain: string;
  business: string;
  cs_email: string;
  customer_status: string;
  account: "India" | "US";
  currency: string;
  total_outstanding: number;
  total_outstanding_usd: number;
  total_outstanding_ex_tax: number;
  latest_invoice_amt_ex_tax: number;
  total_sales_12m_usd: number;
  sales_3m_usd: number;
  dso_days: number;
  invoice_count: number;
  collection_method: "charge_automatically" | "send_invoice";
}
interface ApiResponse {
  invoices: InvoiceRowWithUsd[];
  dso: CustomerDSOWithUsd[];
  inrPerUsd: number;
}
interface AllCustomersApiResponse {
  customers: AllCustomer[];
}

// ── Row built from invoices ───────────────────────────────────────────────────
interface CustRow {
  key: string;
  customer_name: string; customer_email: string;
  domain: string; customer_status: string;
  business: string; cs_email: string; account: "India" | "US";
  b0_30: number; b31_60: number; b61_90: number;
  b90_180: number; b180plus: number;
  total: number; invoice_count: number; dso_days: number;
  total_outstanding_ex_tax: number;
  latest_invoice_amt_ex_tax: number;
  collection_method: "charge_automatically" | "send_invoice";
  sales_3m_usd: number;
}

// ── Formatting / colour helpers ───────────────────────────────────────────────
const fmtUSD = (n: number) =>
  new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", maximumFractionDigits: 0 }).format(n);

const fmtDate = (d: string | null | undefined) => {
  if (!d) return "—";
  const [y, m, day] = d.split("-");
  const months = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  return `${months[parseInt(m) - 1]} ${parseInt(day)}, ${y}`;
};

const AGING_COLORS: Record<AgingBucket, string> = {
  "0-30": "#64748b",
  "31-60": "#b45309",
  "61-90": "#c2410c",
  "90-180": "#b91c1c",
  "180+": "#7f1d1d",
};
const agingColor = (b: AgingBucket) => AGING_COLORS[b];
const BUCKETS: AgingBucket[] = ["0-30", "31-60", "61-90", "90-180", "180+"];

function statusStyle(s: string): React.CSSProperties {
  const base: React.CSSProperties = { borderRadius: 20, padding: "3px 10px", fontSize: 13, fontWeight: 700, display: "inline-block" };
  if (s === "Active")   return { ...base, color: "#166534", background: "#f0fdf4", border: "1px solid #bbf7d0", borderRadius: 6, fontSize: 12, fontWeight: 600 };
  if (s === "Inactive") return { ...base, color: "#64748b", background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 6, fontSize: 12, fontWeight: 600 };
  if (s === "Churned")  return { ...base, color: "#991b1b", background: "#fef2f2", border: "1px solid #fecaca", borderRadius: 6, fontSize: 12, fontWeight: 600 };
  return { ...base, color: "#374151", background: "#f3f4f6", border: "1px solid #d1d5db" };
}

const BIZ_PALETTE: [string, string, string][] = [
  ["#334155", "#f1f5f9", "#e2e8f0"],
  ["#334155", "#f1f5f9", "#e2e8f0"],
  ["#334155", "#f1f5f9", "#e2e8f0"],
  ["#334155", "#f1f5f9", "#e2e8f0"],
  ["#334155", "#f1f5f9", "#e2e8f0"],
  ["#334155", "#f1f5f9", "#e2e8f0"],
];
function bizColor(text: string): [string, string, string] {
  const idx = text.split("").reduce((a, c) => a + c.charCodeAt(0), 0) % BIZ_PALETTE.length;
  return BIZ_PALETTE[idx];
}
const acctStyle = (_a: string): React.CSSProperties =>
  ({ background: "#f8fafc", color: "#475569", padding: "2px 8px", borderRadius: 4, fontSize: 12, fontWeight: 600, border: "1px solid #e2e8f0" });

function dsoColor(d: number) {
  if (d > 90) return "#b91c1c";
  if (d > 60) return "#92400e";
  if (d > 30) return "#78350f";
  return "#166534";
}
function dsoBg(d: number) {
  if (d > 90) return "#fef2f2";
  if (d > 60) return "#fefce8";
  if (d > 30) return "#fefce8";
  return "#f0fdf4";
}

function invoiceStatusStyle(s: string): React.CSSProperties {
  const base: React.CSSProperties = { borderRadius: 20, padding: "2px 9px", fontSize: 13, fontWeight: 700, display: "inline-block" };
  if (s === "paid")          return { ...base, color: "#065f46", background: "#d1fae5", border: "1px solid #6ee7b7" };
  if (s === "open")          return { ...base, color: "#92400e", background: "#fef3c7", border: "1px solid #fcd34d" };
  if (s === "void")          return { ...base, color: "#64748b", background: "#f1f5f9", border: "1px solid #cbd5e1" };
  if (s === "uncollectible") return { ...base, color: "#7f1d1d", background: "#fee2e2", border: "1px solid #fca5a5" };
  return { ...base, color: "#374151", background: "#f3f4f6", border: "1px solid #d1d5db" };
}

// ── Collection sequence constants ─────────────────────────────────────────────
const COL_REASONS = [
  "Customer Dispute / Invoice Incorrect",
  "Cash Flow Issues",
  "Awaiting Internal Approval",
  "Banking / Payment System Issues",
  "Customer Unresponsive / No Reply",
  "Contract / Terms Negotiation",
  "Service Delivery Issue",
  "Partial Payment Arranged",
  "Customer Requested Extension",
  "Other / See Notes",
];
const COL_SOLUTIONS = [
  "Sent Payment Link",
  "Offered EMI / Payment Plan",
  "Extended Net Terms",
  "Sent Revised Invoice / Credit Note",
  "Escalated to CSM",
  "Escalated to Finance Head",
  "Escalated to Legal",
  "Scheduled Payment Call",
  "Partial Payment Accepted",
  "Suspended Service Warning",
  "Other / See Notes",
];
const COL_SEQ_LABELS = [
  "Email 1 — Initial Reminder",
  "Email 2 — Follow-up",
  "Email 3 — Firm Reminder",
  "Email 4 — Final Notice",
  "Phone Call",
  "Escalation — CSM",
  "Escalation — Management",
  "Legal Notice",
  "Custom",
];
const COL_STATUSES: { key: CollectionEntry["status"]; label: string; color: string }[] = [
  { key: "sent",      label: "Sent",      color: "#0ea5e9" },
  { key: "responded", label: "Responded", color: "#f59e0b" },
  { key: "escalated", label: "Escalated", color: "#ef4444" },
  { key: "resolved",  label: "Resolved",  color: "#10b981" },
];

function CollectionLog({ custKey, domain }: { custKey: string; domain: string }) {
  const storageKey = `col_log_${custKey}`;
  const [entries, setEntries] = useState<CollectionEntry[]>(() => {
    try { return JSON.parse(localStorage.getItem(storageKey) ?? "[]"); } catch { return []; }
  });
  const nextSeqIdx = Math.min(entries.length, COL_SEQ_LABELS.length - 1);
  const [seqLabel,  setSeqLabel]  = useState(() => COL_SEQ_LABELS[nextSeqIdx]);
  const [reason,    setReason]    = useState("");
  const [solution,  setSolution]  = useState("");
  const [notes,     setNotes]     = useState("");
  const [status,    setStatus]    = useState<CollectionEntry["status"]>("sent");

  function addEntry() {
    if (!reason && !solution && !notes) return;
    const entry: CollectionEntry = {
      id: `${Date.now()}-${Math.random().toString(36).slice(2)}`,
      date: new Date().toISOString().split("T")[0],
      seqLabel,
      reason:   reason   || "—",
      solution: solution || "—",
      notes,
      status,
    };
    const updated = [...entries, entry];
    setEntries(updated);
    try { localStorage.setItem(storageKey, JSON.stringify(updated)); } catch {}
    const nextIdx = Math.min(updated.length, COL_SEQ_LABELS.length - 1);
    setSeqLabel(COL_SEQ_LABELS[nextIdx]);
    setReason(""); setSolution(""); setNotes(""); setStatus("sent");
  }

  function removeEntry(id: string) {
    const updated = entries.filter(e => e.id !== id);
    setEntries(updated);
    try { localStorage.setItem(storageKey, JSON.stringify(updated)); } catch {}
  }

  const statusMeta = (s: CollectionEntry["status"]) =>
    COL_STATUSES.find(x => x.key === s) ?? COL_STATUSES[0];

  return (
    <div style={{ fontFamily: "inherit" }}>
      <div style={{ fontSize: 13, fontWeight: 800, color: "#4338ca", marginBottom: 12, display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
        📬 Collection Sequence
        <span style={{ fontWeight: 600, color: "#64748b" }}>{domain}</span>
        <span style={{ fontSize: 13, background: "#ede9fe", color: "#6366f1", borderRadius: 20, padding: "2px 8px", fontWeight: 700 }}>
          {entries.length} {entries.length === 1 ? "touchpoint" : "touchpoints"}
        </span>
      </div>

      {/* Timeline */}
      {entries.length === 0 && (
        <div style={{ color: "#94a3b8", fontSize: 12, marginBottom: 12 }}>
          No collection touchpoints logged yet. Add the first one below.
        </div>
      )}
      {entries.length > 0 && (
        <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 16 }}>
          {entries.map((e, idx) => {
            const sm = statusMeta(e.status);
            return (
              <div key={e.id} style={{ display: "flex", gap: 12, alignItems: "flex-start" }}>
                <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 2, flexShrink: 0 }}>
                  <div style={{ width: 28, height: 28, borderRadius: "50%", background: "#ede9fe", color: "#6366f1", fontSize: 13, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center" }}>{idx + 1}</div>
                  {idx < entries.length - 1 && <div style={{ width: 2, height: 20, background: "#e2e8f0" }} />}
                </div>
                <div style={{ background: "#fff", border: "1px solid #e2e8f0", borderRadius: 10, padding: "10px 14px", flex: 1, boxShadow: "0 1px 3px rgba(0,0,0,0.04)" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6, flexWrap: "wrap" }}>
                    <span style={{ fontSize: 13, fontWeight: 800, color: "#4338ca" }}>{e.seqLabel}</span>
                    <span style={{ fontSize: 10, color: "#94a3b8" }}>{fmtDate(e.date)}</span>
                    <span style={{ fontSize: 10, fontWeight: 700, color: sm.color, background: sm.color + "18", borderRadius: 10, padding: "1px 7px", border: `1px solid ${sm.color}44` }}>
                      {sm.label}
                    </span>
                    <button onClick={() => removeEntry(e.id)}
                      style={{ marginLeft: "auto", fontSize: 10, background: "none", border: "none", color: "#ef4444", cursor: "pointer", padding: "2px 4px" }}
                      title="Delete">✕</button>
                  </div>
                  <div style={{ display: "flex", gap: 20, flexWrap: "wrap", fontSize: 12 }}>
                    {e.reason !== "—" && (
                      <div>
                        <div style={{ fontSize: 10, color: "#94a3b8", fontWeight: 700, textTransform: "uppercase" as const, letterSpacing: 0.5 }}>Reason</div>
                        <div style={{ color: "#ef4444", fontWeight: 600, marginTop: 2 }}>{e.reason}</div>
                      </div>
                    )}
                    {e.solution !== "—" && (
                      <div>
                        <div style={{ fontSize: 10, color: "#94a3b8", fontWeight: 700, textTransform: "uppercase" as const, letterSpacing: 0.5 }}>Solution</div>
                        <div style={{ color: "#059669", fontWeight: 600, marginTop: 2 }}>{e.solution}</div>
                      </div>
                    )}
                    {e.notes && (
                      <div style={{ flex: 1 }}>
                        <div style={{ fontSize: 10, color: "#94a3b8", fontWeight: 700, textTransform: "uppercase" as const, letterSpacing: 0.5 }}>Notes</div>
                        <div style={{ color: "#475569", marginTop: 2 }}>{e.notes}</div>
                      </div>
                    )}
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Add new entry form */}
      <div style={{ background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 10, padding: "14px 16px" }}>
        <div style={{ fontSize: 10, fontWeight: 700, color: "#64748b", textTransform: "uppercase" as const, letterSpacing: 0.5, marginBottom: 10 }}>+ Add Touchpoint</div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "flex-end" }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 4, minWidth: 190 }}>
            <label style={{ fontSize: 10, color: "#64748b", fontWeight: 700 }}>Sequence Step</label>
            <select value={seqLabel} onChange={e => setSeqLabel(e.target.value)}
              style={{ fontSize: 12, border: "1px solid #e2e8f0", borderRadius: 7, padding: "6px 8px", background: "#fff", color: "#0f172a" }}>
              {COL_SEQ_LABELS.map(l => <option key={l} value={l}>{l}</option>)}
            </select>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4, minWidth: 230 }}>
            <label style={{ fontSize: 10, color: "#64748b", fontWeight: 700 }}>Reason for Non-Payment</label>
            <select value={reason} onChange={e => setReason(e.target.value)}
              style={{ fontSize: 12, border: "1px solid #e2e8f0", borderRadius: 7, padding: "6px 8px", background: "#fff", color: reason ? "#0f172a" : "#94a3b8" }}>
              <option value="">Select reason...</option>
              {COL_REASONS.map(r => <option key={r} value={r}>{r}</option>)}
            </select>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4, minWidth: 230 }}>
            <label style={{ fontSize: 10, color: "#64748b", fontWeight: 700 }}>Solution Proposed</label>
            <select value={solution} onChange={e => setSolution(e.target.value)}
              style={{ fontSize: 12, border: "1px solid #e2e8f0", borderRadius: 7, padding: "6px 8px", background: "#fff", color: solution ? "#0f172a" : "#94a3b8" }}>
              <option value="">Select solution...</option>
              {COL_SOLUTIONS.map(s => <option key={s} value={s}>{s}</option>)}
            </select>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4, minWidth: 120 }}>
            <label style={{ fontSize: 10, color: "#64748b", fontWeight: 700 }}>Status</label>
            <select value={status} onChange={e => setStatus(e.target.value as CollectionEntry["status"])}
              style={{ fontSize: 12, border: "1px solid #e2e8f0", borderRadius: 7, padding: "6px 8px", background: "#fff", color: "#0f172a" }}>
              {COL_STATUSES.map(s => <option key={s.key} value={s.key}>{s.label}</option>)}
            </select>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4, flex: 1, minWidth: 160 }}>
            <label style={{ fontSize: 10, color: "#64748b", fontWeight: 700 }}>Notes (optional)</label>
            <input value={notes} onChange={e => setNotes(e.target.value)}
              placeholder="e.g. Customer promised to pay by Dec 5th..."
              onKeyDown={e => { if (e.key === "Enter") addEntry(); }}
              style={{ fontSize: 12, border: "1px solid #e2e8f0", borderRadius: 7, padding: "6px 10px", background: "#fff", color: "#0f172a", outline: "none" }}
            />
          </div>
          <button onClick={addEntry}
            style={{ fontSize: 12, background: "#6366f1", color: "#fff", border: "none", borderRadius: 8, padding: "8px 16px", cursor: "pointer", fontWeight: 700, whiteSpace: "nowrap" as const, flexShrink: 0 }}>
            + Log
          </button>
        </div>
      </div>
    </div>
  );
}

// ── Component ─────────────────────────────────────────────────────────────────
function CustomerTrackerModal({domain,name,onClose,data,loading,allInvoices}:{domain:string;name:string;onClose:()=>void;data:Record<string,{headers:string[];rows:string[][]}>|null;loading:boolean;allInvoices:InvoiceRowWithUsd[];}) {
  const AC5=['#f59e0b','#f97316','#ef4444','#b91c1c','#7f1d1d'];
  const bktOrder=['0-30','31-60','61-90','90-180','180+'];
  const custInvs=allInvoices.filter(inv=>inv.domain===domain||inv.customer_name===name);
  const totalOut=custInvs.reduce((s,inv)=>s+inv.amount_usd,0);
  const TAB_LABELS:Record<string,string>={upsells:'Upsells Pending',onboarding:'Onboarding Drop-offs',active3plus:'Active 3+ Invoices',new:'New (<3 paid)',unmapped:'Not in Onboarding Tracker',churned:'Churned / Inactive',consolidated:'Consolidated'};
  const presentTabs=data?Object.entries(data).filter(([,v])=>v.rows.length>0):[];
  return (
    <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.5)',zIndex:9999,display:'flex',alignItems:'center',justifyContent:'center'}} onClick={onClose}>
      <div style={{background:'#fff',borderRadius:12,padding:24,maxWidth:800,width:'95%',maxHeight:'85vh',overflowY:'auto',boxShadow:'0 20px 60px rgba(0,0,0,0.3)'}} onClick={(e)=>e.stopPropagation()}>
        <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',marginBottom:16}}>
          <div>
            <div style={{fontWeight:700,fontSize:18,color:'#0f172a'}}>{name||domain}</div>
            <a href={'https://'+domain} target="_blank" rel="noreferrer" style={{color:'#3b82f6',fontSize:12,textDecoration:'none'}}>{domain}</a>
          </div>
          <button onClick={onClose} style={{background:'none',border:'none',fontSize:20,cursor:'pointer',color:'#64748b',padding:'0 4px'}}>X</button>
        </div>
        {custInvs.length>0?(
          <div>
            <div style={{fontWeight:600,fontSize:13,color:'#1e40af',background:'#eff6ff',padding:'6px 12px',borderRadius:6,marginBottom:10}}>
              Outstanding Invoices ({custInvs.length}) — Total: {totalOut.toLocaleString('en-US',{style:'currency',currency:'USD',maximumFractionDigits:0})}
            </div>
            <div style={{overflowX:'auto'}}>
              <table style={{width:'100%',borderCollapse:'collapse',fontSize:12}}>
                <thead><tr>{['Invoice #','Invoice Date','Due Date','Days Overdue','Amount (USD)','Aging'].map((h,i)=>(<th key={i} style={{padding:'6px 8px',background:'#f8fafc',color:'#475569',fontWeight:600,textAlign:(i>=3?'right':'left') as 'right'|'left',borderBottom:'1px solid #e2e8f0',whiteSpace:'nowrap'}}>{h}</th>))}</tr></thead>
                <tbody>{[...custInvs].sort((a,b)=>b.days_overdue-a.days_overdue).map((inv,ri)=>{const bI=bktOrder.indexOf(inv.aging_bucket);const col=bI>=0?AC5[Math.min(bI,4)]:'#6b7280';return(<tr key={ri} style={{borderBottom:'1px solid #f1f5f9'}}><td style={{padding:'6px 8px'}}>{inv.invoice_url?<a href={inv.invoice_url} target="_blank" rel="noreferrer" style={{color:'#6366f1',textDecoration:'underline'}}>{inv.invoice_number||inv.id}</a>:(inv.invoice_number||inv.id)}</td><td style={{padding:'6px 8px',color:'#6b7280'}}>{inv.invoice_date||'—'}</td><td style={{padding:'6px 8px',color:'#6b7280'}}>{inv.due_date||'—'}</td><td style={{padding:'6px 8px',textAlign:'right',color:inv.days_overdue>0?col:'#10b981',fontWeight:600}}>{inv.days_overdue>0?inv.days_overdue+'d overdue':'Not due'}</td><td style={{padding:'6px 8px',textAlign:'right',fontWeight:700,color:'#0f172a'}}>{inv.amount_usd.toLocaleString('en-US',{style:'currency',currency:'USD',maximumFractionDigits:0})}</td><td style={{padding:'6px 8px',textAlign:'right'}}><span style={{background:'#fef3c7',color:'#92400e',borderRadius:4,padding:'2px 6px',fontSize:11,fontWeight:600}}>{inv.aging_bucket}</span></td></tr>);})}</tbody>
              </table>
            </div>
          </div>
        ):loading?(
          <div style={{textAlign:'center',padding:32,color:'#64748b'}}>Loading…</div>
        ):(
          <div style={{textAlign:'center',padding:32,color:'#94a3b8'}}>No outstanding invoices found.</div>
        )}
        {presentTabs.length>0&&(
          <div style={{marginTop:16,paddingTop:12,borderTop:'1px solid #e2e8f0',display:'flex',gap:6,flexWrap:'wrap' as const,alignItems:'center'}}>
            <span style={{fontSize:11,color:'#94a3b8',fontWeight:600,marginRight:4}}>Tracker:</span>
            {presentTabs.map(([k])=>(<span key={k} style={{background:'#eff6ff',color:'#1e40af',borderRadius:4,padding:'2px 8px',fontSize:11,fontWeight:600}}>{TAB_LABELS[k]||k}</span>))}
          </div>
        )}
      </div>
    </div>
  );
}

export default function Dashboard() {
  const [data, setData]               = useState<ApiResponse | null>(null);
  const [loading, setLoading]         = useState(true);
  const [refreshing, setRefreshing]   = useState(false);
  const [lastUpdated, setLastUpdated] = useState<string | null>(null);
  const [error, setError]             = useState<string | null>(null);
  const [exporting, setExp]           = useState(false);
  const [sending, setSending]         = useState(false);
  const [msg, setMsg]                 = useState<string | null>(null);
  const [expanded, setExpanded]       = useState<Set<string>>(new Set());
  const [colLogOpen, setColLogOpen]   = useState<Set<string>>(new Set());
  const [sidebarOpen, setSidebarOpen]       = useState(true);
  const [showTopActions, setShowTopActions] = useState(true);
  const [sortCol, setSortCol]         = useState<keyof CustRow>("total");
  const [sortDir, setSortDir]         = useState<"asc" | "desc">("desc");
  const [activeTab, setActiveTab]     = useState<"all" | "active" | "inactive" | "autopay" | "manual" | "ledger" | "planChanges" | "invoiceDump" | "creditNotes" | "trackers">("all");
  const [pmTabExpanded, setPmTabExpanded] = useState(false);

  // ── Admin gate ──────────────────────────────────────────────────────────────
  const [isAdmin,        setIsAdmin]        = useState(() => {
    try { return sessionStorage.getItem("dash_admin") === "1"; } catch { return false; }
  });
  const [showAdminModal, setShowAdminModal] = useState(false);
  const [adminPwInput,   setAdminPwInput]   = useState("");
  const [adminError,     setAdminError]     = useState("");

  // ── Invoice Dump state ──────────────────────────────────────────────────────
  const [invDump,        setInvDump]        = useState<InvoiceDumpRow[] | null>(null);
  const [invDumpLoading, setInvDumpLoading] = useState(false);
  const [invDumpMonth,   setInvDumpMonth]   = useState("");

  // ── Credit Notes state ──────────────────────────────────────────────────────
  const [cnDump,    setCnDump]    = useState<CnDumpRow[] | null>(null);
  const [cnLoading, setCnLoading] = useState(false);
  const [cnMonth,   setCnMonth]   = useState("");

  /** "due_date" = use effective due date (autopay falls back to invoice date).
   *  "invoice_date" = always age from invoice creation date. */
  const [agingMode, setAgingMode] = useState<"due_date" | "invoice_date">("due_date");

  // Filters
  const [search,    setSearch]    = useState("");
  const [acctF,     setAcctF]     = useState("All");
  const [statF,     setStatF]     = useState("All");
  const [bizF,      setBizF]      = useState("All");
  const [csF,       setCsF]       = useState("All");
  const [b0_30F,    setB0_30F]    = useState("All");
  const [b31_60F,   setB31_60F]   = useState("All");
  const [b61_90F,   setB61_90F]   = useState("All");
  const [b90_180F,  setB90_180F]  = useState("All");
  const [b180plusF, setB180plusF] = useState("All");
  const [dsoF,      setDsoF]      = useState("All");
  const [totalF,    setTotalF]    = useState("All");
  const [pmF,       setPmF]       = useState("All");

  // ── Ledger tab state ──────────────────────────────────────────────────────
  const [ledgerData, setLedgerData]       = useState<AllCustomersApiResponse | null>(null);
  const [ledgerLoading, setLedgerLoading] = useState(false);
  const [ledgerError, setLedgerError]     = useState<string | null>(null);
  const [ledgerExpanded, setLedgerExpanded] = useState<Set<string>>(new Set());
  const [ledgerSearch, setLedgerSearch]   = useState("");
  const [ledgerAcctF, setLedgerAcctF]     = useState("All");
  const [ledgerStatF, setLedgerStatF]     = useState("All");
  const [ledgerBizF,  setLedgerBizF]      = useState("All");
  const [ledgerSortCol, setLedgerSortCol] = useState<"latest_invoice_date" | "first_invoice_date" | "customer_name" | "domain">("latest_invoice_date");
  const [ledgerSortDir, setLedgerSortDir] = useState<"asc" | "desc">("desc");

  // ── Plan changes (upgrade/downgrade) tab state ────────────────────────────
  const [planData, setPlanData]       = useState<PlanChangesApiResponse | null>(null);
  const [planLoading, setPlanLoading] = useState(false);
  const [planError, setPlanError]     = useState<string | null>(null);
  const [planSearch, setPlanSearch]   = useState("");
  const [planTypeF, setPlanTypeF]     = useState<"All" | "Upgrade" | "Downgrade" | "Currency Switch" | "Plan Changed">("All");
  const [planAcctF, setPlanAcctF]     = useState("All");
  /** Set of "YYYY-MM" strings. Empty set = no month filter (show all months). */
  const [planMonthsF, setPlanMonthsF] = useState<Set<string>>(new Set());
  const [planMonthPickerOpen, setPlanMonthPickerOpen] = useState(false);

  // ── Plan Changes: view mode + revenue month-over-month state ──────────────
  const [planViewMode, setPlanViewMode] = useState<"tier" | "revenue">("tier");
  const [trackerSubTab, setTrackerSubTab] = useState<"upsells"|"onboarding"|"active3plus"|"new"|"churned"|"unmapped"|"consolidated">("upsells");
  const [trackerData, setTrackerData] = useState<{headers:string[],rows:string[][]}>({headers:[],rows:[]});
  const [trackerLoading, setTrackerLoading] = useState(false);
  const [trackerVersion, setTrackerVersion] = useState(0);
  const [customerModal, setCustomerModal] = useState<{domain:string;name:string}|null>(null);
  const [customerModalData, setCustomerModalData] = useState<Record<string,{headers:string[];rows:string[][]}>|null>(null);
  const [customerModalLoading, setCustomerModalLoading] = useState(false);
  const [expandedCSMs, setExpandedCSMs] = useState<Set<string>>(new Set());
const [trackerRowMonths, setTrackerRowMonths] = useState<Record<string, number[]>[]>([]);
/** Selected "YYYY-MM" invoice-creation months for the Trackers tab. Empty = all months. */
const [trackerMonthsF, setTrackerMonthsF] = useState<Set<string>>(new Set());
const [trackerMonthPickerOpen, setTrackerMonthPickerOpen] = useState(false);
  /** Months selected as columns for the revenue view — NOT empty-means-all like planMonthsF; defaults to the 2 most recent months once data loads. */
  const [revenueMonthsF, setRevenueMonthsF] = useState<Set<string>>(new Set());
  const [revenueMonthPickerOpen, setRevenueMonthPickerOpen] = useState(false);
  const [currentPage, setCurrentPage] = useState(0);
  const PAGE_SIZE = 50;

  // ── Data loading ─────────────────────────────────────────────────────────
  const loadData = useCallback((isRefresh = false) => {
    if (isRefresh) setRefreshing(true); else setLoading(true);
    setError(null);
    // Also bust trackers cache when refreshing so Trackers tab picks up fresh Stripe data
    const _trk: Promise<unknown> = isRefresh ? fetch("/api/trackers?refresh=true", { cache: "no-store" }).catch(()=>{}) : Promise.resolve();
    fetch(isRefresh ? "/api/invoices?bust=1" : "/api/invoices")
      .then(r => r.json())
      .then(d => {
        if (d.error) throw new Error(d.error);
        setData(d);
        setLastUpdated(new Date().toLocaleTimeString("en-IN", { hour: "2-digit", minute: "2-digit", second: "2-digit" }));
      })
      .catch(e => setError(e.message))
      .finally(() => { _trk.finally(() => { setTrackerVersion(v => v + 1); setLoading(false); setRefreshing(false); }); });
  }, []);

  const loadLedger = useCallback((bust = false) => {
    setLedgerLoading(true);
    setLedgerError(null);
    fetch(bust ? "/api/all-customers?bust=1" : "/api/all-customers")
      .then(r => r.json())
      .then(d => {
        if (d.error) throw new Error(d.error);
        setLedgerData(d);
      })
      .catch(e => setLedgerError(e.message))
      .finally(() => setLedgerLoading(false));
  }, []);

  const loadPlanChanges = useCallback(() => {
    setPlanLoading(true);
    setPlanError(null);
    fetch("/api/plan-changes")
      .then(r => r.json())
      .then(d => {
        if (d.error) throw new Error(d.error);
        setPlanData(d);
      })
      .catch(e => setPlanError(e.message))
      .finally(() => setPlanLoading(false));
  }, []);

  useEffect(() => { loadData(false); }, [loadData]);

  // Lazy-load ledger when the tab is first opened
  useEffect(() => {
    if (activeTab === "ledger" && !ledgerData && !ledgerLoading) {
      loadLedger();
    }
  }, [activeTab, ledgerData, ledgerLoading, loadLedger]);

  // Lazy-load plan changes when the tab is first opened
  useEffect(() => {
    if (activeTab === "planChanges" && !planData && !planLoading) {
      loadPlanChanges();
    }
  }, [activeTab, planData, planLoading, loadPlanChanges]);

  // Lazy-load ledger data (reused as the source for the revenue month-over-month view)
  useEffect(() => {
    if (activeTab === "planChanges" && planViewMode === "revenue" && !ledgerData && !ledgerLoading) {
      loadLedger();
    }
  }, [activeTab, planViewMode, ledgerData, ledgerLoading, loadLedger]);

  // ── Invoice Dump loader ─────────────────────────────────────────────────────
  const loadInvDump = useCallback(() => {
    setInvDumpLoading(true);
    fetch("/api/invoice-dump")
      .then(r => r.json()).then((res: { data: InvoiceDumpRow[] }) => { setInvDump(res.data ?? []); setInvDumpLoading(false); })
      .catch(() => setInvDumpLoading(false));
  }, []);

  const loadCnDump = useCallback(() => {
    setCnLoading(true);
    fetch("/api/credit-notes")
      .then(r => r.json()).then((res: { data: CnDumpRow[] }) => { setCnDump(res.data ?? []); setCnLoading(false); })
      .catch(() => setCnLoading(false));
  }, []);

  useEffect(() => {
    if (activeTab === "invoiceDump" && !invDump && !invDumpLoading) loadInvDump();
  }, [activeTab, invDump, invDumpLoading, loadInvDump]);

  useEffect(() => {
    if (activeTab === "creditNotes" && !cnDump && !cnLoading) loadCnDump();
  }, [activeTab, cnDump, cnLoading, loadCnDump]);

  useEffect(() => {
    if (activeTab === "trackers") {
      setExpandedCSMs(new Set());
      setTrackerLoading(true);
      fetch('/api/trackers?tab=' + trackerSubTab + '&v=' + trackerVersion, { cache: 'no-store' })
        .then(r => r.json())
        .then((d: {headers:string[],rows:string[][],rowMonths?:Record<string, number[]>[]}) => { setTrackerData({headers:d.headers,rows:d.rows}); setTrackerRowMonths(d.rowMonths ?? []); setTrackerLoading(false); })
        .catch(() => setTrackerLoading(false));
    }
  }, [activeTab, trackerSubTab, trackerVersion]);

  useEffect(()=>{
    if(!customerModal)return;
    setCustomerModalLoading(true);
    setCustomerModalData(null);
    fetch('/api/trackers?domain='+encodeURIComponent(customerModal.domain))
      .then(r=>r.json())
      .then((d:Record<string,{headers:string[];rows:string[][]}>)=>{setCustomerModalData(d);setCustomerModalLoading(false);})
      .catch(()=>setCustomerModalLoading(false));
  },[customerModal]);

  // No auto-refresh for Invoice Dump / Credit Notes — load once per session, manual refresh only.

  const allInvoices = useMemo(() => data?.invoices ?? [], [data]);

  const autoPayStats = useMemo(() => {
    const allDso  = data?.dso ?? [];
    const autoPay = allDso.filter(d => d.collection_method === "charge_automatically").length;
    const total   = allDso.length;
    return { total, autoPay, manual: total - autoPay, autoPayPct: total > 0 ? Math.round(autoPay / total * 100) : 0 };
  }, [data]);

  const dsoDataMap = useMemo(() => {
    const m = new Map<string, CustomerDSOWithUsd>();
    for (const d of data?.dso ?? []) m.set(`${d.account}::${d.customer_id}`, d);
    return m;
  }, [data]);

  // ── Aging-mode-aware bucket helper ────────────────────────────────────────
  const getBucket = useCallback((inv: InvoiceRowWithUsd) =>
    agingMode === "invoice_date" ? inv.aging_bucket_from_invoice : inv.aging_bucket,
  [agingMode]);

  // Aging bucket totals per customer from open invoices (for payModeCustRows)
  const openInvoiceMap = useMemo(() => {
    const m = new Map<string, { b0_30: number; b31_60: number; b61_90: number; b90_180: number; b180plus: number; total: number; invoice_count: number }>();
    for (const inv of allInvoices) {
      const key = `${inv.account}::${inv.customer_id}`;
      if (!m.has(key)) m.set(key, { b0_30: 0, b31_60: 0, b61_90: 0, b90_180: 0, b180plus: 0, total: 0, invoice_count: 0 });
      const r = m.get(key)!;
      r.total += inv.amount_usd; r.invoice_count++;
      const b = getBucket(inv);
      if      (b === "0-30")   r.b0_30   += inv.amount_usd;
      else if (b === "31-60")  r.b31_60  += inv.amount_usd;
      else if (b === "61-90")  r.b61_90  += inv.amount_usd;
      else if (b === "90-180") r.b90_180 += inv.amount_usd;
      else                     r.b180plus += inv.amount_usd;
    }
    return m;
  }, [allInvoices, getBucket]);

  // ── Cascading filter options ──────────────────────────────────────────────
  const bizTypeOptions = useMemo(() =>
    Array.from(new Set(
      allInvoices
        .filter(i => acctF === "All" || i.account === acctF)
        .filter(i => statF === "All" || i.customer_status === statF)
        .filter(i => csF   === "All" || i.cs_email === csF)
        .map(i => i.business).filter(Boolean)
    )).sort(), [allInvoices, acctF, statF, csF]);

  const csEmailOptions = useMemo(() =>
    Array.from(new Set(
      allInvoices
        .filter(i => acctF === "All" || i.account === acctF)
        .filter(i => statF === "All" || i.customer_status === statF)
        .filter(i => bizF  === "All" || i.business === bizF)
        .map(i => i.cs_email).filter(Boolean)
    )).sort(), [allInvoices, acctF, statF, bizF]);

  const statusOptions = useMemo(() =>
    Array.from(new Set(
      allInvoices
        .filter(i => acctF === "All" || i.account === acctF)
        .filter(i => bizF  === "All" || i.business === bizF)
        .filter(i => csF   === "All" || i.cs_email === csF)
        .map(i => i.customer_status).filter(Boolean)
    )).sort(), [allInvoices, acctF, bizF, csF]);

  // ── Customer rows ─────────────────────────────────────────────────────────
  const custRows = useMemo(() => {
    const map = new Map<string, CustRow>();

    for (const inv of allInvoices) {
      if (acctF !== "All" && inv.account !== acctF) continue;
      if (bizF  !== "All" && inv.business !== bizF) continue;
      if (csF   !== "All" && inv.cs_email !== csF)  continue;
      if (statF !== "All" && inv.customer_status !== statF) continue;
      if (search) {
        const q = search.toLowerCase();
        if (![inv.customer_name, inv.customer_email, inv.domain, inv.business, inv.cs_email]
            .some(v => v?.toLowerCase().includes(q))) continue;
      }
      if (activeTab === "active"   && inv.customer_status !== "Active")              continue;
      if (activeTab === "inactive" && inv.customer_status === "Active")              continue;
      if (activeTab === "autopay"  && inv.collection_method !== "charge_automatically") continue;
      if (activeTab === "manual"   && inv.collection_method !== "send_invoice")      continue;
      if (activeTab !== "autopay" && activeTab !== "manual") {
        if (pmF === "auto"   && inv.collection_method !== "charge_automatically") continue;
        if (pmF === "manual" && inv.collection_method !== "send_invoice")         continue;
      }

      const key = `${inv.account}::${inv.customer_id}`;
      if (!map.has(key)) {
        const dsoData = dsoDataMap.get(key);
        map.set(key, {
          key,
          customer_name:   inv.customer_name,
          customer_email:  inv.customer_email,
          domain:          inv.domain,
          customer_status: inv.customer_status,
          business:        inv.business,
          cs_email:        inv.cs_email,
          account:         inv.account,
          b0_30: 0, b31_60: 0, b61_90: 0, b90_180: 0, b180plus: 0,
          total: 0, invoice_count: 0, dso_days: 0,
          total_outstanding_ex_tax: dsoData?.total_outstanding_ex_tax ?? 0,
          latest_invoice_amt_ex_tax: dsoData?.latest_invoice_amt_ex_tax ?? 0,
          collection_method: dsoData?.collection_method ?? inv.collection_method,
          sales_3m_usd: dsoData?.sales_3m_usd ?? 0,
        });
      }
      const r = map.get(key)!;
      r.total += inv.amount_usd;
      r.invoice_count++;
      // Use the selected aging mode to assign the bucket
      const b = getBucket(inv);
      if      (b === "0-30")   r.b0_30   += inv.amount_usd;
      else if (b === "31-60")  r.b31_60  += inv.amount_usd;
      else if (b === "61-90")  r.b61_90  += inv.amount_usd;
      else if (b === "90-180") r.b90_180 += inv.amount_usd;
      else                     r.b180plus += inv.amount_usd;
    }

    return Array.from(map.values())
      .map(r => {
        const d = dsoDataMap.get(r.key);
        return {
          ...r,
          dso_days: d?.dso_days ?? 0,
          total_outstanding_ex_tax: d?.total_outstanding_ex_tax ?? r.total_outstanding_ex_tax,
          latest_invoice_amt_ex_tax: d?.latest_invoice_amt_ex_tax ?? r.latest_invoice_amt_ex_tax,
        };
      })
      .filter(r => {
        if (b0_30F    === "Has balance" && r.b0_30    <= 0) return false;
        if (b31_60F   === "Has balance" && r.b31_60   <= 0) return false;
        if (b61_90F   === "Has balance" && r.b61_90   <= 0) return false;
        if (b90_180F  === "Has balance" && r.b90_180  <= 0) return false;
        if (b180plusF === "Has balance" && r.b180plus <= 0) return false;
        if (dsoF === "<30d"    && !(r.dso_days > 0 && r.dso_days < 30))     return false;
        if (dsoF === ">30d"    && !(r.dso_days > 30))                        return false;
        if (dsoF === "0–30d"   && !(r.dso_days <= 30))                       return false;
        if (dsoF === "31–60d"  && !(r.dso_days > 30 && r.dso_days <= 60))   return false;
        if (dsoF === "61–90d"  && !(r.dso_days > 60 && r.dso_days <= 90))   return false;
        if (dsoF === ">90d"    && !(r.dso_days > 90))                        return false;
        if (totalF === "<$1k"    && !(r.total < 1000))                       return false;
        if (totalF === "$1k–5k"  && !(r.total >= 1000 && r.total < 5000))   return false;
        if (totalF === "$5k–20k" && !(r.total >= 5000 && r.total < 20000))  return false;
        if (totalF === ">$20k"   && !(r.total >= 20000))                     return false;
        return true;
      })
      .sort((a, b) => {
        const av = a[sortCol], bv = b[sortCol];
        const cmp = typeof av === "number" && typeof bv === "number"
          ? av - bv
          : String(av ?? "").localeCompare(String(bv ?? ""));
        return sortDir === "asc" ? cmp : -cmp;
      });
  }, [allInvoices, dsoDataMap, acctF, bizF, csF, statF, search, activeTab, pmF,
      b0_30F, b31_60F, b61_90F, b90_180F, b180plusF, dsoF, totalF, sortCol, sortDir,
      getBucket]);

  // ── Auto Pay / Manual full customer list ──────────────────────────────────
  const payModeCustRows = useMemo((): CustRow[] => {
    if (activeTab !== "autopay" && activeTab !== "manual") return [];
    const targetCm = activeTab === "autopay" ? "charge_automatically" : "send_invoice";
    return (data?.dso ?? [])
      .filter(d => d.collection_method === targetCm)
      .filter(d => bizF  === "All" || d.business === bizF)
      .filter(d => acctF === "All" || d.account  === acctF)
      .filter(d => statF === "All" || d.customer_status === statF)
      .filter(d => csF   === "All" || d.cs_email  === csF)
      .filter(d => {
        if (!search) return true;
        const q = search.toLowerCase();
        return [d.customer_name, d.customer_email, d.domain, d.business, d.cs_email]
          .some(v => v?.toLowerCase().includes(q));
      })
      .map(d => {
        const key  = `${d.account}::${d.customer_id}`;
        const open = openInvoiceMap.get(key) ?? { b0_30: 0, b31_60: 0, b61_90: 0, b90_180: 0, b180plus: 0, total: 0, invoice_count: 0 };
        return {
          key,
          customer_name:    d.customer_name,
          customer_email:   d.customer_email,
          domain:           d.domain,
          customer_status:  d.customer_status,
          business:         d.business,
          cs_email:         d.cs_email,
          account:          d.account,
          b0_30:     open.b0_30,
          b31_60:    open.b31_60,
          b61_90:    open.b61_90,
          b90_180:   open.b90_180,
          b180plus:  open.b180plus,
          total:         open.total,
          invoice_count: open.invoice_count,
          dso_days:      d.dso_days,
          total_outstanding_ex_tax:  d.total_outstanding_ex_tax  ?? 0,
          latest_invoice_amt_ex_tax: d.latest_invoice_amt_ex_tax ?? 0,
          collection_method: d.collection_method,
          sales_3m_usd:  d.sales_3m_usd,
        };
      })
      .sort((a, b) => {
        const av = a[sortCol], bv = b[sortCol];
        const cmp = typeof av === "number" && typeof bv === "number"
          ? av - bv : String(av ?? "").localeCompare(String(bv ?? ""));
        return sortDir === "asc" ? cmp : -cmp;
      });
  }, [activeTab, data, bizF, acctF, statF, csF, search, openInvoiceMap, sortCol, sortDir]);

  const displayRows = (activeTab === "autopay" || activeTab === "manual") ? payModeCustRows : custRows;
  const paginatedRows = displayRows.slice(currentPage * PAGE_SIZE, (currentPage + 1) * PAGE_SIZE);

  const invoicesByKey = useMemo(() => {
    const m = new Map<string, InvoiceRowWithUsd[]>();
    for (const inv of allInvoices) {
      const k = `${inv.account}::${inv.customer_id}`;
      if (!m.has(k)) m.set(k, []);
      m.get(k)!.push(inv);
    }
    return m;
  }, [allInvoices]);

  // ── Derived stats ─────────────────────────────────────────────────────────
  const grandTotal   = useMemo(() => displayRows.reduce((s, r) => s + r.total, 0), [displayRows]);
  const pastDueCnt   = useMemo(() => displayRows.filter(r => r.b31_60 + r.b61_90 + r.b90_180 + r.b180plus > 0).length, [displayRows]);
  const agingTot     = useMemo(() => {
    const m: Record<AgingBucket, number> = { "0-30": 0, "31-60": 0, "61-90": 0, "90-180": 0, "180+": 0 };
    displayRows.forEach(r => { m["0-30"] += r.b0_30; m["31-60"] += r.b31_60; m["61-90"] += r.b61_90; m["90-180"] += r.b90_180; m["180+"] += r.b180plus; });
    return m;
  }, [displayRows]);

  const aggregateDSO = useMemo(() => {
    // Same formula as per-customer DSO: Σ outstanding_ex_tax / (Σ latest_invoice_ex_tax / 30)
    const withDso = displayRows.filter(r => r.dso_days > 0);
    const totalExTax   = withDso.reduce((s, r) => s + r.total_outstanding_ex_tax,  0);
    const totalLastInv = withDso.reduce((s, r) => s + r.latest_invoice_amt_ex_tax, 0);
    const dailyMrr = totalLastInv / 30;
    return totalExTax > 0 && dailyMrr > 0 ? Math.round(totalExTax / dailyMrr) : 0;
  }, [displayRows]);

  const bizStats = useMemo(() => {
    const map = new Map<string, {
      total: number; count: number;
      totalExTax: number; totalLastInv: number;
      b0_30: number; b31_60: number; b61_90: number; b90_180: number; b180plus: number;
      autoPay: number; manualPay: number; sales_3m: number;
    }>();
    for (const r of displayRows) {
      const biz = r.business || "Other";
      if (!map.has(biz)) map.set(biz, { total: 0, count: 0, totalExTax: 0, totalLastInv: 0, b0_30: 0, b31_60: 0, b61_90: 0, b90_180: 0, b180plus: 0, autoPay: 0, manualPay: 0, sales_3m: 0 });
      const b = map.get(biz)!;
      b.total += r.total; b.count++;
      if (r.dso_days > 0) {
        b.totalExTax   += r.total_outstanding_ex_tax;
        b.totalLastInv += r.latest_invoice_amt_ex_tax;
      }
      b.b0_30 += r.b0_30; b.b31_60 += r.b31_60; b.b61_90 += r.b61_90; b.b90_180 += r.b90_180; b.b180plus += r.b180plus;
      if (r.collection_method === "charge_automatically") b.autoPay++; else b.manualPay++;
      b.sales_3m += r.sales_3m_usd;
    }
    return Array.from(map.entries()).map(([biz, v]) => ({
      biz,
      total: v.total, count: v.count,
      dso: v.totalLastInv > 0 ? Math.round(v.totalExTax / (v.totalLastInv / 30)) : 0,
      b0_30: v.b0_30, b31_60: v.b31_60, b61_90: v.b61_90, b90_180: v.b90_180, b180plus: v.b180plus,
      autoPay: v.autoPay, manualPay: v.manualPay,
      autoPayPct: v.count > 0 ? Math.round(v.autoPay / v.count * 100) : 0,
      manualPayPct: v.count > 0 ? Math.round(v.manualPay / v.count * 100) : 0,
      sales_3m: v.sales_3m,
    })).sort((a, b) => b.total - a.total);
  }, [displayRows]);

  // ── Ledger filtered rows ──────────────────────────────────────────────────
  const ledgerRows = useMemo(() => {
    const customers = ledgerData?.customers ?? [];
    return customers
      .filter(c => ledgerAcctF === "All" || c.account === ledgerAcctF)
      .filter(c => ledgerStatF === "All" || c.customer_status === ledgerStatF)
      .filter(c => ledgerBizF  === "All" || c.business === ledgerBizF)
      .filter(c => {
        if (!ledgerSearch) return true;
        const q = ledgerSearch.toLowerCase();
        return [c.domain, c.customer_name, c.customer_email, c.business, c.cs_email]
          .some(v => v?.toLowerCase().includes(q));
      })
      .sort((a, b) => {
        const av = a[ledgerSortCol] ?? "";
        const bv = b[ledgerSortCol] ?? "";
        const cmp = String(av).localeCompare(String(bv));
        return ledgerSortDir === "asc" ? cmp : -cmp;
      });
  }, [ledgerData, ledgerAcctF, ledgerStatF, ledgerBizF, ledgerSearch, ledgerSortCol, ledgerSortDir]);

  const ledgerBizOptions = useMemo(() =>
    Array.from(new Set((ledgerData?.customers ?? []).map(c => c.business).filter(Boolean))).sort(),
  [ledgerData]);

  const ledgerStatOptions = useMemo(() =>
    Array.from(new Set((ledgerData?.customers ?? []).map(c => c.customer_status).filter(Boolean))).sort(),
  [ledgerData]);

  // ── Plan changes filtered rows ────────────────────────────────────────────
  const planMonthOptions = useMemo(() => {
    const months = new Set<string>();
    for (const c of planData?.changes ?? []) {
      const ym = c.detected_at?.slice(0, 7); // "YYYY-MM"
      if (ym) months.add(ym);
    }
    return Array.from(months).sort().reverse();
  }, [planData]);

  const planMonthLabel = (ym: string) => {
    const [y, m] = ym.split("-");
    const months = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
    return `${months[parseInt(m) - 1]} ${y}`;
  };

  function togglePlanMonth(ym: string) {
    setPlanMonthsF(prev => {
      const n = new Set(prev);
      n.has(ym) ? n.delete(ym) : n.add(ym);
      return n;
    });
  }

  const planRows = useMemo(() => {
    const changes = planData?.changes ?? [];
    return changes
      .filter(c => planAcctF === "All" || c.account === planAcctF)
      .filter(c => planTypeF === "All" || c.change_type === planTypeF)
      .filter(c => planMonthsF.size === 0 || planMonthsF.has(c.detected_at?.slice(0, 7)))
      .filter(c => {
        if (!planSearch) return true;
        const q = planSearch.toLowerCase();
        return [c.customer_name, c.domain, c.business, c.cs_email]
          .some(v => v?.toLowerCase().includes(q));
      });
  }, [planData, planAcctF, planTypeF, planMonthsF, planSearch]);

  const planCountBase = useMemo(() => {
    const changes = planData?.changes ?? [];
    return changes
      .filter(c => planAcctF === "All" || c.account === planAcctF)
      .filter(c => planMonthsF.size === 0 || planMonthsF.has(c.detected_at?.slice(0, 7)));
  }, [planData, planAcctF, planMonthsF]);
  const planUpgradeCount   = useMemo(() => planCountBase.filter(c => c.change_type === "Upgrade").length, [planCountBase]);
  const planDowngradeCount = useMemo(() => planCountBase.filter(c => c.change_type === "Downgrade").length, [planCountBase]);

  // ── Current subscription snapshot (so the tab isn't empty before a 2nd check exists) ──
  const planCurrentRows = useMemo(() => {
    const rows = planData?.current ?? [];
    return rows
      .filter(c => planAcctF === "All" || c.account === planAcctF)
      .filter(c => {
        if (!planSearch) return true;
        const q = planSearch.toLowerCase();
        return [c.customer_name, c.domain, c.business, c.cs_email].some(v => v?.toLowerCase().includes(q));
      })
      .sort((a, b) => (a.domain || a.customer_name).localeCompare(b.domain || b.customer_name));
  }, [planData, planAcctF, planSearch]);

  // ── Revenue month-over-month (invoiced amount, native currency, per calendar month) ──
  // NOTE: this is ex-GST, ex-credit-note revenue, specifically for MRR/upsell/downgrade/churn tracking.
  // The Outstanding Invoices / DSO / All Customers Data tabs elsewhere stay as-is on purpose.
  const INDIA_GST_RATE = 0.18;
  /** Revenue actually recognized for one invoice: nets out any Credit Notes first (a fully-credited
   *  invoice = no sale, contributes 0), then strips GST for India (Stripe's own tax figure when available,
   *  proportionally scaled down if the invoice was partially credited; otherwise assumes 18% is baked in). */
  function recognizedRevenue(inv: AllCustomerInvoice, account: "India" | "US"): number {
    const netGross = Math.max(0, inv.amount - (inv.credited ?? 0)); // credit note reduces/zeroes the sale
    if (account !== "India") return netGross;
    if (netGross === 0) return 0;
    if (inv.tax && inv.tax > 0) {
      // Scale the known tax figure down by the same proportion that was credited, so a partial
      // credit note doesn't leave a disproportionate amount of tax behind.
      const creditRatio = inv.amount > 0 ? netGross / inv.amount : 1;
      return netGross - inv.tax * creditRatio;
    }
    return netGross / (1 + INDIA_GST_RATE);
  }

  interface RevenueInvoiceRef {
    invoice_number: string; invoice_date: string; paid_at: string | null; amount: number; status: string;
  }
  interface RevenueMonthCell {
    amount: number; currency: string; invoices: RevenueInvoiceRef[];
    /** Amount normalized to a monthly rate (invoice amount ÷ months it covers) — used ONLY for
     *  Upgrade/Downgrade/Flat comparisons, so a quarterly invoice isn't mistaken for a 3x price hike
     *  against a monthly one when the underlying rate is identical. `amount` above is still the real,
     *  undivided invoiced dollar figure shown to the user. */
    rate: number;
    /** product_key -> { name, total amount for this month }, aggregated across all invoices booked to this month.
     *  Raw Stripe line amounts (not GST/credit-note adjusted) — used only to explain WHY the total moved. */
    products: Map<string, { name: string; amount: number }>;
  }
  interface RevenueCustomerEntry {
    domain: string; customer_name: string; business: string; cs_email: string;
    account: "India" | "US"; customer_status: string;
    monthly: Map<string, RevenueMonthCell>; // "YYYY-MM" -> total revenue booked to that month (full invoice amount, ex-GST/ex-credit-note for India)
    /** Every invoice's [period_start, period_end) as real Date ranges — used only to tell whether a
     *  zero-revenue month is still "covered" by an earlier multi-month invoice (so it doesn't falsely
     *  read as Churned), NOT to split dollars across months. */
    coverage: { start: number; end: number }[];
    /** Onboarding-anchored churn month ("YYYY-MM"): the sheet's onboarding month treated as service
     *  month 1, counting one invoice = one consecutive served month forward from there, regardless of
     *  what each invoice's own Stripe period says. Churn = the month right after the last served month.
     *  Null when there's no onboarding date on file — falls back to pure Stripe-coverage logic. */
    onboardingChurnYm: string | null;
  }
  /** How many months an invoice's period spans (rounded, min 1) — e.g. ~90 days → 3, ~365 days → 12.
   *  Used only to compute a comparable monthly rate; falls back to 1 (a single month) when there's no period. */
  function monthsCoveredByInvoice(periodStart: string | null, periodEnd: string | null): number {
    if (!periodStart || !periodEnd) return 1;
    const days = (new Date(`${periodEnd}T00:00:00Z`).getTime() - new Date(`${periodStart}T00:00:00Z`).getTime()) / 86_400_000;
    if (!(days > 0)) return 1;
    return Math.max(1, Math.round(days / 30.44));
  }
  /** "2026-03" + 2 → "2026-05" (adds whole calendar months to a "YYYY-MM" string) */
  function addMonthsToYm(ym: string, n: number): string {
    const [y, m] = ym.split("-").map(Number);
    const d = new Date(Date.UTC(y, m - 1 + n, 1));
    return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}`;
  }
  const revenueByCustomer = useMemo(() => {
    const map = new Map<string, RevenueCustomerEntry>();
    for (const cust of ledgerData?.customers ?? []) {
      const key = `${cust.account}::${cust.customer_id}`;
      if (!map.has(key)) {
        map.set(key, {
          domain: cust.domain, customer_name: cust.customer_name, business: cust.business,
          cs_email: cust.cs_email, account: cust.account, customer_status: cust.customer_status,
          monthly: new Map(), coverage: [], onboardingChurnYm: null,
        });
      }
      const entry = map.get(key)!;
      let totalMonthsCovered = 0;
      for (const inv of cust.invoices) {
        if (inv.status === "void") continue; // voided invoices aren't real revenue
        const amount = recognizedRevenue(inv, cust.account);
        const monthsN = monthsCoveredByInvoice(inv.period_start, inv.period_end);
        const rate = amount / monthsN; // per-month share, used for both comparisons and (for multi-month invoices) actual booking
        totalMonthsCovered += monthsN;
        const startYm = (inv.period_start ?? inv.invoice_date).slice(0, 7);

        if (monthsN <= 1) {
          // A normal ~monthly invoice: the FULL amount books to its single start month — a
          // Jun 23–Jul 23 period is simply June revenue, no splitting at all.
          const invRef: RevenueInvoiceRef = { invoice_number: inv.invoice_number, invoice_date: inv.invoice_date, paid_at: inv.paid_at, amount, status: inv.status };
          if (!entry.monthly.has(startYm)) entry.monthly.set(startYm, { amount: 0, rate: 0, currency: inv.currency, invoices: [], products: new Map() });
          const cell = entry.monthly.get(startYm)!;
          cell.amount += amount;
          cell.rate += rate;
          cell.currency = inv.currency;
          cell.invoices.push(invRef);
          for (const line of inv.line_items) {
            const p = cell.products.get(line.product_key);
            if (p) p.amount += line.amount;
            else cell.products.set(line.product_key, { name: line.name, amount: line.amount });
          }
        } else {
          // A genuine multi-month "one-time" invoice (e.g. a 6-month prepaid block): split its
          // amount EVENLY across each whole calendar month it covers — NOT weighted by day-count
          // per month, just amount ÷ number of months. This ensures every month it actually covers
          // shows real revenue, so those months are never mistaken for a churn gap. This is
          // deliberately simpler than day-weighted proration (which caused false upsell/downgrade
          // noise from months having different day counts) — every covered month gets the exact
          // same share.
          for (let k = 0; k < monthsN; k++) {
            const ym = addMonthsToYm(startYm, k);
            const invRef: RevenueInvoiceRef = { invoice_number: inv.invoice_number, invoice_date: inv.invoice_date, paid_at: inv.paid_at, amount: rate, status: inv.status };
            if (!entry.monthly.has(ym)) entry.monthly.set(ym, { amount: 0, rate: 0, currency: inv.currency, invoices: [], products: new Map() });
            const cell = entry.monthly.get(ym)!;
            cell.amount += rate;
            cell.rate += rate;
            cell.currency = inv.currency;
            cell.invoices.push(invRef);
            for (const line of inv.line_items) {
              const share = line.amount / monthsN;
              const p = cell.products.get(line.product_key);
              if (p) p.amount += share;
              else cell.products.set(line.product_key, { name: line.name, amount: share });
            }
          }
        }
        // Track coverage separately from the dollar bucketing — this is what lets a multi-month
        // period (e.g. Jan–Jul) keep the intervening months from looking like Churn, without
        // touching how the revenue dollars themselves are counted.
        if (inv.period_start && inv.period_end) {
          const s = new Date(`${inv.period_start}T00:00:00Z`).getTime();
          const e = new Date(`${inv.period_end}T00:00:00Z`).getTime();
          if (e > s) entry.coverage.push({ start: s, end: e });
        }
      }
      // Onboarding month = service month 1; each MONTH actually covered by an invoice (not each
      // invoice — a single 6-month invoice counts as 6) is one more consecutive served month from
      // there. Churn = the month right after the last served month. Only applied when an onboarding
      // date is on file for this customer.
      if (cust.onboarding_date) {
        entry.onboardingChurnYm = addMonthsToYm(cust.onboarding_date.slice(0, 7), totalMonthsCovered);
      }
    }
    return map;
  }, [ledgerData]);

  /** True if `ym` ("YYYY-MM") falls inside any invoice's [period_start, period_end) range for this customer —
   *  UNLESS the onboarding-anchored churn month says they should already be considered gone by `ym`, in
   *  which case that takes priority over whatever Stripe's own period dates would otherwise suggest. */
  function isCoveredInMonth(coverage: { start: number; end: number }[], ym: string, onboardingChurnYm: string | null = null): boolean {
    if (onboardingChurnYm && ym >= onboardingChurnYm) return false;
    const [y, m] = ym.split("-").map(Number);
    const monthStart = Date.UTC(y, m - 1, 1);
    const monthEnd = Date.UTC(y, m, 1); // exclusive
    return coverage.some(c => c.start < monthEnd && c.end > monthStart);
  }


  const revenueMonthOptions = useMemo(() => {
    const months = new Set<string>();
    for (const entry of revenueByCustomer.values()) {
      for (const ym of entry.monthly.keys()) months.add(ym);
    }
    return Array.from(months).sort().reverse(); // newest first
  }, [revenueByCustomer]);

  /** The 2 most recent months to default to — excludes anything after the real current month, so a single
   *  invoice with a mistaken far-future period_end can't hijack "recent" and make the view default to
   *  a near-empty future month. Falls back to the raw newest 2 only if literally everything is in the future. */
  const sensibleDefaultMonths = useMemo(() => {
    const nowYm = new Date().toISOString().slice(0, 7);
    const notFuture = revenueMonthOptions.filter(ym => ym <= nowYm);
    return (notFuture.length > 0 ? notFuture : revenueMonthOptions).slice(0, 2);
  }, [revenueMonthOptions]);

  // Default to the 2 most recent (non-future) months once data is available (only fires while empty)
  useEffect(() => {
    if (planViewMode === "revenue" && revenueMonthsF.size === 0 && sensibleDefaultMonths.length > 0) {
      setRevenueMonthsF(new Set(sensibleDefaultMonths));
    }
  }, [planViewMode, sensibleDefaultMonths, revenueMonthsF.size]);

  function toggleRevenueMonth(ym: string) {
    setRevenueMonthsF(prev => { const n = new Set(prev); n.has(ym) ? n.delete(ym) : n.add(ym); return n; });
  }

  /** "2026-07" -> "2026-06" (calendar month immediately before, regardless of what's selected/displayed) */
  function monthBefore(ym: string): string {
    const [y, m] = ym.split("-").map(Number);
    const d = new Date(Date.UTC(y, m - 2, 1)); // m is 1-indexed; m-2 = previous month, 0-indexed
    return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}`;
  }

  /** Walks backward from `ym` (inclusive) through months with no new billing event, as long as they're
   *  still "covered" by an earlier multi-month invoice, until it finds the last month with real booked
   *  revenue. Returns null once it hits a month that's neither billed nor covered — a genuine gap, not
   *  just a quiet month mid-way through an already-paid period. This is what lets a Jun–Dec period keep
   *  July–Nov from falsely reading as Churned/Downgrade, without splitting the dollars across those months. */
  function effectiveMonthState(entry: RevenueCustomerEntry, ym: string): { ym: string; amount: number; rate: number; currency: string } | null {
    let cursor = ym;
    for (let i = 0; i < 60; i++) { // cap: 5 years back, plenty for any realistic gap
      const cell = entry.monthly.get(cursor);
      if (cell && cell.rate > 0) return { ym: cursor, amount: cell.amount, rate: cell.rate, currency: cell.currency };
      // Deliberately PURE Stripe-coverage here, no onboarding cap — this function finds the baseline
      // used for Upgrade/Downgrade/Flat comparisons, and onboarding date must never influence that,
      // only whether something gets labeled Churned (applied separately, after this).
      if (!isCoveredInMonth(entry.coverage, cursor)) return null;
      cursor = monthBefore(cursor);
    }
    return null;
  }

  interface RevenueMonthCol {
    ym: string; amount: number; currency: string; rate: number;
    prevYm: string; prevAmount: number; prevRate: number; prevCurrency: string;
    /** "Upgrade" | "Downgrade" | "Currency Switch" | "New/Reactivated" | "Churned" | "Flat" | "—" */
    change_type: string;
    /** The specific invoice(s) that make up THIS month's amount — lets an upsell/downgrade be traced to its source invoice(s) */
    invoices: RevenueInvoiceRef[];
  }
  interface RevenueRow {
    key: string; domain: string; customer_name: string; business: string; cs_email: string;
    account: "India" | "US"; customer_status: string;
    monthCols: RevenueMonthCol[]; // selected months, chronological (oldest → newest)
    /** Change type of the most recent selected month — used for the summary counts and sort order */
    change_type: string;
    /** Net change across the WHOLE selected range: last selected month minus first selected month, compared
     *  by monthly rate (not raw invoice total) so a quarterly invoice isn't mistaken for a price change
     *  against a monthly one when the underlying rate is actually unchanged. */
    net_first_ym?: string; net_first_amount?: number; net_first_currency?: string;
    net_last_ym?: string; net_last_amount?: number; net_last_currency?: string;
    /** Invoice(s) behind the last selected month's amount — the source of the net upsell/downgrade */
    net_last_invoices: RevenueInvoiceRef[];
    net_change_type: string;
    net_delta: number;
  }
  const revenueRows = useMemo((): RevenueRow[] => {
    const selected = Array.from(revenueMonthsF).sort(); // chronological ascending
    const rows: RevenueRow[] = [];
    for (const [key, entry] of revenueByCustomer.entries()) {
      if (planAcctF !== "All" && entry.account !== planAcctF) continue;
      if (planSearch) {
        const q = planSearch.toLowerCase();
        if (![entry.customer_name, entry.domain, entry.business, entry.cs_email].some(v => v?.toLowerCase().includes(q))) continue;
      }
      const monthCols: RevenueMonthCol[] = selected.map(ym => {
        const cur = entry.monthly.get(ym);
        const amount = cur?.amount ?? 0; // RAW booked amount this month — the real dollar figure shown to the user
        const rate = cur?.rate ?? 0; // monthly-equivalent rate — used for comparisons instead of `amount`
        const currency = cur?.currency ?? "";
        const currCovered = isCoveredInMonth(entry.coverage, ym, entry.onboardingChurnYm);
        const prevState = effectiveMonthState(entry, monthBefore(ym));
        const prevAmount = prevState?.amount ?? 0;
        const prevRate = prevState?.rate ?? 0;
        const prevCurrency = prevState?.currency ?? "";
        const prevYm = prevState?.ym ?? monthBefore(ym);
        const prevHas = prevRate > 0;

        let change_type = "—";
        if (rate > 0) {
          // A real invoice landed this month — compare its monthly-equivalent rate against the last actual billing state.
          if (!prevHas) change_type = "New/Reactivated";
          else if (prevCurrency && currency && prevCurrency !== currency) change_type = "Currency Switch";
          else if (Math.abs(rate - prevRate) < 0.01) change_type = "Flat";
          else change_type = rate > prevRate ? "Upgrade" : "Downgrade";
        } else if (currCovered) {
          change_type = "—"; // mid-period quiet month, still actively covered — nothing to report
        } else if (prevHas) {
          change_type = "Churned"; // was active, no longer covered, and no new invoice this month
        }

        return { ym, amount, currency, rate, prevYm, prevAmount, prevRate, prevCurrency, change_type, invoices: cur?.invoices ?? [] };
      });
      if (monthCols.length > 0 && monthCols.every(c => c.rate === 0 && c.prevRate === 0)) continue; // nothing to show

      const latest = monthCols.length > 0 ? monthCols[monthCols.length - 1] : undefined;

      // Net change across the full selected range (e.g. a quarter): last selected month vs first —
      // using the same "effective state" logic, so picking a quiet-but-covered month as an endpoint
      // doesn't manufacture a fake churn/downgrade.
      let net_change_type = "—";
      let net_delta = 0;
      const firstCol = monthCols[0];
      const lastCol = monthCols[monthCols.length - 1];
      let net_first_eff: { ym: string; amount: number; rate: number; currency: string } | null = null;
      let net_last_eff: { ym: string; amount: number; rate: number; currency: string } | null = null;
      if (monthCols.length >= 2 && firstCol && lastCol) {
        net_first_eff = effectiveMonthState(entry, firstCol.ym);
        net_last_eff = effectiveMonthState(entry, lastCol.ym);
        const firstRate = net_first_eff?.rate ?? 0, lastRate = net_last_eff?.rate ?? 0;
        const firstCurrency = net_first_eff?.currency ?? "", lastCurrency = net_last_eff?.currency ?? "";
        const firstHas = firstRate > 0, lastHas = lastRate > 0;
        net_delta = lastRate - firstRate;
        if (!firstHas && lastHas) net_change_type = "New/Reactivated";
        else if (firstHas && !lastHas) net_change_type = "Churned";
        else if (firstHas && lastHas) {
          if (firstCurrency && lastCurrency && firstCurrency !== lastCurrency) net_change_type = "Currency Switch";
          else if (Math.abs(net_delta) < 0.01) net_change_type = "Flat";
          else net_change_type = net_delta > 0 ? "Upgrade" : "Downgrade";
        } else {
          // Neither endpoint shows revenue — but if this customer had REAL revenue at some point
          // before the last selected month, they didn't just "never exist," they churned before
          // this window even started. Surface that instead of silently showing nothing.
          const everHadRevenue = Array.from(entry.monthly.entries()).some(([ym, cell]) => cell.rate > 0 && ym <= lastCol.ym);
          if (everHadRevenue) {
            net_change_type = "Churned";
            const lastReal = effectiveMonthState(entry, lastCol.ym) ?? Array.from(entry.monthly.entries())
              .filter(([ym, cell]) => cell.rate > 0 && ym <= lastCol.ym)
              .sort((a, b) => b[0].localeCompare(a[0]))[0]?.[1];
            net_delta = -(lastReal?.rate ?? 0);
          }
        }
        // Onboarding override — ONLY promotes the result to Churned when the last selected month
        // itself has no real invoice AND onboarding math says service should already be over by then.
        // Never overrides Upgrade/Downgrade/Flat, which only ever result from genuine revenue at
        // both endpoints (onboarding date must not influence those).
        const lastColRawRate = entry.monthly.get(lastCol.ym)?.rate ?? 0;
        if (lastColRawRate === 0 && entry.onboardingChurnYm && lastCol.ym >= entry.onboardingChurnYm && net_change_type !== "Churned") {
          net_change_type = "Churned";
          net_delta = -(net_last_eff?.rate ?? net_first_eff?.rate ?? 0);
        }
      }
      rows.push({
        key, domain: entry.domain, customer_name: entry.customer_name, business: entry.business, cs_email: entry.cs_email,
        account: entry.account, customer_status: entry.customer_status, monthCols,
        change_type: latest?.change_type ?? "—",
        net_first_ym: net_first_eff?.ym ?? firstCol?.ym, net_first_amount: net_first_eff?.amount ?? 0, net_first_currency: net_first_eff?.currency,
        net_last_ym: net_last_eff?.ym ?? lastCol?.ym, net_last_amount: net_last_eff?.amount ?? 0, net_last_currency: net_last_eff?.currency,
        net_last_invoices: entry.monthly.get(lastCol?.ym ?? "")?.invoices ?? [],
        net_change_type, net_delta,
      });
    }
    // Biggest net movers (over the whole selected range) first
    rows.sort((a, b) => Math.abs(b.net_delta) - Math.abs(a.net_delta));
    return rows;
  }, [revenueByCustomer, revenueMonthsF, planAcctF, planSearch]);

  interface RevenueEvent {
    key: string; domain: string; customer_name: string; account: "India" | "US"; business: string; cs_email: string;
    currency: string; month: string; change_type: string; prev_rate: number; new_rate: number; delta: number;
    invoices: RevenueInvoiceRef[];
  }
  /** One row per detected change (Upgrade/Downgrade/Churned/New/Currency Switch) across the selected
   *  months — a customer with 2 separate upsells gets 2 separate rows here, not netted into one.
   *  Special case: if a brand-new customer's first month has MORE THAN ONE invoice (e.g. a base plan
   *  plus a same-month add-on, or a base plan plus a same-month price bump — whether that's a
   *  different product or the same product re-invoiced for the same period), the first invoice
   *  (by date) is the actual "New" signup and every additional invoice that month is its own separate
   *  Upgrade event, instead of silently folding everything into one lump "New" total. */
  const revenueEvents = useMemo((): RevenueEvent[] => {
    const events: RevenueEvent[] = [];
    for (const r of revenueRows) {
      for (const c of r.monthCols) {
        if (c.change_type === "—" || c.change_type === "Flat") continue; // only real events are line items
        if (c.change_type === "New/Reactivated" && c.invoices.length > 1) {
          const sorted = [...c.invoices].sort((a, b) => a.invoice_date.localeCompare(b.invoice_date));
          const [first, ...rest] = sorted;
          events.push({
            key: `${r.key}-${c.ym}-new`,
            domain: r.domain, customer_name: r.customer_name, account: r.account, business: r.business, cs_email: r.cs_email,
            currency: c.currency || c.prevCurrency || "", month: c.ym, change_type: "New/Reactivated",
            prev_rate: 0, new_rate: first.amount, delta: first.amount, invoices: [first],
          });
          for (const iv of rest) {
            events.push({
              key: `${r.key}-${c.ym}-upsell-${iv.invoice_number}`,
              domain: r.domain, customer_name: r.customer_name, account: r.account, business: r.business, cs_email: r.cs_email,
              currency: c.currency || c.prevCurrency || "", month: c.ym, change_type: "Upgrade",
              prev_rate: 0, new_rate: iv.amount, delta: iv.amount, invoices: [iv],
            });
          }
          continue;
        }
        events.push({
          key: `${r.key}-${c.ym}`,
          domain: r.domain, customer_name: r.customer_name, account: r.account, business: r.business, cs_email: r.cs_email,
          currency: c.currency || c.prevCurrency || "", month: c.ym, change_type: c.change_type,
          prev_rate: c.prevRate, new_rate: c.rate, delta: c.rate - c.prevRate, invoices: c.invoices,
        });
      }
    }
    // Most recent month first, biggest movers first within a month
    events.sort((a, b) => b.month.localeCompare(a.month) || Math.abs(b.delta) - Math.abs(a.delta));
    return events;
  }, [revenueRows]);

  /** Total upsell ($ from every "Upgrade" event, including the new-customer-add-on case above),
   *  grouped per customer — answers "how much has this specific customer upsold in total." */
  interface UpsellByCustomer { key: string; domain: string; customer_name: string; account: string; business: string; cs_email: string; currency: string; total: number; count: number; }
  const revenueUpsellByCustomer = useMemo((): UpsellByCustomer[] => {
    const map = new Map<string, UpsellByCustomer>();
    for (const e of revenueEvents) {
      if (e.change_type !== "Upgrade") continue;
      const key = `${e.account}::${e.domain || e.customer_name}`;
      if (!map.has(key)) {
        map.set(key, { key, domain: e.domain, customer_name: e.customer_name, account: e.account, business: e.business, cs_email: e.cs_email, currency: e.currency, total: 0, count: 0 });
      }
      const entry = map.get(key)!;
      entry.total += e.delta;
      entry.count++;
      if (e.currency) entry.currency = e.currency;
    }
    return Array.from(map.values()).sort((a, b) => b.total - a.total);
  }, [revenueEvents]);

  const revenueUpgradeCount   = useMemo(() => revenueEvents.filter(e => e.change_type === "Upgrade").length,   [revenueEvents]);
  const revenueDowngradeCount = useMemo(() => revenueEvents.filter(e => e.change_type === "Downgrade").length, [revenueEvents]);

  // Net $ amount summed across every individual event in the filtered view — only counted when the
  // event's own before/after currency match, same rule as everywhere else.
  const revenueNetUpsellTotals = useMemo(() => {
    const byCurrency = new Map<string, number>();
    for (const e of revenueEvents) {
      if (e.change_type === "Upgrade" && e.currency) {
        byCurrency.set(e.currency, (byCurrency.get(e.currency) ?? 0) + e.delta);
      }
    }
    return byCurrency;
  }, [revenueEvents]);
  const revenueNetDowngradeTotals = useMemo(() => {
    const byCurrency = new Map<string, number>();
    for (const e of revenueEvents) {
      if (e.change_type === "Downgrade" && e.currency) {
        byCurrency.set(e.currency, (byCurrency.get(e.currency) ?? 0) + Math.abs(e.delta));
      }
    }
    return byCurrency;
  }, [revenueEvents]);

  // ── Actions ───────────────────────────────────────────────────────────────
  function toggleSort(k: keyof CustRow) {
    if (sortCol === k) setSortDir(d => d === "asc" ? "desc" : "asc");
    else { setSortCol(k); setSortDir("desc"); }
  }
  function toggleExpand(key: string) {
    setExpanded(prev => { const n = new Set(prev); n.has(key) ? n.delete(key) : n.add(key); return n; });
  }
  function toggleLedgerExpand(key: string) {
    setLedgerExpanded(prev => { const n = new Set(prev); n.has(key) ? n.delete(key) : n.add(key); return n; });
  }
  function resetFilters() {
    setSearch(""); setAcctF("All"); setStatF("All"); setBizF("All"); setCsF("All"); setPmF("All");
    setB0_30F("All"); setB31_60F("All"); setB61_90F("All"); setB90_180F("All"); setB180plusF("All");
    setDsoF("All"); setTotalF("All");
  }

  // Generic CSV helper for Invoice Dump / Credit Notes tabs
  function downloadCSV<T extends object>(
    rows: T[], headers: string[], fields: string[], filename: string
  ) {
    const lines = [headers.join(",")];
    for (const row of rows) {
      lines.push(fields.map(f => {
        const v = String((row as Record<string, unknown>)[f] ?? "").replace(/"/g, '""');
        return (v.includes(",") || v.includes('"') || v.includes("\n")) ? `"${v}"` : v;
      }).join(","));
    }
    const blob = new Blob([lines.join("\n")], { type: "text/csv" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = filename; a.click();
    URL.revokeObjectURL(url);
  }

  function downloadARCSV() {
    const headers = ["Domain","Customer","Account","Status","Business","CS Owner","Payment","0-30d","31-60d","61-90d","90-180d","180+d","Total (USD)","DSO (days)","Sales 3M (USD)"];
    const rows = paginatedRows.map(r => [
      r.domain, r.customer_name, r.account, r.customer_status, r.business, r.cs_email,
      r.collection_method === "charge_automatically" ? "Auto" : "Manual",
      r.b0_30.toFixed(2), r.b31_60.toFixed(2), r.b61_90.toFixed(2), r.b90_180.toFixed(2), r.b180plus.toFixed(2),
      r.total.toFixed(2), String(r.dso_days), r.sales_3m_usd.toFixed(2),
    ]);
    const csv = "﻿" + [headers, ...rows]
      .map(row => row.map(c => `"${String(c).replace(/"/g, '""')}"`).join(","))
      .join("\n");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([csv], { type: "text/csv;charset=utf-8" }));
    a.download = `outstanding-${new Date().toISOString().split("T")[0]}.csv`;
    a.click();
  }

  function downloadDSOCSV() {
    const headers = ["Domain","Customer","Account","Status","Business","CS Owner","Currency","Outstanding","DSO (days)","Sales 3M (USD)","Payment"];
    const rows = (data?.dso ?? []).map(d => [
      d.domain, d.customer_name, d.account, d.customer_status, d.business, d.cs_email,
      d.currency, d.total_outstanding.toFixed(2), String(d.dso_days),
      (d as any).sales_3m_usd?.toFixed(2) ?? "0",
      d.collection_method === "charge_automatically" ? "Auto" : "Manual",
    ]);
    const csv = "﻿" + [headers, ...rows]
      .map(row => row.map(c => `"${String(c).replace(/"/g, '""')}"`).join(","))
      .join("\n");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([csv], { type: "text/csv;charset=utf-8" }));
    a.download = `dso-all-customers-${new Date().toISOString().split("T")[0]}.csv`;
    a.click();
  }
  // ── Generic download helpers ───────────────────────────────────────────────
  function downloadBlob(content: BlobPart, filename: string, type: string) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([content], { type }));
    a.download = filename;
    a.click();
  }
  function toCSV(headers: string[], rows: (string | number)[][]): string {
    return "﻿" + [headers, ...rows]
      .map(row => row.map(c => `"${String(c).replace(/"/g, '""')}"`).join(","))
      .join("\n");
  }

  // ── "All Customers Data" (ledger) exports ─────────────────────────────────
  const ledgerSummaryHeaders = ["Domain","Customer","Email","Account","Status","Business","CS Owner","Payment","Start Date","Latest Invoice","# Invoices"];
  function ledgerSummaryRows(): (string | number)[][] {
    return ledgerRows.map(c => [
      c.domain, c.customer_name, c.customer_email, c.account, c.customer_status, c.business, c.cs_email,
      c.collection_method === "charge_automatically" ? "Auto" : "Manual",
      c.first_invoice_date ?? "", c.latest_invoice_date ?? "", c.invoices.length,
    ]);
  }
  const ledgerInvoiceHeaders = ["Domain","Customer","Account","Invoice #","Status","Currency","Amount","Amount Paid","Invoice Date","Due Date","Period Start","Period End","Payment"];
  function ledgerInvoiceRows(): (string | number)[][] {
    const rows: (string | number)[][] = [];
    for (const c of ledgerRows) {
      for (const inv of c.invoices) {
        rows.push([
          c.domain, c.customer_name, c.account, inv.invoice_number, inv.status, inv.currency,
          inv.amount.toFixed(2), inv.amount_paid.toFixed(2), inv.invoice_date, inv.due_date ?? "",
          inv.period_start ?? "", inv.period_end ?? "",
          c.collection_method === "charge_automatically" ? "Auto" : "Manual",
        ]);
      }
    }
    return rows;
  }
  function downloadLedgerSummaryCSV() {
    downloadBlob(toCSV(ledgerSummaryHeaders, ledgerSummaryRows()), `all-customers-summary-${new Date().toISOString().split("T")[0]}.csv`, "text/csv;charset=utf-8");
  }
  function downloadLedgerInvoicesCSV() {
    downloadBlob(toCSV(ledgerInvoiceHeaders, ledgerInvoiceRows()), `all-customers-invoices-${new Date().toISOString().split("T")[0]}.csv`, "text/csv;charset=utf-8");
  }
  function downloadLedgerExcel() {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([ledgerSummaryHeaders, ...ledgerSummaryRows()]), "Summary");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([ledgerInvoiceHeaders, ...ledgerInvoiceRows()]), "Invoices");
    XLSX.writeFile(wb, `all-customers-${new Date().toISOString().split("T")[0]}.xlsx`);
  }

  // ── Plan changes (upgrade/downgrade) exports ──────────────────────────────
  const planHeaders = ["Detected At","Domain","Customer","Account","Business","CS Owner","Change Type","Previous Plan","Previous Value","Previous Currency","New Plan","New Value","New Currency"];
  function planRowsForExport(): (string | number)[][] {
    return planRows.map(c => [
      c.detected_at, c.domain, c.customer_name, c.account, c.business, c.cs_email, c.change_type,
      c.previous_plan, c.previous_value.toFixed(2), c.previous_currency,
      c.new_plan, c.new_value.toFixed(2), c.new_currency,
    ]);
  }
  function downloadPlanCSV() {
    downloadBlob(toCSV(planHeaders, planRowsForExport()), `plan-changes-${new Date().toISOString().split("T")[0]}.csv`, "text/csv;charset=utf-8");
  }
  function downloadPlanExcel() {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([planHeaders, ...planRowsForExport()]), "Plan Changes");
    XLSX.writeFile(wb, `plan-changes-${new Date().toISOString().split("T")[0]}.xlsx`);
  }

  // ── Revenue month-over-month exports ──────────────────────────────────────
  function invoiceRefsToText(invs: RevenueInvoiceRef[]): string {
    if (!invs.length) return "";
    return invs.map(iv => `${iv.invoice_number}${iv.status === "paid" ? "✓" : "○"}`).join(", ");
  }
  function revenueHeaders(): string[] {
    return ["Domain","Customer","Account","Business","CS Owner","Currency","Month","Change","Previous","New","Invoices"];
  }
  function revenueRowsForExport(): (string | number)[][] {
    return revenueEvents.map(e => [
      e.domain, e.customer_name, e.account, e.business, e.cs_email, e.currency, planMonthLabel(e.month), e.change_type,
      Number(e.prev_rate.toFixed(2)), Number(e.new_rate.toFixed(2)), invoiceRefsToText(e.invoices),
    ]);
  }
  function downloadRevenueCSV() {
    downloadBlob(toCSV(revenueHeaders(), revenueRowsForExport()), `revenue-month-over-month-${new Date().toISOString().split("T")[0]}.csv`, "text/csv;charset=utf-8");
  }
  function downloadRevenueExcel() {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([revenueHeaders(), ...revenueRowsForExport()]), "Revenue MoM");
    const upsellHeaders = ["Domain","Customer","Account","Business","CS Owner","Currency","Total Upsell","# Upsells"];
    const upsellRows = revenueUpsellByCustomer.map(u => [u.domain, u.customer_name, u.account, u.business, u.cs_email, u.currency, Number(u.total.toFixed(2)), u.count]);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([upsellHeaders, ...upsellRows]), "Upsell by Customer");
    XLSX.writeFile(wb, `revenue-month-over-month-${new Date().toISOString().split("T")[0]}.xlsx`);
  }

  const hasActiveFilters = !!(search || acctF !== "All" || statF !== "All" || bizF !== "All" || csF !== "All"
    || pmF !== "All" || b0_30F !== "All" || b31_60F !== "All" || b61_90F !== "All" || b90_180F !== "All"
    || b180plusF !== "All" || dsoF !== "All" || totalF !== "All");

  function toggleColLog(custKey: string) {
    setColLogOpen(prev => {
      const n = new Set(prev);
      if (n.has(custKey)) n.delete(custKey); else n.add(custKey);
      return n;
    });
  }

  async function doExport() {
    setExp(true); setMsg(null);
    try { const r = await fetch("/api/export", { method: "POST" }); const j = await r.json(); if (j.error) throw new Error(j.error); setMsg("Outstanding exported. Exporting trackers..."); const r2 = await fetch("/api/trackers/export", { method: "POST" }); const j2 = await r2.json(); if (j2.error) throw new Error("Trackers: " + j2.error); setMsg("✓ Exported Outstanding + Trackers to Sheets"); }
    catch (e: unknown) { setMsg(`Export error: ${e instanceof Error ? e.message : "failed"}`); }
    finally { setExp(false); }
  }
  async function doSend() {
    setSending(true); setMsg(null);
    try { const r = await fetch("/api/send-reminders", { method: "POST" }); const j = await r.json(); if (j.error) throw new Error(j.error); setMsg(`✓ Sent ${j.total_emails} emails`); }
    catch (e: unknown) { setMsg(`Send error: ${e instanceof Error ? e.message : "failed"}`); }
    finally { setSending(false); }
  }

  // ── Sub-components ────────────────────────────────────────────────────────
  const sel: React.CSSProperties = { fontSize: 13, border: "1px solid #e2e8f0", borderRadius: 6, padding: "4px 6px", background: "#fff", cursor: "pointer", width: "100%", color: "#374151" };
  const FTh = ({ children, sticky }: { children?: React.ReactNode; sticky?: boolean }) =>
    <th style={{ padding: "4px 14px 8px", borderBottom: "2px solid #0f172a", background: "#253347", position: "sticky" as const, top: 46, zIndex: sticky ? 25 : 9, ...(sticky ? { left: 0 } : {}) }}>{children}</th>;
  const Th = ({ label, col, color, sticky }: { label: string; col: keyof CustRow; color?: string; sticky?: boolean }) => (
    <th onClick={() => toggleSort(col)} style={{ ...S.th, color: color ?? "#475569", cursor: "pointer", userSelect: "none", ...(sticky ? { position: "sticky" as const, left: 0, zIndex: 20, background: "#1e293b" } : {}) }}>
      {label}{sortCol === col ? (sortDir === "asc" ? " ↑" : " ↓") : ""}
    </th>
  );

  const bucketCount = (r: CustRow, b: AgingBucket) => {
    if (b === "0-30")   return r.b0_30;
    if (b === "31-60")  return r.b31_60;
    if (b === "61-90")  return r.b61_90;
    if (b === "90-180") return r.b90_180;
    return r.b180plus;
  };

  // ── Aging mode toggle ─────────────────────────────────────────────────────
  const AgingModeToggle = () => (
    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
      <span style={{ fontSize: 13, color: "#94a3b8", fontWeight: 700, textTransform: "uppercase" as const, letterSpacing: 0.5, whiteSpace: "nowrap" }}>Age from:</span>
      <div style={{ display: "flex", background: "rgba(255,255,255,0.08)", borderRadius: 7, padding: 2, gap: 1 }}>
        <button
          onClick={() => setAgingMode("due_date")}
          style={{
            fontSize: 13, fontWeight: 700, padding: "4px 12px", borderRadius: 5, border: "none", cursor: "pointer",
            background: agingMode === "due_date" ? "#6366f1" : "transparent",
            color: agingMode === "due_date" ? "#fff" : "#94a3b8",
            transition: "all 0.15s",
          }}>
          Due Date
        </button>
        <button
          onClick={() => setAgingMode("invoice_date")}
          style={{
            fontSize: 13, fontWeight: 700, padding: "4px 12px", borderRadius: 5, border: "none", cursor: "pointer",
            background: agingMode === "invoice_date" ? "#6366f1" : "transparent",
            color: agingMode === "invoice_date" ? "#fff" : "#94a3b8",
            transition: "all 0.15s",
          }}>
          Invoice Date
        </button>
      </div>
      {agingMode === "due_date" && (
        <span style={{ fontSize: 10, color: "#64748b", fontStyle: "italic" }}>
          (autopay without due date uses invoice date)
        </span>
      )}
    </div>
  );

  // ── Loading / Error ───────────────────────────────────────────────────────
  if (loading) return (
    <div style={S.center}>
      <div style={S.spin} />
      <p style={{ marginTop: 16, color: "#64748b", fontSize: 15 }}>Loading invoices from Stripe...</p>
    </div>
  );
  if (error) return (
    <div style={S.center}>
      <div style={{ fontSize: 40, marginBottom: 8 }}>⚠️</div>
      <div style={{ color: "#ef4444", fontSize: 18, fontWeight: 700 }}>Something went wrong</div>
      <p style={{ color: "#64748b", marginTop: 8 }}>{error}</p>
    </div>
  );

  // ── Render ────────────────────────────────────────────────────────────────
  return (
    <div style={{ display: "flex", minHeight: "100vh", background: "#0f172a" }}>

      {/* ── SIDEBAR ── */}
      <aside style={{ width: sidebarOpen ? 230 : 0, minHeight: "100vh", background: "#0f172a", display: "flex", flexDirection: "column", borderRight: sidebarOpen ? "1px solid #1e293b" : "none", flexShrink: 0, overflow: "hidden", transition: "width 0.2s ease" }}>
        <div style={{ padding: "24px 20px 18px", borderBottom: "1px solid #1e293b" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            <div style={{ width: 36, height: 36, background: "linear-gradient(135deg,#4f46e5,#7c3aed)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18, flexShrink: 0 }}>📊</div>
            <div>
              <div style={{ fontSize: 15, fontWeight: 800, color: "#f8fafc", letterSpacing: -0.3 }}>Invoices</div>
              <div style={{ fontSize: 10, color: "#475569", fontWeight: 600, letterSpacing: 0.6, textTransform: "uppercase" as const }}>Outstanding · AR</div>
            </div>
          </div>
        </div>
        <nav style={{ flex: 1, padding: "12px 10px", display: "flex", flexDirection: "column", gap: 2 }}>
          {([
            { key: "all",    label: "O/S Customers", icon: "👥" },
            { key: "ledger", label: "All Customers",  icon: "📋" },
            { key: "trackers", label: "Trackers",       icon: "📊" },
          ] as const).map(({ key, label, icon }) => (
            <button key={key} onClick={() => { setActiveTab(key); setBizF("All"); setPmTabExpanded(false); }}
              style={{ display: "flex", alignItems: "center", gap: 10, padding: "12px 14px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 15, fontWeight: 700, textAlign: "left" as const, width: "100%", background: activeTab === key ? "rgba(99,102,241,0.18)" : "transparent", color: activeTab === key ? "#a5b4fc" : "#94a3b8", borderLeft: activeTab === key ? "3px solid #6366f1" : "3px solid transparent", transition: "all 0.15s" }}>
              <span style={{ fontSize: 16 }}>{icon}</span>{label}
            </button>
          ))}
          {isAdmin && (
            <>
              <div style={{ fontSize: 10, fontWeight: 700, color: "#334155", letterSpacing: 0.8, textTransform: "uppercase" as const, padding: "12px 12px 4px", marginTop: 4 }}>Admin</div>
              {([
                { key: "active",      label: "Active",       icon: "✅" },
                { key: "inactive",    label: "Inactive",     icon: "⏸" },
                { key: "autopay",     label: "Auto Pay",     icon: "🤖" },
                { key: "manual",      label: "Manual",       icon: "📧" },
                { key: "planChanges", label: "Plan Changes", icon: "📈" },
                { key: "invoiceDump", label: "Invoice Dump", icon: "🧾" },
                { key: "creditNotes", label: "Credit Notes", icon: "📝" }
              ] as const).map(({ key, label, icon }) => (
                <button key={key} onClick={() => { setActiveTab(key as typeof activeTab); setBizF("All"); setPmTabExpanded(false); }}
                  style={{ display: "flex", alignItems: "center", gap: 10, padding: "12px 14px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 15, fontWeight: 700, textAlign: "left" as const, width: "100%", background: activeTab === key ? "rgba(99,102,241,0.18)" : "transparent", color: activeTab === key ? "#a5b4fc" : "#94a3b8", borderLeft: activeTab === key ? "3px solid #6366f1" : "3px solid transparent", transition: "all 0.15s" }}>
                  <span style={{ fontSize: 16 }}>{icon}</span>{label}
                </button>
              ))}
            </>
          )}
        </nav>
        <div style={{ padding: "14px 16px", borderTop: "1px solid #1e293b", display: "flex", flexDirection: "column", gap: 8 }}>
          <a href="https://docs.google.com/spreadsheets/d/1tDWKr1nD7unYiCJAu76J3Vbi-n69otfJdqAZfN7JXys" target="_blank" rel="noreferrer"
            style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12, color: "#64748b", textDecoration: "none", fontWeight: 600, padding: "6px 10px", borderRadius: 7, background: "rgba(255,255,255,0.04)" }}>
            <span>📄</span> Open Sheet ↗
          </a>
          {lastUpdated && <div style={{ fontSize: 10, color: "#334155", paddingLeft: 2 }}>Updated {lastUpdated}</div>}
          <button
            onClick={() => { if (isAdmin) { setIsAdmin(false); try { sessionStorage.removeItem("dash_admin"); } catch {} if (!["all","ledger"].includes(activeTab)) setActiveTab("all"); } else { setShowAdminModal(true); } }}
            title={isAdmin ? "Logout admin" : "Admin login"}
            style={{ display: "flex", alignItems: "center", gap: 7, background: isAdmin ? "rgba(251,191,36,0.1)" : "transparent", border: `1px solid ${isAdmin ? "rgba(251,191,36,0.3)" : "#1e293b"}`, borderRadius: 7, padding: "7px 10px", cursor: "pointer", fontSize: 12, color: isAdmin ? "#fbbf24" : "#475569", fontWeight: 600, width: "100%" }}>
            {isAdmin ? "🔓 Admin On" : "🔒 Admin Login"}
          </button>
        </div>
      </aside>

      {/* ── MAIN CONTENT ── */}
      <div style={{ flex: 1, display: "flex", flexDirection: "column", background: "#f8fafc", minWidth: 0 }}>
        {/* Top bar */}
        <div style={{ background: "#0f172a", padding: "16px 24px", display: "flex", alignItems: "center", justifyContent: "space-between", borderBottom: "1px solid #1e293b", flexShrink: 0, flexWrap: "wrap", gap: 12 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
            <button onClick={() => setSidebarOpen(o => !o)} title={sidebarOpen ? "Collapse sidebar" : "Expand sidebar"}
              style={{ background: "transparent", border: "1px solid #334155", borderRadius: 7, color: "#94a3b8", cursor: "pointer", fontSize: 16, padding: "5px 10px", lineHeight: 1, flexShrink: 0 }}>
              {sidebarOpen ? "◀" : "☰"}
            </button>
            <div>
              <h1 style={{ fontSize: 18, fontWeight: 800, color: "#f8fafc", margin: 0, letterSpacing: -0.3 }}>Outstanding Invoices</h1>
              <p style={{ fontSize: 12, color: "#475569", margin: "2px 0 0" }}>Customer-wise · India + US · 1 USD = {data?.inrPerUsd} INR</p>
            </div>
          </div>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
            <button onClick={() => setShowTopActions(a => !a)} title={showTopActions ? "Hide action buttons" : "Show action buttons"}
              style={{ background: "transparent", border: "1px solid #334155", borderRadius: 7, color: "#64748b", cursor: "pointer", fontSize: 12, padding: "5px 10px", fontWeight: 600 }}>
              {showTopActions ? "Hide Actions" : "Show Actions"}
            </button>
            {showTopActions && (<>
              <button onClick={() => loadData(true)} disabled={refreshing} style={S.ghostBtn}>{refreshing ? "⟳ Refreshing..." : "⟳ Refresh from Stripe"}</button>
              <button onClick={doSend} disabled={sending} style={S.ghostBtn}>{sending ? "Sending..." : "✉ CS Reminders"}</button>
              <button onClick={doExport} disabled={exporting} style={S.exportBtn}>{exporting ? "Syncing..." : "↑ Sync to Sheet"}</button>
            </>)}
          </div>
        </div>

        {/* KPI tiles + Business Breakdown — AR tabs only */}
        {["all","active","inactive","autopay","manual"].includes(activeTab) && (
          <div style={{ padding: "20px 24px 0" }}>
            {/* KPI tiles row */}
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(170px,1fr))", gap: 14, marginBottom: 14 }}>
              {[
                { label: "Total Outstanding", val: fmtUSD(grandTotal),                                                    sub: `${displayRows.length} customers`, color: "#4f46e5", bg: "#eef2ff", icon: "💰" },
                { label: "Avg DSO",           val: `${aggregateDSO}d`,                                                     sub: "days outstanding",                color: "#0284c7", bg: "#f0f9ff", icon: "📅" },
                { label: "Past Due",          val: pastDueCnt.toString(),                                                  sub: "invoices overdue",                color: "#dc2626", bg: "#fef2f2", icon: "⚠️" },
                { label: "90+ Days (Critical)",val: fmtUSD((agingTot["90-180"]||0)+(agingTot["180+"]||0)),                sub: "critical aging",                  color: "#b91c1c", bg: "#fff1f2", icon: "🔴" },
                { label: "Current (0–30d)",   val: fmtUSD(agingTot["0-30"]||0),                                           sub: "within terms",                    color: "#15803d", bg: "#f0fdf4", icon: "✅" },
              ].map(({ label, val, sub, color, bg, icon }) => (
                <div key={label} style={{ background: bg, borderRadius: 12, padding: "16px 18px", boxShadow: "0 2px 8px rgba(0,0,0,0.07)", border: `1px solid ${color}25`, position: "relative" as const, overflow: "hidden" as const }}>
                  <div style={{ position: "absolute" as const, right: 12, top: 10, fontSize: 24, opacity: 0.15 }}>{icon}</div>
                  <div style={{ fontSize: 10, color: color, fontWeight: 800, textTransform: "uppercase" as const, letterSpacing: 1, marginBottom: 8, opacity: 0.85 }}>{label}</div>
                  <div style={{ fontSize: 26, fontWeight: 900, color: color, marginBottom: 3, letterSpacing: -0.8 }}>{val}</div>
                  <div style={{ fontSize: 12, color: color, fontWeight: 500, opacity: 0.6 }}>{sub}</div>
                </div>
              ))}
            </div>
            {/* Business type breakdown — compact inline strip */}
            {activeTab === "all" && bizStats.length > 0 && (
              <div style={{ background: "#1e293b", borderRadius: 10, padding: "12px 18px", boxShadow: "0 1px 4px rgba(0,0,0,0.12)", display: "flex", alignItems: "center", gap: 20, flexWrap: "wrap" }}>
                <div style={{ fontSize: 10, fontWeight: 700, color: "#64748b", textTransform: "uppercase" as const, letterSpacing: 0.8, whiteSpace: "nowrap" as const }}>By Type</div>
                {bizStats.map(({ biz, total, count, dso }) => {
                  const [fg] = bizColor(biz);
                  return (
                    <div key={biz} style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 14px", borderRadius: 8, background: "rgba(255,255,255,0.07)", border: "1px solid rgba(255,255,255,0.1)" }}>
                      <span style={{ fontSize: 13, fontWeight: 700, color: fg }}>{biz}</span>
                      <span style={{ fontSize: 14, fontWeight: 800, color: "#f1f5f9" }}>{fmtUSD(total)}</span>
                      <span style={{ fontSize: 13, color: "#64748b" }}>{count}c</span>
                      {dso > 0 && <span style={{ fontSize: 13, fontWeight: 700, color: dsoColor(dso), background: `${dsoBg(dso)}22`, borderRadius: 20, padding: "1px 7px", border: `1px solid ${dsoColor(dso)}44` }}>DSO {dso}d</span>}
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {msg && <div style={{ ...S.toast, margin: "12px 24px 0" }}>{msg}</div>}

        {/* Tab content */}
        <div style={{ flex: 1, padding: "16px 24px 32px" }}>

      {/* ── ADMIN LOGIN MODAL ── */}
      {showAdminModal && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.45)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 9999 }}
          onClick={e => { if (e.target === e.currentTarget) { setShowAdminModal(false); setAdminError(""); setAdminPwInput(""); } }}>
          <div style={{ background: "#fff", borderRadius: 14, padding: "32px 36px", boxShadow: "0 8px 40px rgba(0,0,0,0.22)", minWidth: 340 }}>
            <div style={{ fontSize: 22, fontWeight: 800, marginBottom: 6 }}>🔒 Admin Login</div>
            <div style={{ fontSize: 13, color: "#64748b", marginBottom: 20 }}>Enter the admin password to unlock all tabs.</div>
            <input
              type="password"
              autoFocus
              placeholder="Password"
              value={adminPwInput}
              onChange={e => setAdminPwInput(e.target.value)}
              onKeyDown={e => {
                if (e.key === "Enter") {
                  fetch("/api/admin-auth", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ password: adminPwInput }) })
                    .then(r => r.json())
                    .then((res: { ok: boolean }) => {
                      if (res.ok) {
                        setIsAdmin(true);
                        try { sessionStorage.setItem("dash_admin", "1"); } catch {}
                        setShowAdminModal(false); setAdminError(""); setAdminPwInput("");
                      } else { setAdminError("Incorrect password. Try again."); }
                    })
                    .catch(() => setAdminError("Network error. Try again."));
                }
              }}
              style={{ width: "100%", border: `1px solid ${adminError ? "#ef4444" : "#e2e8f0"}`, borderRadius: 8, padding: "10px 14px", fontSize: 15, outline: "none", boxSizing: "border-box" as const, marginBottom: 8 }}
            />
            {adminError && <div style={{ color: "#ef4444", fontSize: 13, marginBottom: 8 }}>{adminError}</div>}
            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end", marginTop: 12 }}>
              <button onClick={() => { setShowAdminModal(false); setAdminError(""); setAdminPwInput(""); }}
                style={{ padding: "9px 20px", borderRadius: 8, border: "1px solid #e2e8f0", background: "#f8fafc", fontWeight: 600, cursor: "pointer" }}>
                Cancel
              </button>
              <button onClick={() => {
                fetch("/api/admin-auth", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ password: adminPwInput }) })
                  .then(r => r.json())
                  .then((res: { ok: boolean }) => {
                    if (res.ok) {
                      setIsAdmin(true);
                      try { sessionStorage.setItem("dash_admin", "1"); } catch {}
                      setShowAdminModal(false); setAdminError(""); setAdminPwInput("");
                    } else { setAdminError("Incorrect password. Try again."); }
                  })
                  .catch(() => setAdminError("Network error. Try again."));
              }}
                style={{ padding: "9px 20px", borderRadius: 8, border: "none", background: "linear-gradient(135deg,#6366f1,#4338ca)", color: "#fff", fontWeight: 700, cursor: "pointer" }}>
                Login
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ── LEDGER TAB ── */}
      {activeTab === "ledger" && (
        <div>
          {/* Ledger header */}
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 16, flexWrap: "wrap" }}>
            <div style={{ fontSize: 13, color: "#64748b", fontWeight: 600 }}>
              All active customers · last 18 months · cached up to 10 min
            </div>
            <button
              onClick={() => loadLedger(true)}
              disabled={ledgerLoading}
              style={{ fontSize: 12, background: "rgba(99,102,241,0.08)", color: "#6366f1", border: "1px solid #c7d2fe", borderRadius: 8, padding: "6px 14px", fontWeight: 700, cursor: "pointer" }}>
              {ledgerLoading ? "⟳ Loading..." : "⟳ Refresh"}
            </button>
            <button onClick={downloadLedgerSummaryCSV} style={{ fontSize: 12, background: "#f0fdf4", color: "#16a34a", border: "1px solid #86efac", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
              ⬇ CSV (Summary)
            </button>
            <button onClick={downloadLedgerInvoicesCSV} style={{ fontSize: 12, background: "#eff6ff", color: "#2563eb", border: "1px solid #93c5fd", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
              ⬇ CSV (Invoices)
            </button>
            <button onClick={downloadLedgerExcel} style={{ fontSize: 12, background: "#f0f9ff", color: "#0369a1", border: "1px solid #7dd3fc", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
              ⬇ Excel (.xlsx)
            </button>
          </div>

          {ledgerLoading && (
            <div style={S.center}>
              <div style={S.spin} />
              <p style={{ marginTop: 16, color: "#64748b", fontSize: 14 }}>Fetching all invoices from Stripe (this may take 20–40s)...</p>
            </div>
          )}

          {ledgerError && (
            <div style={{ background: "#fef2f2", border: "1px solid #fecaca", borderRadius: 10, padding: "16px 20px", color: "#dc2626", marginBottom: 16 }}>
              ⚠ {ledgerError}
            </div>
          )}

          {!ledgerLoading && ledgerData && (
            <>
              {/* Ledger filter bar */}
              <div style={{ marginBottom: 12, display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", background: "#fff", padding: "12px 16px", borderRadius: 10, boxShadow: "0 1px 3px rgba(0,0,0,0.05)" }}>
                <input
                  style={S.searchInput}
                  placeholder="🔍  Search domain, customer, email..."
                  value={ledgerSearch}
                  onChange={e => setLedgerSearch(e.target.value)}
                />
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <label style={{ fontSize: 13, color: "#64748b", fontWeight: 700, whiteSpace: "nowrap" }}>Account</label>
                  <select style={{ ...sel, width: 100 }} value={ledgerAcctF} onChange={e => setLedgerAcctF(e.target.value)}>
                    <option value="All">All</option>
                    <option value="India">India</option>
                    <option value="US">US</option>
                  </select>
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <label style={{ fontSize: 13, color: "#64748b", fontWeight: 700, whiteSpace: "nowrap" }}>Status</label>
                  <select style={{ ...sel, width: 120 }} value={ledgerStatF} onChange={e => setLedgerStatF(e.target.value)}>
                    <option value="All">All</option>
                    {ledgerStatOptions.map(s => <option key={s} value={s}>{s}</option>)}
                  </select>
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <label style={{ fontSize: 13, color: "#64748b", fontWeight: 700, whiteSpace: "nowrap" }}>Business</label>
                  <select style={{ ...sel, width: 140 }} value={ledgerBizF} onChange={e => setLedgerBizF(e.target.value)}>
                    <option value="All">All</option>
                    {ledgerBizOptions.map(b => <option key={b} value={b}>{b}</option>)}
                  </select>
                </div>
                <span style={{ fontSize: 13, color: "#64748b", fontWeight: 500 }}>{ledgerRows.length} customers</span>
                {(ledgerSearch || ledgerAcctF !== "All" || ledgerStatF !== "All" || ledgerBizF !== "All") && (
                  <button
                    onClick={() => { setLedgerSearch(""); setLedgerAcctF("All"); setLedgerStatF("All"); setLedgerBizF("All"); }}
                    style={{ fontSize: 12, color: "#ef4444", background: "#fee2e2", border: "1px solid #fca5a5", borderRadius: 20, padding: "4px 12px", cursor: "pointer", fontWeight: 600 }}>
                    ✕ Clear
                  </button>
                )}
              </div>

              {/* Ledger table */}
              <div style={S.tableWrap}>
                <table style={S.table}>
                  <thead>
                    <tr>
                      {([
                        { label: "Domain",          col: "domain" },
                        { label: "Account",         col: null },
                        { label: "Status",          col: null },
                        { label: "Business",        col: null },
                        { label: "CS Owner",        col: null },
                        { label: "Payment",         col: null },
                        { label: "Start Date",      col: "first_invoice_date" },
                        { label: "Latest Invoice",  col: "latest_invoice_date" },
                        { label: "# Invoices",      col: null },
                        { label: "Actions",         col: null },
                      ] as { label: string; col: string | null }[]).map(({ label, col }) => (
                        <th
                          key={label}
                          onClick={col ? () => {
                            if (ledgerSortCol === col) setLedgerSortDir(d => d === "asc" ? "desc" : "asc");
                            else { setLedgerSortCol(col as typeof ledgerSortCol); setLedgerSortDir("desc"); }
                          } : undefined}
                          style={{ ...S.th, color: "#475569", cursor: col ? "pointer" : "default", userSelect: "none" }}>
                          {label}{col && ledgerSortCol === col ? (ledgerSortDir === "asc" ? " ↑" : " ↓") : ""}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {ledgerRows.length === 0 ? (
                      <tr><td colSpan={10} style={{ textAlign: "center", padding: 48, color: "#94a3b8" }}>
                        <div style={{ fontSize: 32, marginBottom: 8 }}>🔍</div>
                        <div style={{ fontWeight: 600 }}>No customers match your filters</div>
                      </td></tr>
                    ) : ledgerRows.map((cust, i) => {
                      const isExp = ledgerExpanded.has(cust.customer_id);
                      const rowBg = i % 2 === 0 ? "#fff" : "#fafbff";
                      const [bizFg, bizBg, bizBorder] = cust.business ? bizColor(cust.business) : ["#6b7280", "#f3f4f6", "#e5e7eb"];

                      return (
                        <>
                          <tr
                            key={cust.customer_id}
                            style={{ background: rowBg }}
                            onMouseEnter={e => (e.currentTarget.style.background = "#f0f4ff")}
                            onMouseLeave={e => (e.currentTarget.style.background = rowBg)}>
                            <td style={S.td}>
                              <div style={{ fontWeight: 600, fontSize: 13, color: "#0f172a", cursor: 'pointer', textDecoration: 'underline' }} onClick={() => setCustomerModal({domain: cust.domain || '', name: cust.customer_name || cust.domain || ''})}>{cust.domain || "—"}</div>
                              <div style={{ fontSize: 13, color: "#94a3b8", marginTop: 1 }}>{cust.customer_name}</div>
                              <div style={{ fontSize: 10, color: "#cbd5e1", marginTop: 1 }}>{cust.customer_email}</div>
                            </td>
                            <td style={S.td}><span style={acctStyle(cust.account)}>{cust.account}</span></td>
                            <td style={S.td}>{cust.customer_status ? <span style={statusStyle(cust.customer_status)}>{cust.customer_status}</span> : <span style={{ color: "#cbd5e1" }}>—</span>}</td>
                            <td style={S.td}>{cust.business ? <span style={{ background: bizBg, color: bizFg, border: `1px solid ${bizBorder}`, borderRadius: 20, padding: "3px 10px", fontSize: 12, fontWeight: 700 }}>{cust.business}</span> : <span style={{ color: "#cbd5e1" }}>—</span>}</td>
                            <td style={S.td}><span style={{ fontSize: 12, color: "#475569" }}>{cust.cs_email?.split("@")[0] || "—"}</span></td>
                            <td style={S.td}>
                              {cust.collection_method === "charge_automatically"
                                ? <span style={{ background: "#ede9fe", color: "#6366f1", borderRadius: 20, padding: "3px 10px", fontSize: 13, fontWeight: 700, border: "1px solid #c4b5fd" }}>🤖 Auto</span>
                                : <span style={{ background: "#fef9c3", color: "#92400e", borderRadius: 20, padding: "3px 10px", fontSize: 13, fontWeight: 700, border: "1px solid #fde68a" }}>📧 Manual</span>}
                            </td>
                            <td style={{ ...S.td, fontSize: 12, color: "#475569" }}>{fmtDate(cust.first_invoice_date)}</td>
                            <td style={{ ...S.td, fontSize: 12, color: "#475569" }}>{fmtDate(cust.latest_invoice_date)}</td>
                            <td style={{ ...S.td, fontWeight: 700, color: "#4338ca", cursor: "pointer", userSelect: "none" }}
                              onClick={() => toggleLedgerExpand(cust.customer_id)}>
                              <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                                <span style={{ fontSize: 10, background: "#ede9fe", color: "#6366f1", borderRadius: 10, padding: "2px 8px", fontWeight: 700 }}>
                                  {isExp ? "▲" : "▼"} {cust.invoices.length}
                                </span>
                              </div>
                            </td>
                            <td style={S.td}>
                              <button
                                onClick={() => toggleLedgerExpand(cust.customer_id)}
                                style={{ fontSize: 13, background: isExp ? "#ede9fe" : "#f8fafc", color: "#6366f1", border: "1px solid #c4b5fd", borderRadius: 6, padding: "4px 10px", cursor: "pointer", fontWeight: 600 }}>
                                {isExp ? "▲ Collapse" : "▼ View Invoices"}
                              </button>
                            </td>
                          </tr>

                          {/* ── Expanded invoice rows ── */}
                          {isExp && (
                            <>
                              <tr style={{ background: "#f5f3ff" }}>
                                <td colSpan={10} style={{ padding: "6px 14px 4px", borderLeft: "3px solid #818cf8" }}>
                                  <div style={{ display: "flex", gap: 20, fontSize: 10, fontWeight: 700, color: "#6366f1", textTransform: "uppercase" as const, letterSpacing: 0.6 }}>
                                    <span style={{ minWidth: 130 }}>Invoice #</span>
                                    <span style={{ minWidth: 100 }}>Invoice Date</span>
                                    <span style={{ minWidth: 100 }}>Due Date</span>
                                    <span style={{ minWidth: 160 }}>Service Period</span>
                                    <span style={{ minWidth: 80 }}>Status</span>
                                    <span style={{ minWidth: 100 }}>Amount</span>
                                    <span>Actions</span>
                                  </div>
                                </td>
                              </tr>
                              {cust.invoices.map((inv: AllCustomerInvoice) => (
                                <tr key={inv.id} style={{ background: "#f5f3ff", borderLeft: "3px solid #818cf8" }}>
                                  <td colSpan={10} style={{ padding: "7px 14px", borderBottom: "1px solid #ede9fe" }}>
                                    <div style={{ display: "flex", gap: 20, alignItems: "center", flexWrap: "wrap" }}>
                                      <span style={{ minWidth: 130, fontFamily: "monospace", color: "#6366f1", fontWeight: 700, fontSize: 12 }}>
                                        {inv.invoice_number}
                                      </span>
                                      <span style={{ minWidth: 100, fontSize: 12, color: "#475569" }}>
                                        {fmtDate(inv.invoice_date)}
                                      </span>
                                      <span style={{ minWidth: 100, fontSize: 12, color: inv.due_date ? "#475569" : "#94a3b8" }}>
                                        {fmtDate(inv.due_date) || "—"}
                                      </span>
                                      <span style={{ minWidth: 160, fontSize: 13, color: "#64748b" }}>
                                        {inv.period_start && inv.period_end
                                          ? `${fmtDate(inv.period_start)} → ${fmtDate(inv.period_end)}`
                                          : "—"}
                                      </span>
                                      <span style={{ minWidth: 80 }}>
                                        <span style={invoiceStatusStyle(inv.status)}>{inv.status}</span>
                                      </span>
                                      <span style={{ minWidth: 100, fontWeight: 700, fontSize: 13, color: "#0f172a" }}>
                                        {inv.currency} {inv.amount.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                                        {inv.status === "paid" && inv.amount_paid < inv.amount && (
                                          <span style={{ fontSize: 10, color: "#f59e0b", marginLeft: 4 }}>
                                            (paid {inv.currency} {inv.amount_paid.toLocaleString()})
                                          </span>
                                        )}
                                      </span>
                                      <span style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                                        {inv.invoice_url && (
                                          <a href={inv.invoice_url} target="_blank" rel="noreferrer"
                                            style={{ fontSize: 13, color: "#6366f1", background: "#ede9fe", border: "1px solid #c4b5fd", borderRadius: 6, padding: "3px 8px", fontWeight: 600, textDecoration: "none" }}>
                                            🔗 View
                                          </a>
                                        )}
                                        {inv.invoice_pdf && (
                                          <a href={inv.invoice_pdf} target="_blank" rel="noreferrer" download
                                            style={{ fontSize: 13, color: "#0891b2", background: "#ecfeff", border: "1px solid #a5f3fc", borderRadius: 6, padding: "3px 8px", fontWeight: 600, textDecoration: "none" }}>
                                            ⬇ PDF
                                          </a>
                                        )}
                                        {inv.receipt_url && inv.status === "paid" && (
                                          <a href={inv.receipt_url} target="_blank" rel="noreferrer"
                                            style={{ fontSize: 13, color: "#059669", background: "#ecfdf5", border: "1px solid #6ee7b7", borderRadius: 6, padding: "3px 8px", fontWeight: 600, textDecoration: "none" }}>
                                            🧾 Receipt
                                          </a>
                                        )}
                                      </span>
                                    </div>
                                    {inv.description && (
                                      <div style={{ fontSize: 10, color: "#94a3b8", marginTop: 3, paddingLeft: 0 }}>
                                        {inv.description.slice(0, 100)}
                                      </div>
                                    )}
                                  </td>
                                </tr>
                              ))}
                            </>
                          )}
                        </>
                      );
                    })}
                  </tbody>
              </table>
              </div>
              {/* Pagination */}
              {displayRows.length > PAGE_SIZE && (
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "12px 20px", background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 12, marginBottom: 8 }}>
                <span style={{ fontSize: 13, color: "#64748b" }}>
                  Showing {currentPage * PAGE_SIZE + 1}–{Math.min((currentPage + 1) * PAGE_SIZE, displayRows.length)} of {displayRows.length} customers
                </span>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <button onClick={() => setCurrentPage(p => Math.max(0, p - 1))} disabled={currentPage === 0} style={{ padding: "6px 16px", borderRadius: 6, border: "1px solid #cbd5e1", background: currentPage === 0 ? "#f1f5f9" : "#1e293b", color: currentPage === 0 ? "#94a3b8" : "#fff", cursor: currentPage === 0 ? "not-allowed" : "pointer", fontSize: 13, fontWeight: 600 }}>← Prev</button>
                  <span style={{ fontSize: 13, color: "#334155", fontWeight: 600 }}>Page {currentPage + 1} / {Math.ceil(displayRows.length / PAGE_SIZE)}</span>
                  <button onClick={() => setCurrentPage(p => Math.min(Math.ceil(displayRows.length / PAGE_SIZE) - 1, p + 1))} disabled={(currentPage + 1) * PAGE_SIZE >= displayRows.length} style={{ padding: "6px 16px", borderRadius: 6, border: "1px solid #cbd5e1", background: (currentPage + 1) * PAGE_SIZE >= displayRows.length ? "#f1f5f9" : "#1e293b", color: (currentPage + 1) * PAGE_SIZE >= displayRows.length ? "#94a3b8" : "#fff", cursor: (currentPage + 1) * PAGE_SIZE >= displayRows.length ? "not-allowed" : "pointer", fontSize: 13, fontWeight: 600 }}>Next →</button>
                </div>
              </div>
              )}
              <div style={{ textAlign: "center", padding: "12px 0", color: "#94a3b8", fontSize: 12 }}>
                Showing customers with invoices in last 18 months · Excludes churned with no activity in 3 months
              </div>
            </>
          )}
        </div>
      )}

      {/* ── PLAN CHANGES (UPGRADE/DOWNGRADE) TAB ── */}
      {activeTab === "planChanges" && (
        <div>
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 16, flexWrap: "wrap" }}>
            <div style={{ display: "flex", background: "#f1f5f9", borderRadius: 8, padding: 3, gap: 2 }}>
              <button
                onClick={() => setPlanViewMode("tier")}
                style={{ fontSize: 12, fontWeight: 700, padding: "6px 14px", borderRadius: 6, border: "none", cursor: "pointer",
                  background: planViewMode === "tier" ? "#6366f1" : "transparent", color: planViewMode === "tier" ? "#fff" : "#64748b" }}>
                🎚 Subscription Tier
              </button>
              <button
                onClick={() => setPlanViewMode("revenue")}
                style={{ fontSize: 12, fontWeight: 700, padding: "6px 14px", borderRadius: 6, border: "none", cursor: "pointer",
                  background: planViewMode === "revenue" ? "#6366f1" : "transparent", color: planViewMode === "revenue" ? "#fff" : "#64748b" }}>
                💰 Monthly Revenue
              </button>
            </div>
            <div style={{ fontSize: 13, color: "#64748b", fontWeight: 600 }}>
              {planViewMode === "tier"
                ? "Stripe subscription tier changes"
                : "Month-over-month invoiced revenue"}
            </div>
            {planViewMode === "tier" ? (
              <>
                <button
                  onClick={loadPlanChanges}
                  disabled={planLoading}
                  style={{ fontSize: 12, background: "rgba(99,102,241,0.08)", color: "#6366f1", border: "1px solid #c7d2fe", borderRadius: 8, padding: "6px 14px", fontWeight: 700, cursor: "pointer" }}>
                  {planLoading ? "⟳ Checking..." : "⟳ Check for changes"}
                </button>
                <button onClick={downloadPlanCSV} style={{ fontSize: 12, background: "#f0fdf4", color: "#16a34a", border: "1px solid #86efac", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
                  ⬇ CSV
                </button>
                <button onClick={downloadPlanExcel} style={{ fontSize: 12, background: "#f0f9ff", color: "#0369a1", border: "1px solid #7dd3fc", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
                  ⬇ Excel (.xlsx)
                </button>
              </>
            ) : (
              <>
                <button
                  onClick={() => loadLedger(true)}
                  disabled={ledgerLoading}
                  style={{ fontSize: 12, background: "rgba(99,102,241,0.08)", color: "#6366f1", border: "1px solid #c7d2fe", borderRadius: 8, padding: "6px 14px", fontWeight: 700, cursor: "pointer" }}>
                  {ledgerLoading ? "⟳ Loading..." : "⟳ Refresh"}
                </button>
                <button onClick={downloadRevenueCSV} style={{ fontSize: 12, background: "#f0fdf4", color: "#16a34a", border: "1px solid #86efac", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
                  ⬇ CSV
                </button>
                <button onClick={downloadRevenueExcel} style={{ fontSize: 12, background: "#f0f9ff", color: "#0369a1", border: "1px solid #7dd3fc", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
                  ⬇ Excel (.xlsx)
                </button>
              </>
            )}
          </div>

          {planViewMode === "tier" && (
          <>
          {!planLoading && planData && (
            <div style={{ display: "flex", gap: 12, marginBottom: 16, flexWrap: "wrap" }}>
              <div style={{ background: "#fff", border: "1px solid #bbf7d0", borderRadius: 10, padding: "12px 18px" }}>
                <div style={{ fontSize: 13, color: "#16a34a", fontWeight: 700, textTransform: "uppercase" as const }}>⬆ Upgrades</div>
                <div style={{ fontSize: 22, fontWeight: 800, color: "#16a34a" }}>{planUpgradeCount}</div>
              </div>
              <div style={{ background: "#fff", border: "1px solid #fecaca", borderRadius: 10, padding: "12px 18px" }}>
                <div style={{ fontSize: 13, color: "#dc2626", fontWeight: 700, textTransform: "uppercase" as const }}>⬇ Downgrades</div>
                <div style={{ fontSize: 22, fontWeight: 800, color: "#dc2626" }}>{planDowngradeCount}</div>
              </div>
            </div>
          )}

          {!planLoading && planData && planData.subscriptions_found === 0 && (
            <div style={{ background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 10, padding: "14px 20px", color: "#92400e", marginBottom: 16, fontSize: 13 }}>
              ⚠ Stripe returned <b>0 active/trialing subscription objects</b> across both accounts. This tab tracks changes to Stripe <b>Subscription</b> price/tier — if your customers are invoiced directly (one-off invoices, not attached to a Stripe Subscription), there's nothing here to track and this view will stay empty. The <b>💰 Monthly Revenue</b> view (based on actual invoices) is the one that will show data for that billing setup.
            </div>
          )}

          {!planLoading && planData && planCurrentRows.length > 0 && (
            <div style={{ marginBottom: 20 }}>
              <div style={S.sectionLabel}>Current Subscriptions (as of last check)</div>
              <div style={S.tableWrap}>
                <table style={S.table}>
                  <thead>
                    <tr>
                      {["Domain","Account","Business","CS Owner","Currency","Plan Value","Plan Summary","Status"].map(label => (
                        <th key={label} style={{ ...S.th, color: "#475569" }}>{label}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {planCurrentRows.map((c, i) => {
                      const rowBg = i % 2 === 0 ? "#fff" : "#fafbff";
                      const statusStyle: React.CSSProperties =
                        c.status === "Upgrade"   ? { color: "#065f46", background: "#d1fae5", border: "1px solid #6ee7b7" } :
                        c.status === "Downgrade" ? { color: "#7f1d1d", background: "#fee2e2", border: "1px solid #fca5a5" } :
                        c.status === "Currency Switch" ? { color: "#92400e", background: "#fef3c7", border: "1px solid #fcd34d" } :
                        c.status === "Baseline" ? { color: "#075985", background: "#e0f2fe", border: "1px solid #7dd3fc" } :
                        c.status === "No Change" ? { color: "#64748b", background: "#f1f5f9", border: "1px solid #e2e8f0" } :
                        { color: "#374151", background: "#f3f4f6", border: "1px solid #d1d5db" };
                      return (
                        <tr key={`${c.account}-${c.customer_id}`} style={{ background: rowBg }}>
                          <td style={S.td}>
                            <div style={{ fontWeight: 600, fontSize: 13, color: "#0f172a" }}>{c.domain || "—"}</div>
                            <div style={{ fontSize: 13, color: "#94a3b8" }}>{c.customer_name}</div>
                          </td>
                          <td style={S.td}><span style={acctStyle(c.account)}>{c.account}</span></td>
                          <td style={S.td}>{c.business || <span style={{ color: "#cbd5e1" }}>—</span>}</td>
                          <td style={S.td}><span style={{ fontSize: 12, color: "#475569" }}>{c.cs_email?.split("@")[0] || "—"}</span></td>
                          <td style={S.td}>{c.currency}</td>
                          <td style={{ ...S.td, fontWeight: 700 }}>{c.plan_value.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
                          <td style={{ ...S.td, fontSize: 12, color: "#64748b" }}>{c.plan_summary || "—"}</td>
                          <td style={S.td}>
                            <span style={{ borderRadius: 20, padding: "3px 10px", fontSize: 13, fontWeight: 700, display: "inline-block", whiteSpace: "nowrap", ...statusStyle }}>
                              {c.status === "Upgrade" ? "⬆ " : c.status === "Downgrade" ? "⬇ " : ""}{c.status}
                            </span>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {planLoading && (
            <div style={S.center}>
              <div style={S.spin} />
              <p style={{ marginTop: 16, color: "#64748b", fontSize: 14 }}>Comparing current Stripe subscriptions against the last known snapshot...</p>
            </div>
          )}

          {planError && (
            <div style={{ background: "#fef2f2", border: "1px solid #fecaca", borderRadius: 10, padding: "16px 20px", color: "#dc2626", marginBottom: 16 }}>
              ⚠ {planError}
            </div>
          )}

          {!planLoading && planData && (
            <>
              <div style={{ marginBottom: 12, display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", background: "#fff", padding: "12px 16px", borderRadius: 10, boxShadow: "0 1px 3px rgba(0,0,0,0.05)" }}>
                <input
                  style={S.searchInput}
                  placeholder="🔍  Search domain, customer, business..."
                  value={planSearch}
                  onChange={e => setPlanSearch(e.target.value)}
                />
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <label style={{ fontSize: 13, color: "#64748b", fontWeight: 700, whiteSpace: "nowrap" }}>Account</label>
                  <select style={{ ...sel, width: 100 }} value={planAcctF} onChange={e => setPlanAcctF(e.target.value)}>
                    <option value="All">All</option>
                    <option value="India">India</option>
                    <option value="US">US</option>
                  </select>
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <label style={{ fontSize: 13, color: "#64748b", fontWeight: 700, whiteSpace: "nowrap" }}>Type</label>
                  <select style={{ ...sel, width: 140 }} value={planTypeF} onChange={e => setPlanTypeF(e.target.value as typeof planTypeF)}>
                    <option value="All">All</option>
                    <option value="Upgrade">Upgrade</option>
                    <option value="Downgrade">Downgrade</option>
                    <option value="Currency Switch">Currency Switch</option>
                    <option value="Plan Changed">Plan Changed</option>
                  </select>
                </div>
                <div style={{ position: "relative" }}>
                  <label style={{ fontSize: 13, color: "#64748b", fontWeight: 700, whiteSpace: "nowrap", marginRight: 6 }}>Month</label>
                  <button
                    onClick={() => setPlanMonthPickerOpen(v => !v)}
                    style={{ ...sel, width: "auto", minWidth: 140, textAlign: "left", display: "inline-flex", alignItems: "center", justifyContent: "space-between", gap: 8 }}>
                    <span>
                      {planMonthsF.size === 0
                        ? "All months"
                        : planMonthsF.size <= 2
                          ? Array.from(planMonthsF).sort().reverse().map(planMonthLabel).join(", ")
                          : `${planMonthsF.size} months selected`}
                    </span>
                    <span style={{ fontSize: 10 }}>{planMonthPickerOpen ? "▲" : "▼"}</span>
                  </button>
                  {planMonthPickerOpen && (
                    <div style={{
                      position: "absolute", top: "100%", left: 0, marginTop: 4, zIndex: 20,
                      background: "#fff", border: "1px solid #e2e8f0", borderRadius: 8,
                      boxShadow: "0 4px 16px rgba(0,0,0,0.12)", padding: 10, minWidth: 180, maxHeight: 240, overflowY: "auto",
                    }}>
                      {planMonthOptions.length === 0 ? (
                        <div style={{ fontSize: 12, color: "#94a3b8", padding: "4px 6px" }}>No dated changes yet</div>
                      ) : planMonthOptions.map(ym => (
                        <label key={ym} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, color: "#374151", padding: "4px 6px", cursor: "pointer", borderRadius: 5 }}>
                          <input type="checkbox" checked={planMonthsF.has(ym)} onChange={() => togglePlanMonth(ym)} />
                          {planMonthLabel(ym)}
                        </label>
                      ))}
                      <div style={{ display: "flex", justifyContent: "space-between", marginTop: 8, paddingTop: 8, borderTop: "1px solid #f1f5f9" }}>
                        <button
                          onClick={() => setPlanMonthsF(new Set())}
                          style={{ fontSize: 13, color: "#ef4444", background: "none", border: "none", cursor: "pointer", fontWeight: 600 }}>
                          Clear
                        </button>
                        <button
                          onClick={() => setPlanMonthPickerOpen(false)}
                          style={{ fontSize: 13, color: "#6366f1", background: "none", border: "none", cursor: "pointer", fontWeight: 600 }}>
                          Done
                        </button>
                      </div>
                    </div>
                  )}
                </div>
                <span style={{ fontSize: 13, color: "#64748b", fontWeight: 500 }}>{planRows.length} changes</span>
              </div>

              <div style={S.tableWrap}>
                <table style={S.table}>
                  <thead>
                    <tr>
                      {["Detected","Domain","Account","Business","CS Owner","Currency","Change","Previous Plan","New Plan"].map(label => (
                        <th key={label} style={{ ...S.th, color: "#475569" }}>{label}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {planRows.length === 0 ? (
                      <tr><td colSpan={9} style={{ textAlign: "center", padding: 48, color: "#94a3b8" }}>
                        <div style={{ fontSize: 32, marginBottom: 8 }}>📈</div>
                        <div style={{ fontWeight: 600 }}>No plan changes detected yet</div>
                      </td></tr>
                    ) : planRows.map((c, i) => {
                      const rowBg = i % 2 === 0 ? "#fff" : "#fafbff";
                      const typeStyle: React.CSSProperties =
                        c.change_type === "Upgrade"   ? { color: "#065f46", background: "#d1fae5", border: "1px solid #6ee7b7" } :
                        c.change_type === "Downgrade" ? { color: "#7f1d1d", background: "#fee2e2", border: "1px solid #fca5a5" } :
                        c.change_type === "Currency Switch" ? { color: "#92400e", background: "#fef3c7", border: "1px solid #fcd34d" } :
                        { color: "#374151", background: "#f3f4f6", border: "1px solid #d1d5db" };
                      return (
                        <tr key={`${c.customer_id}-${c.account}-${c.detected_at}`} style={{ background: rowBg }}>
                          <td style={{ ...S.td, fontSize: 12, color: "#475569" }}>{fmtDate(c.detected_at.split("T")[0])}</td>
                          <td style={S.td}>
                            <div style={{ fontWeight: 600, fontSize: 13, color: "#0f172a" }}>{c.domain || "—"}</div>
                            <div style={{ fontSize: 13, color: "#94a3b8" }}>{c.customer_name}</div>
                          </td>
                          <td style={S.td}><span style={acctStyle(c.account)}>{c.account}</span></td>
                          <td style={S.td}>{c.business || <span style={{ color: "#cbd5e1" }}>—</span>}</td>
                          <td style={S.td}><span style={{ fontSize: 12, color: "#475569" }}>{c.cs_email?.split("@")[0] || "—"}</span></td>
                          <td style={{ ...S.td, fontWeight: 700, color: "#475569" }}>{c.new_currency || c.previous_currency || "—"}</td>
                          <td style={S.td}>
                            <span style={{ borderRadius: 20, padding: "3px 10px", fontSize: 13, fontWeight: 700, display: "inline-block", ...typeStyle }}>
                              {c.change_type === "Upgrade" ? "⬆ " : c.change_type === "Downgrade" ? "⬇ " : ""}{c.change_type}
                            </span>
                          </td>
                          <td style={{ ...S.td, fontSize: 12 }}>
                            <div style={{ color: "#475569" }}>{c.previous_plan || "—"}</div>
                            <div style={{ color: "#94a3b8" }}>{c.previous_value.toFixed(2)}</div>
                          </td>
                          <td style={{ ...S.td, fontSize: 12 }}>
                            <div style={{ color: "#0f172a", fontWeight: 600 }}>{c.new_plan || "—"}</div>
                            <div style={{ color: "#94a3b8" }}>{c.new_value.toFixed(2)}</div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </>
          )}
          </>
          )}

          {planViewMode === "revenue" && (
            <>
              {ledgerLoading && (
                <div style={S.center}>
                  <div style={S.spin} />
                  <p style={{ marginTop: 16, color: "#64748b", fontSize: 14 }}>Fetching invoice history from Stripe (this may take 20–40s)...</p>
                </div>
              )}

              {ledgerError && (
                <div style={{ background: "#fef2f2", border: "1px solid #fecaca", borderRadius: 10, padding: "16px 20px", color: "#dc2626", marginBottom: 16 }}>
                  ⚠ {ledgerError}
                </div>
              )}

              {!ledgerLoading && ledgerData && (
                <>
                  <div style={{ display: "flex", gap: 12, marginBottom: 16, flexWrap: "wrap" }}>
                    <div style={{ background: "#fff", border: "1px solid #bbf7d0", borderRadius: 10, padding: "12px 18px" }}>
                      <div style={{ fontSize: 13, color: "#16a34a", fontWeight: 700, textTransform: "uppercase" as const }}>⬆ Net Upsell (selected range)</div>
                      <div style={{ fontSize: 22, fontWeight: 800, color: "#16a34a" }}>{revenueUpgradeCount}</div>
                      <div style={{ fontSize: 12, color: "#16a34a", marginTop: 2 }}>
                        {revenueNetUpsellTotals.size === 0 ? "—" : Array.from(revenueNetUpsellTotals.entries()).map(([cur, amt]) => `+${cur} ${amt.toLocaleString("en-US", { maximumFractionDigits: 0 })}`).join(" · ")}
                      </div>
                    </div>
                    <div style={{ background: "#fff", border: "1px solid #fecaca", borderRadius: 10, padding: "12px 18px" }}>
                      <div style={{ fontSize: 13, color: "#dc2626", fontWeight: 700, textTransform: "uppercase" as const }}>⬇ Net Downgrade (selected range)</div>
                      <div style={{ fontSize: 22, fontWeight: 800, color: "#dc2626" }}>{revenueDowngradeCount}</div>
                      <div style={{ fontSize: 12, color: "#dc2626", marginTop: 2 }}>
                        {revenueNetDowngradeTotals.size === 0 ? "—" : Array.from(revenueNetDowngradeTotals.entries()).map(([cur, amt]) => `-${cur} ${amt.toLocaleString("en-US", { maximumFractionDigits: 0 })}`).join(" · ")}
                      </div>
                    </div>
                  </div>

                  <div style={{ marginBottom: 12, display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", background: "#fff", padding: "12px 16px", borderRadius: 10, boxShadow: "0 1px 3px rgba(0,0,0,0.05)" }}>
                    <input
                      style={S.searchInput}
                      placeholder="🔍  Search domain, customer, business..."
                      value={planSearch}
                      onChange={e => setPlanSearch(e.target.value)}
                    />
                    <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                      <label style={{ fontSize: 13, color: "#64748b", fontWeight: 700, whiteSpace: "nowrap" }}>Account</label>
                      <select style={{ ...sel, width: 100 }} value={planAcctF} onChange={e => setPlanAcctF(e.target.value)}>
                        <option value="All">All</option>
                        <option value="India">India</option>
                        <option value="US">US</option>
                      </select>
                    </div>
                    <div style={{ position: "relative" }}>
                      <label style={{ fontSize: 13, color: "#64748b", fontWeight: 700, whiteSpace: "nowrap", marginRight: 6 }}>Months to compare</label>
                      <button
                        onClick={() => setRevenueMonthPickerOpen(v => !v)}
                        style={{ ...sel, width: "auto", minWidth: 160, textAlign: "left", display: "inline-flex", alignItems: "center", justifyContent: "space-between", gap: 8 }}>
                        <span>
                          {revenueMonthsF.size === 0
                            ? "Select months..."
                            : Array.from(revenueMonthsF).sort().map(planMonthLabel).join(", ")}
                        </span>
                        <span style={{ fontSize: 10 }}>{revenueMonthPickerOpen ? "▲" : "▼"}</span>
                      </button>
                      {revenueMonthPickerOpen && (
                        <div style={{
                          position: "absolute", top: "100%", left: 0, marginTop: 4, zIndex: 20,
                          background: "#fff", border: "1px solid #e2e8f0", borderRadius: 8,
                          boxShadow: "0 4px 16px rgba(0,0,0,0.12)", padding: 10, minWidth: 180, maxHeight: 240, overflowY: "auto",
                        }}>
                          {revenueMonthOptions.length === 0 ? (
                            <div style={{ fontSize: 12, color: "#94a3b8", padding: "4px 6px" }}>No invoiced months found</div>
                          ) : revenueMonthOptions.map(ym => (
                            <label key={ym} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, color: "#374151", padding: "4px 6px", cursor: "pointer", borderRadius: 5 }}>
                              <input type="checkbox" checked={revenueMonthsF.has(ym)} onChange={() => toggleRevenueMonth(ym)} />
                              {planMonthLabel(ym)}
                            </label>
                          ))}
                          <div style={{ display: "flex", justifyContent: "space-between", marginTop: 8, paddingTop: 8, borderTop: "1px solid #f1f5f9", gap: 10 }}>
                            <button
                              onClick={() => setRevenueMonthsF(new Set(sensibleDefaultMonths))}
                              style={{ fontSize: 13, color: "#ef4444", background: "none", border: "none", cursor: "pointer", fontWeight: 600 }}>
                              Reset to latest 2
                            </button>
                            <button
                              onClick={() => setRevenueMonthsF(new Set(revenueMonthOptions))}
                              style={{ fontSize: 13, color: "#16a34a", background: "none", border: "none", cursor: "pointer", fontWeight: 600 }}>
                              Select all
                            </button>
                            <button
                              onClick={() => setRevenueMonthPickerOpen(false)}
                              style={{ fontSize: 13, color: "#6366f1", background: "none", border: "none", cursor: "pointer", fontWeight: 600 }}>
                              Done
                            </button>
                          </div>
                        </div>
                      )}
                    </div>
                    <span style={{ fontSize: 13, color: "#64748b", fontWeight: 500 }}>{revenueEvents.length} changes · {revenueRows.length} customers</span>
                  </div>

                  <div style={S.tableWrap}>
                    <table style={S.table}>
                      <thead>
                        <tr>
                          {["Domain","Account","Business","CS Owner","Currency","Month","Change","Previous","New","Invoices"].map(label => (
                            <th key={label} style={{ ...S.th, color: "#475569" }}>{label}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {revenueEvents.length === 0 ? (
                          revenueMonthsF.size === 0 ? (
                            <tr><td colSpan={10} style={{ textAlign: "center", padding: 48, color: "#94a3b8" }}>
                              <div style={{ fontSize: 32, marginBottom: 8 }}>💰</div>
                              <div style={{ fontWeight: 600 }}>Select at least one month above</div>
                            </td></tr>
                          ) : planSearch && revenueRows.length > 0 ? (
                            <tr><td colSpan={10} style={{ padding: 24 }}>
                              <div style={{ textAlign: "center", color: "#94a3b8", marginBottom: 16 }}>
                                <div style={{ fontSize: 28, marginBottom: 6 }}>📊</div>
                                <div style={{ fontWeight: 600, color: "#475569" }}>
                                  {revenueRows.length} customer{revenueRows.length !== 1 ? "s" : ""} matched &quot;{planSearch}&quot;, but no price change was detected in the selected months
                                </div>
                                <div style={{ fontSize: 12, marginTop: 2 }}>Their invoiced amount has been the same every cycle — here&apos;s what they&apos;ve actually been billed:</div>
                              </div>
                              {revenueRows.map(r => (
                                <div key={r.key} style={{ background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 8, padding: "10px 14px", marginBottom: 8 }}>
                                  <div style={{ fontWeight: 600, fontSize: 13, color: "#0f172a", marginBottom: 4 }}>{r.domain || r.customer_name}</div>
                                  <div style={{ display: "flex", gap: 14, flexWrap: "wrap" }}>
                                    {r.monthCols.map(c => (
                                      <span key={c.ym} style={{ fontSize: 12, color: "#475569" }}>
                                        {planMonthLabel(c.ym)}: <b>{c.amount > 0 ? `${c.currency} ${c.amount.toLocaleString("en-US", { maximumFractionDigits: 0 })}` : "—"}</b>
                                      </span>
                                    ))}
                                  </div>
                                </div>
                              ))}
                            </td></tr>
                          ) : (
                            <tr><td colSpan={10} style={{ textAlign: "center", padding: 48, color: "#94a3b8" }}>
                              <div style={{ fontSize: 32, marginBottom: 8 }}>💰</div>
                              <div style={{ fontWeight: 600 }}>No changes detected in the selected months</div>
                            </td></tr>
                          )
                        ) : revenueEvents.map((e, i) => {
                          const rowBg = i % 2 === 0 ? "#fff" : "#fafbff";
                          const chipStyle = (t: string): React.CSSProperties =>
                            t === "Upgrade"   ? { color: "#065f46", background: "#d1fae5", border: "1px solid #6ee7b7" } :
                            t === "Downgrade" ? { color: "#7f1d1d", background: "#fee2e2", border: "1px solid #fca5a5" } :
                            t === "Currency Switch" ? { color: "#92400e", background: "#fef3c7", border: "1px solid #fcd34d" } :
                            t === "New/Reactivated"  ? { color: "#075985", background: "#e0f2fe", border: "1px solid #7dd3fc" } :
                            t === "Churned" ? { color: "#7f1d1d", background: "#fee2e2", border: "1px solid #fca5a5" } :
                            { color: "#374151", background: "#f3f4f6", border: "1px solid #d1d5db" };
                          const showInvoices = (e.change_type === "Upgrade" || e.change_type === "Downgrade") && e.invoices.length > 0;
                          return (
                            <tr key={e.key} style={{ background: rowBg }}>
                              <td style={S.td}>
                                <div style={{ fontWeight: 600, fontSize: 13, color: "#0f172a" }}>{e.domain || "—"}</div>
                                <div style={{ fontSize: 13, color: "#94a3b8" }}>{e.customer_name}</div>
                              </td>
                              <td style={S.td}><span style={acctStyle(e.account)}>{e.account}</span></td>
                              <td style={S.td}>{e.business || <span style={{ color: "#cbd5e1" }}>—</span>}</td>
                              <td style={S.td}><span style={{ fontSize: 12, color: "#475569" }}>{e.cs_email?.split("@")[0] || "—"}</span></td>
                              <td style={{ ...S.td, fontWeight: 700, color: "#475569" }}>{e.currency || "—"}</td>
                              <td style={{ ...S.td, fontSize: 12, color: "#475569" }}>{planMonthLabel(e.month)}</td>
                              <td style={S.td}>
                                <span style={{ borderRadius: 20, padding: "3px 10px", fontSize: 13, fontWeight: 700, display: "inline-block", whiteSpace: "nowrap", ...chipStyle(e.change_type) }}>
                                  {e.change_type === "Upgrade" ? "⬆ " : e.change_type === "Downgrade" ? "⬇ " : ""}{e.change_type}
                                </span>
                              </td>
                              <td style={{ ...S.td, fontSize: 13, color: e.prev_rate > 0 ? "#0f172a" : "#cbd5e1" }}>
                                {e.prev_rate > 0 ? e.prev_rate.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : "—"}
                              </td>
                              <td style={{ ...S.td, fontSize: 13, fontWeight: 600, color: e.new_rate > 0 ? "#0f172a" : "#cbd5e1" }}>
                                {e.new_rate > 0 ? e.new_rate.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : "—"}
                              </td>
                              <td style={{ ...S.td, fontSize: 13, color: "#475569" }}>
                                {showInvoices ? e.invoices.map(iv => `${iv.invoice_number}${iv.status === "paid" ? "✓" : "○"}`).join(", ") : <span style={{ color: "#cbd5e1" }}>—</span>}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                  <div style={{ textAlign: "center", padding: "12px 0", color: "#94a3b8", fontSize: 12 }}>
                    Revenue booked to the invoice&apos;s period start month · ex-GST/Credit-Note for India · one row per detected change — a customer with 2 upsells shows 2 rows
                  </div>

                  {revenueUpsellByCustomer.length > 0 && (
                    <div style={{ marginTop: 8 }}>
                      <div style={S.sectionLabel}>Total Upsell by Customer</div>
                      <div style={S.tableWrap}>
                        <table style={S.table}>
                          <thead>
                            <tr>
                              {["Domain","Account","Business","CS Owner","Currency","Total Upsell","# Upsells"].map(label => (
                                <th key={label} style={{ ...S.th, color: "#475569" }}>{label}</th>
                              ))}
                            </tr>
                          </thead>
                          <tbody>
                            {revenueUpsellByCustomer.map((u, i) => (
                              <tr key={u.key} style={{ background: i % 2 === 0 ? "#fff" : "#fafbff" }}>
                                <td style={S.td}>
                                  <div style={{ fontWeight: 600, fontSize: 13, color: "#0f172a" }}>{u.domain || "—"}</div>
                                  <div style={{ fontSize: 13, color: "#94a3b8" }}>{u.customer_name}</div>
                                </td>
                                <td style={S.td}><span style={acctStyle(u.account)}>{u.account}</span></td>
                                <td style={S.td}>{u.business || <span style={{ color: "#cbd5e1" }}>—</span>}</td>
                                <td style={S.td}><span style={{ fontSize: 12, color: "#475569" }}>{u.cs_email?.split("@")[0] || "—"}</span></td>
                                <td style={{ ...S.td, fontWeight: 700, color: "#475569" }}>{u.currency || "—"}</td>
                                <td style={{ ...S.td, fontWeight: 700, color: "#16a34a" }}>{u.total.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
                                <td style={S.td}>{u.count}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                </>
              )}
            </>
          )}
        </div>
      )}

      {/* ── All other tabs ── */}
      {activeTab !== "ledger" && activeTab !== "planChanges" && activeTab !== "invoiceDump" && activeTab !== "creditNotes" && activeTab !== "trackers" && (
        <>
          {/* ── AGING BREAKDOWN STRIP ── */}
          <div style={{ background: "#1e293b", borderRadius: 12, padding: "14px 20px", boxShadow: "0 2px 8px rgba(0,0,0,0.12)", marginBottom: 14, display: "flex", alignItems: "center", gap: 16, flexWrap: "wrap" }}>
            <div style={{ fontSize: 10, fontWeight: 800, color: "#64748b", textTransform: "uppercase" as const, letterSpacing: 0.8, whiteSpace: "nowrap" }}>Aging Breakdown</div>
            <div style={{ flex: 1, height: 8, borderRadius: 6, overflow: "hidden", display: "flex", minWidth: 140 }}>
              {BUCKETS.map(b => agingTot[b] > 0 ? <div key={b} title={`${b}d: ${fmtUSD(agingTot[b])}`} style={{ flex: agingTot[b], background: agingColor(b), minWidth: 2 }} /> : null)}
            </div>
            {BUCKETS.filter(b => agingTot[b] > 0).map(b => (
              <div key={b} style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 1, padding: "4px 10px", borderRadius: 8, background: `${agingColor(b)}28`, border: `1px solid ${agingColor(b)}55` }}>
                <div style={{ fontSize: 12, fontWeight: 800, color: agingColor(b) }}>{fmtUSD(agingTot[b])}</div>
                <div style={{ fontSize: 10, color: "#94a3b8", whiteSpace: "nowrap" }}>{b}d · {displayRows.filter(r => bucketCount(r, b) > 0).length}c</div>
              </div>
            ))}
          </div>

          {/* ── AGING MODE TOGGLE ── */}
          <div style={{ marginBottom: 14, display: "flex", alignItems: "center", gap: 16, background: "#253347", padding: "10px 18px", borderRadius: 10, flexWrap: "wrap" }}>
            <AgingModeToggle />
          </div>

          {/* ── TAB QUICK FILTERS (Active / Inactive tabs) ── */}
          {(activeTab === "active" || activeTab === "inactive") && (
            <div style={{ marginBottom: 16, display: "flex", alignItems: "center", gap: 16, background: "#fff", padding: "14px 18px", borderRadius: 10, boxShadow: "0 1px 3px rgba(0,0,0,0.05)", flexWrap: "wrap" }}>
              <span style={{ fontSize: 12, fontWeight: 700, color: "#64748b", textTransform: "uppercase" as const, letterSpacing: 0.6 }}>Filter:</span>
              <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                <label style={{ fontSize: 12, color: "#475569", fontWeight: 600, whiteSpace: "nowrap" }}>Business Type</label>
                <select style={{ ...sel, width: 160 }} value={bizF} onChange={e => setBizF(e.target.value)}>
                  <option value="All">All</option>
                  {bizTypeOptions.map(t => <option key={t} value={t}>{t}</option>)}
                </select>
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                <label style={{ fontSize: 12, color: "#475569", fontWeight: 600, whiteSpace: "nowrap" }}>Payment Mode</label>
                <select style={{ ...sel, width: 150 }} value={pmF} onChange={e => setPmF(e.target.value)}>
                  <option value="All">All</option>
                  <option value="auto">🤖 Auto Pay</option>
                  <option value="manual">📧 Manual</option>
                </select>
              </div>
              {(bizF !== "All" || pmF !== "All") && (
                <button onClick={() => { setBizF("All"); setPmF("All"); }}
                  style={{ fontSize: 12, color: "#ef4444", background: "#fee2e2", border: "1px solid #fca5a5", borderRadius: 20, padding: "5px 14px", cursor: "pointer", fontWeight: 600 }}>✕ Clear</button>
              )}
            </div>
          )}

          {/* ── AUTO PAY / MANUAL SUMMARY CARD ── */}
          {(activeTab === "autopay" || activeTab === "manual") && (() => {
            const failed  = displayRows.filter(r => r.total > 0);
            const healthy = displayRows.filter(r => r.total === 0);
            const isAuto  = activeTab === "autopay";
            return (
              <div style={{ marginBottom: 16, background: "#fff", borderRadius: 12, padding: "20px 24px", boxShadow: "0 1px 4px rgba(0,0,0,0.06)", border: isAuto ? "1px solid #c4b5fd" : "1px solid #fde68a" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 16, flexWrap: "wrap", marginBottom: 16 }}>
                  <div style={{ fontSize: 15, fontWeight: 800, color: "#0f172a" }}>
                    {isAuto ? "🤖 Auto Pay" : "📧 Manual Pay"} — {displayRows.length} customers
                  </div>
                  <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <div style={{ display: "flex", width: 140, height: 10, borderRadius: 5, overflow: "hidden", gap: 1 }}>
                      <div style={{ flex: autoPayStats.autoPay, background: "#6366f1", minWidth: 4 }} />
                      <div style={{ flex: autoPayStats.manual,  background: "#f59e0b", minWidth: 4 }} />
                    </div>
                    <span style={{ fontSize: 12, color: "#6366f1", fontWeight: 700 }}>{autoPayStats.autoPayPct}% auto pay</span>
                    <span style={{ fontSize: 12, color: "#64748b" }}>({autoPayStats.autoPay} of {autoPayStats.total} total customers)</span>
                  </div>
                  <div style={{ display: "flex", alignItems: "center", gap: 6, marginLeft: "auto" }}>
                    <label style={{ fontSize: 12, color: "#475569", fontWeight: 600 }}>Business</label>
                    <select style={{ ...sel, width: 150 }} value={bizF} onChange={e => setBizF(e.target.value)}>
                      <option value="All">All types</option>
                      {bizTypeOptions.map(t => <option key={t} value={t}>{t}</option>)}
                    </select>
                  </div>
                </div>
                <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginBottom: 16 }}>
                  <div style={{ flex: 1, minWidth: 180, background: "#f0fdf4", borderRadius: 10, padding: "14px 18px", border: "1px solid #bbf7d0" }}>
                    <div style={{ fontSize: 13, fontWeight: 700, color: "#166534", textTransform: "uppercase" as const, letterSpacing: 0.5, marginBottom: 4 }}>
                      {isAuto ? "✓ Auto Pay Working" : "📧 Manual — Up to date"}
                    </div>
                    <div style={{ fontSize: 26, fontWeight: 800, color: "#15803d" }}>{healthy.length}</div>
                    <div style={{ fontSize: 12, color: "#166534" }}>customers · $0 outstanding</div>
                  </div>
                  {failed.length > 0 && (
                    <div
                      onClick={() => setPmTabExpanded(v => !v)}
                      style={{ flex: 1, minWidth: 180, background: "#fef2f2", borderRadius: 10, padding: "14px 18px", border: "1px solid #fecaca", cursor: "pointer" }}>
                      <div style={{ fontSize: 13, fontWeight: 700, color: "#991b1b", textTransform: "uppercase" as const, letterSpacing: 0.5, marginBottom: 4 }}>
                        {isAuto ? "⚠ Auto Pay Paused / Failed" : "⚠ Outstanding Invoices"}
                      </div>
                      <div style={{ fontSize: 26, fontWeight: 800, color: "#dc2626" }}>{failed.length}</div>
                      <div style={{ fontSize: 12, color: "#991b1b" }}>
                        customers · {fmtUSD(grandTotal)} outstanding
                      </div>
                      <div style={{ fontSize: 13, color: "#6366f1", marginTop: 6, fontWeight: 600 }}>
                        {pmTabExpanded ? "▲ Collapse list" : "▼ Click to see customer list"}
                      </div>
                    </div>
                  )}
                </div>
              </div>
            );
          })()}

          {/* Business type breakdown now lives in the KPI header strip above */}

          {/* ── SEARCH + FILTER BAR + TABLE ── */}
          {(activeTab !== "autopay" && activeTab !== "manual") || pmTabExpanded ? <>

          <div style={{ marginBottom: 14, display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", background: "#fff", padding: "14px 18px", borderRadius: 12, boxShadow: "0 1px 4px rgba(0,0,0,0.06)", border: "1px solid #e2e8f0" }}>
            <input style={S.searchInput} placeholder="🔍  Search customer, domain, email..." value={search} onChange={e => setSearch(e.target.value)} />
            <span style={{ color: "#64748b", fontSize: 13, fontWeight: 500 }}>{displayRows.length} customers · {fmtUSD(grandTotal)}</span>
            {aggregateDSO > 0 && (
              <span style={{ background: dsoBg(aggregateDSO), color: dsoColor(aggregateDSO), fontSize: 12, fontWeight: 700, padding: "3px 10px", borderRadius: 20, border: `1px solid ${dsoColor(aggregateDSO)}44` }}>
                DSO {aggregateDSO}d
              </span>
            )}
            {hasActiveFilters && (
              <button onClick={resetFilters} style={{ fontSize: 12, color: "#ef4444", background: "#fee2e2", border: "1px solid #fca5a5", borderRadius: 20, padding: "4px 12px", cursor: "pointer", fontWeight: 600 }}>
                ✕ Clear filters
              </button>
            )}
            <div style={{ marginLeft: "auto", display: "flex", gap: 6 }}>
              <button onClick={downloadARCSV} style={{ fontSize: 12, background: "#f0fdf4", color: "#16a34a", border: "1px solid #86efac", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
                ⬇ CSV (filtered)
              </button>
              <button onClick={downloadDSOCSV} style={{ fontSize: 12, background: "#eff6ff", color: "#2563eb", border: "1px solid #93c5fd", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
                ⬇ CSV (all DSO)
              </button>
            </div>
          </div>

          {/* ── TABLE ── */}
          <div style={S.tableWrap}>
            <table style={S.table}>
              <thead>
                <tr>
                  <Th label="Domain"       col="domain" sticky />
                  <Th label="Account"      col="account" />
                  <Th label="Status"       col="customer_status" />
                  <Th label="Business"     col="business" />
                  <Th label="CS Owner"     col="cs_email" />
                  <Th label="Payment"      col="collection_method" />
                  <Th label={agingMode === "invoice_date" ? "0–30d (inv)" : "0–30d"}   col="b0_30"    color="#10b981" />
                  <Th label={agingMode === "invoice_date" ? "31–60d (inv)" : "31–60d"}  col="b31_60"   color="#f59e0b" />
                  <Th label={agingMode === "invoice_date" ? "61–90d (inv)" : "61–90d"}  col="b61_90"   color="#f97316" />
                  <Th label={agingMode === "invoice_date" ? "90–180d (inv)" : "90–180d"} col="b90_180"  color="#ef4444" />
                  <Th label={agingMode === "invoice_date" ? "180+d (inv)" : "180+d"}   col="b180plus" color="#7c3aed" />
                  <Th label="Total (USD)"  col="total"    color="#4f46e5" />
                  <Th label="DSO"          col="dso_days" color="#6366f1" />
                </tr>
                <tr style={{ background: "#f8fafc" }}>
                  <FTh sticky><input style={{ ...sel, padding: "4px 8px" }} placeholder="Domain..." value={search} onChange={e => setSearch(e.target.value)} /></FTh>
                  <FTh><select style={sel} value={acctF} onChange={e => setAcctF(e.target.value)}><option value="All">All</option><option value="India">India</option><option value="US">US</option></select></FTh>
                  <FTh>
                    <select style={sel} value={statF} onChange={e => setStatF(e.target.value)}>
                      <option value="All">All</option>
                      {statusOptions.map(s => <option key={s} value={s}>{s}</option>)}
                    </select>
                  </FTh>
                  <FTh>
                    <select style={sel} value={bizF} onChange={e => setBizF(e.target.value)}>
                      <option value="All">All</option>
                      {bizTypeOptions.map(t => <option key={t} value={t}>{t}</option>)}
                    </select>
                  </FTh>
                  <FTh>
                    <select style={sel} value={csF} onChange={e => setCsF(e.target.value)}>
                      <option value="All">All</option>
                      {csEmailOptions.map(e => <option key={e} value={e}>{e}</option>)}
                    </select>
                  </FTh>
                  <FTh>
                    <select style={sel} value={pmF} onChange={e => setPmF(e.target.value)}>
                      <option value="All">All</option>
                      <option value="auto">🤖 Auto</option>
                      <option value="manual">📧 Manual</option>
                    </select>
                  </FTh>
                  <FTh><select style={sel} value={b0_30F}    onChange={e => setB0_30F(e.target.value)}   ><option value="All">All</option><option value="Has balance">Has balance</option></select></FTh>
                  <FTh><select style={sel} value={b31_60F}   onChange={e => setB31_60F(e.target.value)}  ><option value="All">All</option><option value="Has balance">Has balance</option></select></FTh>
                  <FTh><select style={sel} value={b61_90F}   onChange={e => setB61_90F(e.target.value)}  ><option value="All">All</option><option value="Has balance">Has balance</option></select></FTh>
                  <FTh><select style={sel} value={b90_180F}  onChange={e => setB90_180F(e.target.value)} ><option value="All">All</option><option value="Has balance">Has balance</option></select></FTh>
                  <FTh><select style={sel} value={b180plusF} onChange={e => setB180plusF(e.target.value)}><option value="All">All</option><option value="Has balance">Has balance</option></select></FTh>
                  <FTh>
                    <select style={sel} value={totalF} onChange={e => setTotalF(e.target.value)}>
                      <option value="All">All</option>
                      <option value="<$1k">&lt;$1k</option>
                      <option value="$1k–5k">$1k–$5k</option>
                      <option value="$5k–20k">$5k–$20k</option>
                      <option value=">$20k">&gt;$20k</option>
                    </select>
                  </FTh>
                  <FTh>
                    <select style={sel} value={dsoF} onChange={e => setDsoF(e.target.value)}>
                      <option value="All">All</option>
                      <option value="<30d">&lt;30d</option>
                      <option value=">30d">&gt;30d</option>
                      <option value="0–30d">0–30d</option>
                      <option value="31–60d">31–60d</option>
                      <option value="61–90d">61–90d</option>
                      <option value=">90d">&gt;90d</option>
                    </select>
                  </FTh>
                </tr>
              </thead>
              <tbody>
                {displayRows.filter(r => r.total > 0 || activeTab === "all" || activeTab === "active" || activeTab === "inactive").length === 0
                  ? <tr><td colSpan={13} style={{ textAlign: "center", padding: 48, color: "#94a3b8" }}>
                      <div style={{ fontSize: 32, marginBottom: 8 }}>🔍</div>
                      <div style={{ fontWeight: 600, marginBottom: 4 }}>No customers match your filters</div>
                      <button onClick={resetFilters} style={{ color: "#6366f1", background: "none", border: "none", cursor: "pointer", textDecoration: "underline", fontSize: 13 }}>Clear all filters</button>
                    </td></tr>
                  : paginatedRows
                      .filter(r => (activeTab === "autopay" || activeTab === "manual") ? r.total > 0 : true)
                      .map((r, i) => {
                      const isExp = expanded.has(r.key);
                      const invs  = (invoicesByKey.get(r.key) ?? []).sort((a, b) => b.days_overdue - a.days_overdue);
                      const [bizFg, bizBg, bizBorder] = r.business ? bizColor(r.business) : ["#6b7280", "#f3f4f6", "#e5e7eb"];
                      const rowBg = i % 2 === 0 ? "#fff" : "#fafbff";
                      return (
                        <>
                          <tr key={r.key}
                            style={{ background: rowBg, transition: "background 0.15s" }}
                            onMouseEnter={e => (e.currentTarget.style.background = "#f0f4ff")}
                            onMouseLeave={e => (e.currentTarget.style.background = rowBg)}>
                            <td style={{ ...S.td, position: "sticky", left: 0, zIndex: 2, background: "inherit", boxShadow: "2px 0 4px rgba(0,0,0,0.06)" }}>
                              <div style={{ fontWeight: 600, fontSize: 13, color: "#0f172a" }}>{r.domain || "--"}</div>
                              <div style={{ fontSize: 13, color: "#94a3b8", marginTop: 1 }}>{r.customer_name}</div>
                            </td>
                            <td style={S.td}><span style={acctStyle(r.account)}>{r.account}</span></td>
                            <td style={S.td}>{r.customer_status ? <span style={statusStyle(r.customer_status)}>{r.customer_status}</span> : <span style={{ color: "#cbd5e1", fontSize: 12 }}>--</span>}</td>
                            <td style={S.td}>{r.business ? <span style={{ background: bizBg, color: bizFg, border: `1px solid ${bizBorder}`, borderRadius: 20, padding: "3px 10px", fontSize: 12, fontWeight: 700 }}>{r.business}</span> : <span style={{ color: "#cbd5e1", fontSize: 12 }}>--</span>}</td>
                            <td style={S.td}><span style={{ fontSize: 12, color: "#475569" }}>{r.cs_email?.split("@")[0] || "--"}</span></td>
                            <td style={S.td}>
                              {r.collection_method === "charge_automatically" && r.total > 0
                                ? (() => {
                                    const failInv = invs.find((i: InvoiceRowWithUsd) => i.failure_code);
                                    const topReason = failInv?.decline_code || failInv?.failure_code;
                                    return <div>
                                      <span style={{ background: "#fef2f2", color: "#991b1b", borderRadius: 6, padding: "3px 10px", fontSize: 12, fontWeight: 600, border: "1px solid #fecaca", whiteSpace: "nowrap" }}>⚠ Paused/Failed</span>
                                      {topReason && <div title={failInv?.failure_message ?? undefined} style={{ fontSize: 10, color: "#991b1b", marginTop: 3, cursor: "help" }}>{topReason.replace(/_/g, " ")}</div>}
                                    </div>;
                                  })()
                                : r.collection_method === "charge_automatically"
                                  ? <span style={{ background: "#f0f9ff", color: "#0369a1", borderRadius: 6, padding: "3px 10px", fontSize: 12, fontWeight: 600, border: "1px solid #bae6fd", whiteSpace: "nowrap" }}>Auto</span>
                                  : <span style={{ background: "#f8fafc", color: "#475569", borderRadius: 6, padding: "3px 10px", fontSize: 12, fontWeight: 600, border: "1px solid #cbd5e1", whiteSpace: "nowrap" }}>Manual</span>}
                            </td>
                            <td style={{ ...S.td, color: "#334155", fontWeight: 700 }}>{r.b0_30   > 0 ? fmtUSD(r.b0_30)   : <span style={{ color: "#e2e8f0" }}>—</span>}</td>
                            <td style={{ ...S.td, color: "#b45309", fontWeight: 700 }}>{r.b31_60  > 0 ? fmtUSD(r.b31_60)  : <span style={{ color: "#e2e8f0" }}>—</span>}</td>
                            <td style={{ ...S.td, color: "#c2410c", fontWeight: 700 }}>{r.b61_90  > 0 ? fmtUSD(r.b61_90)  : <span style={{ color: "#e2e8f0" }}>—</span>}</td>
                            <td style={{ ...S.td, color: "#b91c1c", fontWeight: 700 }}>{r.b90_180 > 0 ? fmtUSD(r.b90_180) : <span style={{ color: "#e2e8f0" }}>—</span>}</td>
                            <td style={{ ...S.td, color: "#7f1d1d", fontWeight: 700 }}>{r.b180plus > 0 ? fmtUSD(r.b180plus) : <span style={{ color: "#e2e8f0" }}>—</span>}</td>
                            <td style={{ ...S.td, fontWeight: 800, color: "#1e293b", cursor: "pointer", userSelect: "none" }} onClick={() => toggleExpand(r.key)}>
                              <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                                {fmtUSD(r.total)}
                                <span style={{ fontSize: 10, background: "#ede9fe", color: "#6366f1", borderRadius: 10, padding: "1px 6px", fontWeight: 700 }}>{isExp ? "▲" : "▼"} {r.invoice_count}</span>
                              </div>
                            </td>
                            <td style={S.td}>
                              <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-start", gap: 4 }}>
                                {r.dso_days > 0
                                  ? <span style={{ background: dsoBg(r.dso_days), color: dsoColor(r.dso_days), borderRadius: 20, padding: "3px 10px", fontSize: 12, fontWeight: 700, border: `1px solid ${dsoColor(r.dso_days)}44`, whiteSpace: "nowrap" }}>{r.dso_days}d</span>
                                  : <span style={{ color: "#cbd5e1", fontSize: 12 }}>--</span>}
                                <button
                                  onClick={e => { e.stopPropagation(); toggleColLog(r.key); }}
                                  style={{ fontSize: 10, background: colLogOpen.has(r.key) ? "rgba(99,102,241,0.14)" : "transparent", color: "#6366f1", border: "1px solid #c7d2fe", borderRadius: 6, padding: "2px 7px", cursor: "pointer", fontWeight: 700, whiteSpace: "nowrap" as const }}>
                                  {colLogOpen.has(r.key) ? "📋 Close" : "📋 Log"}
                                </button>
                              </div>
                            </td>
                          </tr>
                          {isExp && invs.map(inv => (
                            <tr key={inv.id} style={{ background: "#f5f3ff", borderLeft: "3px solid #818cf8" }}>
                              <td style={{ ...S.td, paddingLeft: 20, fontSize: 12 }} colSpan={2}>
                                <span style={{ fontFamily: "monospace", color: "#6366f1", fontWeight: 700 }}>{inv.invoice_number}</span>
                                {inv.description && <div style={{ fontSize: 13, color: "#94a3b8", marginTop: 2 }}>{inv.description.slice(0, 60)}</div>}
                              </td>
                              <td style={{ ...S.td, fontSize: 12 }}>
                                <div style={{ color: "#475569" }}>
                                  <span style={{ fontSize: 10, color: "#94a3b8" }}>Inv: </span>{inv.invoice_date}
                                </div>
                                <div style={{ color: "#475569", marginTop: 2 }}>
                                  <span style={{ fontSize: 10, color: "#94a3b8" }}>Due: </span>
                                  {inv.due_date ?? <span style={{ color: "#cbd5e1" }}>—</span>}
                                </div>
                              </td>
                              <td style={{ ...S.td, fontSize: 12, color: inv.days_overdue > 0 ? "#ef4444" : "#10b981", fontWeight: 700 }}>
                                {inv.days_overdue > 0 ? `${inv.days_overdue}d overdue` : "Not due"}
                              </td>
                              <td style={S.td}>
                                <span style={{ background: agingColor(inv.aging_bucket) + "22", color: agingColor(inv.aging_bucket), border: `1px solid ${agingColor(inv.aging_bucket)}55`, borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>
                                  {agingMode === "invoice_date" ? inv.aging_bucket_from_invoice : inv.aging_bucket}
                                </span>
                              </td>
                              <td style={{ ...S.td, fontWeight: 700, fontSize: 13, color: "#4338ca" }} colSpan={8}>
                                {fmtUSD(inv.amount_usd)}
                                {inv.currency !== "USD" && <span style={{ fontSize: 13, color: "#94a3b8", marginLeft: 6 }}>{inv.currency} {inv.amount_due.toLocaleString()}</span>}
                                {inv.failure_code && <span title={inv.failure_message ?? undefined} style={{ marginLeft: 10, background: "#fee2e2", color: "#dc2626", borderRadius: 10, padding: "2px 8px", fontSize: 10, fontWeight: 700, border: "1px solid #fca5a5", cursor: "help" }}>⚠ {(inv.decline_code || inv.failure_code).replace(/_/g, " ")}</span>}
                                {inv.invoice_pdf && <a href={inv.invoice_pdf} target="_blank" rel="noreferrer" download style={{ marginLeft: 12, color: "#6366f1", fontSize: 12, fontWeight: 600 }}>⬇ Download PDF</a>}
                              </td>
                            </tr>
                          ))}
                          {colLogOpen.has(r.key) && (
                            <tr style={{ background: "#f5f3ff" }}>
                              <td colSpan={13} style={{ padding: "16px 20px 20px", borderLeft: "3px solid #6366f1", borderBottom: "2px solid #c7d2fe" }}>
                                <CollectionLog custKey={r.key} domain={r.domain || r.customer_name} />
                              </td>
                            </tr>
                          )}
                        </>
                      );
                    })}
              </tbody>
              {displayRows.length > 0 && (
                <tfoot>
                  <tr style={{ background: "#f8fafc", fontWeight: 800 }}>
                    <td style={{ ...S.td, fontWeight: 800, color: "#0f172a" }} colSpan={5}>
                      Subtotal — {displayRows.length} customers
                      {aggregateDSO > 0 && (
                        <span style={{ marginLeft: 10, background: dsoBg(aggregateDSO), color: dsoColor(aggregateDSO), borderRadius: 20, padding: "2px 10px", fontSize: 12, fontWeight: 700, border: `1px solid ${dsoColor(aggregateDSO)}44` }}>
                          DSO {aggregateDSO}d
                        </span>
                      )}
                    </td>
                    <td style={{ ...S.td }} />
                    <td style={{ ...S.td, color: "#10b981", fontWeight: 800 }}>{fmtUSD(agingTot["0-30"])}</td>
                    <td style={{ ...S.td, color: "#f59e0b", fontWeight: 800 }}>{fmtUSD(agingTot["31-60"])}</td>
                    <td style={{ ...S.td, color: "#f97316", fontWeight: 800 }}>{fmtUSD(agingTot["61-90"])}</td>
                    <td style={{ ...S.td, color: "#ef4444", fontWeight: 800 }}>{fmtUSD(agingTot["90-180"])}</td>
                    <td style={{ ...S.td, color: "#7c3aed", fontWeight: 800 }}>{fmtUSD(agingTot["180+"])}</td>
                    <td style={{ ...S.td, color: "#4338ca", fontWeight: 800, fontSize: 16 }}>{fmtUSD(grandTotal)}</td>
                    <td style={S.td} />
                  </tr>
                </tfoot>
              )}
            </table>
          </div>

          <div style={{ textAlign: "center", padding: "16px 0", color: "#94a3b8", fontSize: 12 }}>
            Click ⟳ for live data · Click Total to expand invoices · DSO = Total Outstanding (ex-tax) ÷ (Last Invoice ex-tax ÷ 30)
            {agingMode === "invoice_date" && <span style={{ marginLeft: 8, color: "#6366f1", fontWeight: 600 }}> · Aging from invoice date</span>}
            {agingMode === "due_date"     && <span style={{ marginLeft: 8, color: "#64748b" }}> · Aging from due date (autopay uses invoice date when no due date)</span>}
          </div>

          </> : null}
        </>
      )}

      {/* ── INVOICE DUMP TAB ── */}
      {activeTab === "invoiceDump" && (
        <div>
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 16, flexWrap: "wrap" }}>
            <div style={{ fontSize: 13, color: "#64748b", fontWeight: 600 }}>
              All invoices from Stripe (India + US entities)
            </div>
            <select
              value={invDumpMonth}
              onChange={e => setInvDumpMonth(e.target.value)}
              style={{ border: "1px solid #e2e8f0", borderRadius: 8, padding: "7px 12px", fontSize: 13, background: "#fff" }}>
              <option value="">All months</option>
              {Array.from(new Set((invDump ?? []).map(r => r.billedMonth))).sort().reverse().map(m => (
                <option key={m} value={m}>{m}</option>
              ))}
            </select>
            <button onClick={() => loadInvDump()} disabled={invDumpLoading}
              style={{ fontSize: 12, background: "rgba(99,102,241,0.08)", color: "#6366f1", border: "1px solid #c7d2fe", borderRadius: 8, padding: "6px 14px", fontWeight: 700, cursor: "pointer" }}>
              {invDumpLoading ? "⟳ Loading..." : "⟳ Refresh"}
            </button>
            {invDump && (
              <button onClick={() => {
                const rows = invDump.filter(r => !invDumpMonth || r.billedMonth === invDumpMonth);
                downloadCSV(rows,
                  ["Sr No","Entity","Invoice Number","Billed Month","Month Attributed","Revenue Type","SEO/Non-SEO","Item/Product Name","Amount Due","Currency","Customer ID","Invoice Status","Invoice ID","Customer Name","Customer Email","Billed Date"],
                  ["srNo","entity","number","billedMonth","monthAttributed","revenueType","seoNonSeo","itemName","amountDue","currency","stripeCustomerId","invoiceStatus","invoiceId","customerName","customerEmail","billedDate"],
                  `invoice-dump${invDumpMonth ? "-" + invDumpMonth : ""}.csv`
                );
              }} style={{ fontSize: 12, background: "#f0fdf4", color: "#16a34a", border: "1px solid #86efac", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
                ⬇ CSV
              </button>
            )}
            {invDump && (
              <div style={{ marginLeft: "auto", fontSize: 13, color: "#94a3b8" }}>
                {invDump.filter(r => !invDumpMonth || r.billedMonth === invDumpMonth).length} rows
              </div>
            )}
          </div>

          {invDumpLoading && !invDump && (
            <div style={{ textAlign: "center", padding: 60, color: "#94a3b8" }}>⟳ Loading invoice dump…</div>
          )}
          {invDump && (() => {
            const rows = invDump.filter(r => !invDumpMonth || r.billedMonth === invDumpMonth);
            return (
              <div style={S.tableWrap}>
                <table style={S.table}>
                  <thead>
                    <tr>
                      {["#","Entity","Invoice No.","Billed Month","Month Attributed","Rev Type","SEO","Item / Product","Amount Due","Currency","Customer ID","Status","Invoice ID","Customer Name","Customer Email","Billed Date"].map(h => (
                        <th key={h} style={S.th}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {rows.map(r => (
                      <tr key={r.invoiceId} style={{ background: "#fff" }}>
                        <td style={{ ...S.td, color: "#94a3b8", fontSize: 12 }}>{r.srNo}</td>
                        <td style={S.td}><span style={{ background: r.entity === "India" ? "#eff6ff" : "#f0fdf4", color: r.entity === "India" ? "#2563eb" : "#16a34a", borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>{r.entity}</span></td>
                        <td style={{ ...S.td, fontFamily: "monospace", fontSize: 12 }}>{r.number}</td>
                        <td style={S.td}>{r.billedMonth}</td>
                        <td style={S.td}>{r.monthAttributed}</td>
                        <td style={S.td}><span style={{ background: r.revenueType === "YES" ? "#f0fdf4" : "#f8fafc", color: r.revenueType === "YES" ? "#16a34a" : "#64748b", borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>{r.revenueType}</span></td>
                        <td style={S.td}><span style={{ background: r.seoNonSeo === "SEO" ? "#fefce8" : "#f8fafc", color: r.seoNonSeo === "SEO" ? "#ca8a04" : "#64748b", borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>{r.seoNonSeo}</span></td>
                        <td style={{ ...S.td, fontSize: 12, maxWidth: 220, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={r.itemName}>{r.itemName}</td>
                        <td style={{ ...S.td, fontWeight: 700, textAlign: "right" }}>{r.amountDue.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
                        <td style={S.td}>{r.currency}</td>
                        <td style={{ ...S.td, fontFamily: "monospace", fontSize: 11 }}>{r.stripeCustomerId}</td>
                        <td style={S.td}><span style={{ background: r.invoiceStatus === "paid" ? "#f0fdf4" : "#fef3c7", color: r.invoiceStatus === "paid" ? "#16a34a" : "#b45309", borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>{r.invoiceStatus}</span></td>
                        <td style={{ ...S.td, fontFamily: "monospace", fontSize: 11 }}>{r.invoiceId}</td>
                        <td style={S.td}>{r.customerName}</td>
                        <td style={{ ...S.td, fontSize: 12, color: "#64748b" }}>{r.customerEmail}</td>
                        <td style={{ ...S.td, fontSize: 12 }}>{r.billedDate}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            );
          })()}
        </div>
      )}

      {/* ── CREDIT NOTES TAB ── */}
      {activeTab === "creditNotes" && (
        <div>
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 16, flexWrap: "wrap" }}>
            <div style={{ fontSize: 13, color: "#64748b", fontWeight: 600 }}>
              All credit notes from Stripe (India + US entities)
            </div>
            <select
              value={cnMonth}
              onChange={e => setCnMonth(e.target.value)}
              style={{ border: "1px solid #e2e8f0", borderRadius: 8, padding: "7px 12px", fontSize: 13, background: "#fff" }}>
              <option value="">All months</option>
              {Array.from(new Set((cnDump ?? []).map(r => r.effectiveMonth))).sort().reverse().map(m => (
                <option key={m} value={m}>{m}</option>
              ))}
            </select>
            <button onClick={() => loadCnDump()} disabled={cnLoading}
              style={{ fontSize: 12, background: "rgba(99,102,241,0.08)", color: "#6366f1", border: "1px solid #c7d2fe", borderRadius: 8, padding: "6px 14px", fontWeight: 700, cursor: "pointer" }}>
              {cnLoading ? "⟳ Loading..." : "⟳ Refresh"}
            </button>
            {cnDump && (
              <button onClick={() => {
                const rows = cnDump.filter(r => !cnMonth || r.effectiveMonth === cnMonth);
                downloadCSV(rows,
                  ["Sr No","Credit Note No.","Customer ID","Type","Item/Product Name","Amount","Status","Currency","Invoice ID","Created Date","Effective Date","Effective Month","Effective Month Label","Invoice Number","Entity","Customer Email","Revenue Type","SEO/Non-SEO","Invoice Amount","Attributed Month","Customer Name","Memo"],
                  ["srNo","creditNoteNumber","stripeCustomerId","type","itemName","amount","cnStatus","currency","invoiceId","createdDate","effectiveDate","effectiveMonth","effectiveMonthLabel","invoiceNumber","entity","customerEmail","revenueType","seoNonSeo","invoiceAmount","attributedMonth","customerName","memo"],
                  `credit-notes${cnMonth ? "-" + cnMonth : ""}.csv`
                );
              }} style={{ fontSize: 12, background: "#f0fdf4", color: "#16a34a", border: "1px solid #86efac", borderRadius: 8, padding: "5px 12px", cursor: "pointer", fontWeight: 600 }}>
                ⬇ CSV
              </button>
            )}
            {cnDump && (
              <div style={{ marginLeft: "auto", fontSize: 13, color: "#94a3b8" }}>
                {cnDump.filter(r => !cnMonth || r.effectiveMonth === cnMonth).length} rows
              </div>
            )}
          </div>

          {cnLoading && !cnDump && (
            <div style={{ textAlign: "center", padding: 60, color: "#94a3b8" }}>⟳ Loading credit notes…</div>
          )}
          {cnDump && (() => {
            const rows = cnDump.filter(r => !cnMonth || r.effectiveMonth === cnMonth);
            return (
              <div style={S.tableWrap}>
                <table style={S.table}>
                  <thead>
                    <tr>
                      {["#","Credit Note No.","Customer ID","Type","Item / Product","Amount","Status","Currency","Invoice ID","Created Date","Effective Date","Eff. Month","Entity","Customer Email","Rev Type","SEO","Inv Amount","Attr Month","Customer Name","Memo"].map(h => (
                        <th key={h} style={S.th}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {rows.map(r => (
                      <tr key={r.creditNoteNumber} style={{ background: "#fff" }}>
                        <td style={{ ...S.td, color: "#94a3b8", fontSize: 12 }}>{r.srNo}</td>
                        <td style={{ ...S.td, fontFamily: "monospace", fontSize: 12 }}>{r.creditNoteNumber}</td>
                        <td style={{ ...S.td, fontFamily: "monospace", fontSize: 11 }}>{r.stripeCustomerId}</td>
                        <td style={S.td}><span style={{ background: r.type === "post_payment" ? "#fef3c7" : "#f0fdf4", color: r.type === "post_payment" ? "#b45309" : "#16a34a", borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>{r.type}</span></td>
                        <td style={{ ...S.td, fontSize: 12, maxWidth: 220, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={r.itemName}>{r.itemName}</td>
                        <td style={{ ...S.td, fontWeight: 700, textAlign: "right", color: "#ef4444" }}>{r.amount.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
                        <td style={S.td}><span style={{ background: r.cnStatus === "issued" ? "#f0fdf4" : "#fef2f2", color: r.cnStatus === "issued" ? "#16a34a" : "#ef4444", borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>{r.cnStatus}</span></td>
                        <td style={S.td}>{r.currency}</td>
                        <td style={{ ...S.td, fontFamily: "monospace", fontSize: 11 }}>{r.invoiceId}</td>
                        <td style={{ ...S.td, fontSize: 12 }}>{r.createdDate}</td>
                        <td style={{ ...S.td, fontSize: 12 }}>{r.effectiveDate}</td>
                        <td style={S.td}>{r.effectiveMonthLabel}</td>
                        <td style={S.td}><span style={{ background: r.entity === "India" ? "#eff6ff" : "#f0fdf4", color: r.entity === "India" ? "#2563eb" : "#16a34a", borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>{r.entity}</span></td>
                        <td style={{ ...S.td, fontSize: 12, color: "#64748b" }}>{r.customerEmail}</td>
                        <td style={S.td}><span style={{ background: r.revenueType === "YES" ? "#f0fdf4" : "#f8fafc", color: r.revenueType === "YES" ? "#16a34a" : "#64748b", borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>{r.revenueType}</span></td>
                        <td style={S.td}><span style={{ background: r.seoNonSeo === "SEO" ? "#fefce8" : "#f8fafc", color: r.seoNonSeo === "SEO" ? "#ca8a04" : "#64748b", borderRadius: 20, padding: "2px 8px", fontSize: 13, fontWeight: 700 }}>{r.seoNonSeo}</span></td>
                        <td style={{ ...S.td, textAlign: "right", fontSize: 12 }}>{r.invoiceAmount.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
                        <td style={S.td}>{r.attributedMonth}</td>
                        <td style={S.td}>{r.customerName}</td>
                        <td style={{ ...S.td, fontSize: 12, color: "#64748b", maxWidth: 200, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.memo}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            );
          })()}
        </div>
      )}
      {activeTab === "trackers" && (
        <div style={{padding:"4px 0 16px"}}>
          <div style={{display:"flex",gap:0,borderBottom:"1px solid #e2e8f0",marginBottom:20,flexWrap:"wrap"}}>
            {(["upsells","onboarding","active3plus","new","churned","unmapped","consolidated"] as const).map((t) => (
              <button
                key={t}
                onClick={() => setTrackerSubTab(t)}
                style={{padding:"9px 18px",borderRadius:0,border:"none",borderBottom:trackerSubTab===t?"2px solid #334155":"2px solid transparent",marginBottom:-1,cursor:"pointer",fontWeight:trackerSubTab===t?600:400,background:"transparent",color:trackerSubTab===t?"#1e293b":"#64748b",fontSize:13}}
              >
                {t==="upsells" ? "🔼 Upsells Pending" : t==="onboarding" ? "🚪 Onboarding Drop-offs" : t==="active3plus" ? "✅ Active 3+ Invoices" : t==="new" ? "🌱 New (<3 paid)" : t==="churned" ? "❌ Inactive – Churned" : t==="unmapped" ? "❓ Not in Onboarding Tracker" : "📊 Consolidated"}
              </button>
            ))}
          </div>
          {trackerLoading ? (
            <div style={{padding:32,textAlign:"center",color:"#888"}}>Loading…</div>
          ) : trackerData.headers.length === 0 ? (
            <div style={{padding:32,textAlign:"center",color:"#888"}}>No data found.</div>
          ) : (()=>{
const AR=[trackerData.headers];
const pA=(v:any)=>{if(!v&&v!==0)return 0;const n=parseFloat(v.toString().replace(/[$,]/g,''));return isNaN(n)?0:n;};
const DR=AR.filter(r=>{const f=(r[0]??'').toString().trim();return!f.startsWith('►')&&!f.toLowerCase().includes('subtotal')&&f!=='';});
const hdrs=trackerData.headers;
const tI=Math.max(hdrs.findIndex(h=>h.includes('Outstanding')),hdrs.findIndex(h=>h.includes('Total')));
const aI=[hdrs.findIndex(h=>/^0[–-]/.test(h)),hdrs.findIndex(h=>h.includes('31–')||h.includes('31-')),hdrs.findIndex(h=>h.includes('61–')||h.includes('61-')),hdrs.findIndex(h=>h.includes('91–')||h.includes('91-')),hdrs.findIndex(h=>h.includes('180+'))];
const rm=trackerRowMonths;
const tMonths:string[]=Array.from(new Set(rm.flatMap(m=>Object.keys(m||{})))).sort().reverse();
const mLbl=(k:string)=>{const [y,m]=k.split('-');return ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][parseInt(m)-1]+' '+y;};
const TDrows:string[][]=(trackerMonthsF.size===0||rm.length!==trackerData.rows.length)?trackerData.rows:trackerData.rows.map((r,i)=>{const mm=rm[i]||{};const sums=[0,0,0,0,0];trackerMonthsF.forEach(k=>{const b=mm[k];if(b)for(let j=0;j<5;j++)sums[j]+=b[j]||0;});const tot=sums.reduce((a,b)=>a+b,0);if(tot<=0)return null;const nr=[...r];aI.forEach((ai,j)=>{if(ai>=0)nr[ai]=sums[j]>0?'$'+Math.round(sums[j]).toLocaleString('en-US'):'$0';});if(tI>=0)nr[tI]='$'+Math.round(tot).toLocaleString('en-US');return nr;}).filter((r):r is string[]=>r!==null);
const kp={d30:0,d60:0,d90:0,d180:0,d180p:0,tot:0};
TDrows.forEach(r=>{if(aI[0]>=0)kp.d30+=pA(r[aI[0]]);if(aI[1]>=0)kp.d60+=pA(r[aI[1]]);if(aI[2]>=0)kp.d90+=pA(r[aI[2]]);if(aI[3]>=0)kp.d180+=pA(r[aI[3]]);if(aI[4]>=0)kp.d180p+=pA(r[aI[4]]);if(tI>=0)kp.tot+=pA(r[tI]);});
const fD=(n:number)=>n>0?'$'+n.toLocaleString('en-US',{maximumFractionDigits:0}):'$0';
const defs:{[k:string]:string}={upsells:'Genuine upsells auto-detected from Stripe — billing increase >5% above initial contract value',onboarding:'PODO: customers marked inactive (Churned / Drop-off) in the Customer Domain / Onboarding sheet who paid 3 or fewer invoices.',active3plus:'Active per the Customer Domain / Onboarding sheet, with 3 or more paid invoices and no genuine upsell.',new:'Active per the Customer Domain / Onboarding sheet, with fewer than 3 paid invoices and no genuine upsell. Customers with no status in either sheet also appear here.',churned:'Churned: marked inactive (Churned / Drop-off) in the sheets and paid more than 3 invoices. Outstanding amounts still pending.',unmapped:'Customers with outstanding invoices who have no entry in the Onboarding Tracker or Customer Domain sheet, so their status is unknown. Add them to the tracker to classify them.',consolidated:'All customers with pending invoices, grouped by CS Owner.'};
const sBadge=(s:string)=>{const mp:{[k:string]:[string,string]}={'Active':['rgba(34,197,94,.12)','#16a34a'],'Churned':['rgba(239,68,68,.12)','#dc2626'],'Inactive':['rgba(100,116,139,.12)','#64748b'],'Post Onboarding Drop Off':['rgba(234,179,8,.12)','#ca8a04']};const [bg,c]=mp[s]||['rgba(100,116,139,.1)','#94a3b8'];const lbl=s==='Post Onboarding Drop Off'?'Drop-off':s||'—';return <span style={{fontSize:10,padding:'2px 7px',borderRadius:4,background:bg,color:c,whiteSpace:'nowrap',display:'inline-block',fontWeight:500}}>{lbl}</span>;};
const AC=['#b45309','#b45309','#c2410c','#dc2626','#991b1b'];
return(<>
<div style={{display:'flex',gap:10,marginBottom:16,flexWrap:'wrap'}}>
{[{v:fD(kp.tot),l:'Total Outstanding',c:'#0f172a'},{v:String(TDrows.length)+' customers',l:'In this list',c:'#0f172a'},{v:fD(kp.d30),l:'0–30 Days',c:'#b45309'},{v:fD(kp.d60),l:'31–60 Days',c:'#92400e'},{v:fD(kp.d90),l:'61–90 Days',c:'#c2410c'},{v:fD(kp.d180),l:'91–180 Days',c:'#dc2626'},{v:fD(kp.d180p),l:'180+ Days',c:'#991b1b'}].map((k,i)=>(
<div key={i} style={{background:'#f8fafc',border:'1px solid #e2e8f0',borderRadius:8,padding:'10px 16px',minWidth:110}}>
<div style={{fontSize:16,fontWeight:700,color:k.c}}>{k.v}</div>
<div style={{fontSize:11,color:'#64748b',marginTop:3,whiteSpace:'nowrap'}}>{k.l}</div>
</div>
))}
</div>
<div style={{background:'#f8fafc',border:'1px solid #e2e8f0',borderRadius:6,padding:'8px 14px',marginBottom:14,fontSize:12,color:'#475569'}}>
<b style={{color:'#0f172a'}}>Definition: </b>{defs[trackerSubTab]||''}
</div>
<div style={{display:'flex',gap:6,marginBottom:8}}><button onClick={()=>{const esc=(v:any)=>{const s=(v??'').toString();return /[",\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;};const sub=hdrs.map((_h,ci)=>ci===0?'Subtotal':ci===1?trackerData.rows.length+' customers':aI.includes(ci)?String(Math.round([kp.d30,kp.d60,kp.d90,kp.d180,kp.d180p][aI.indexOf(ci)])):ci===tI?String(Math.round(kp.tot)):'');const csv=[hdrs,...trackerData.rows,sub].map((r:any[])=>r.map(esc).join(',')).join('\n');const b=new Blob(['﻿'+csv],{type:'text/csv;charset=utf-8;'});const u=URL.createObjectURL(b);const a=document.createElement('a');a.href=u;a.download='tracker-'+trackerSubTab+'-'+new Date().toISOString().slice(0,10)+'.csv';document.body.appendChild(a);a.click();document.body.removeChild(a);URL.revokeObjectURL(u);}} style={{fontSize:11,padding:'3px 10px',border:'1px solid #86efac',borderRadius:5,background:'#f0fdf4',color:'#16a34a',cursor:'pointer',fontWeight:600}}>⬇ CSV</button><button onClick={()=>setExpandedCSMs(new Set(TDrows.map(r=>(r[2]??'').toString())))} style={{fontSize:11,padding:'3px 10px',border:'1px solid #cbd5e1',borderRadius:5,background:'#fff',color:'#475569',cursor:'pointer',fontWeight:600}}>▼ Expand all</button><button onClick={()=>setExpandedCSMs(new Set())} style={{fontSize:11,padding:'3px 10px',border:'1px solid #cbd5e1',borderRadius:5,background:'#fff',color:'#475569',cursor:'pointer',fontWeight:600}}>▶ Collapse all</button>{tMonths.length>0&&(<div style={{position:'relative'}}><button onClick={()=>setTrackerMonthPickerOpen(o=>!o)} style={{fontSize:11,padding:'3px 10px',border:'1px solid #cbd5e1',borderRadius:5,background:'#fff',color:'#475569',cursor:'pointer',fontWeight:600}}>📅 {trackerMonthsF.size===0?'All months':Array.from(trackerMonthsF).sort().map(mLbl).join(', ')} ▾</button>{trackerMonthPickerOpen&&(<div style={{position:'absolute',top:'100%',left:0,zIndex:30,background:'#fff',border:'1px solid #cbd5e1',borderRadius:6,padding:8,minWidth:180,maxHeight:280,overflowY:'auto',boxShadow:'0 4px 12px rgba(0,0,0,.12)',marginTop:4}}><button onClick={()=>setTrackerMonthsF(new Set())} style={{fontSize:11,padding:'2px 8px',border:'1px solid #cbd5e1',borderRadius:4,background:'#f8fafc',cursor:'pointer',marginBottom:6,width:'100%'}}>All months (clear)</button>{tMonths.map(mo=>(<label key={mo} style={{display:'flex',gap:6,alignItems:'center',fontSize:12,padding:'3px 2px',cursor:'pointer',whiteSpace:'nowrap'}}><input type="checkbox" checked={trackerMonthsF.has(mo)} onChange={()=>setTrackerMonthsF(prev=>{const n=new Set(prev);if(n.has(mo))n.delete(mo);else n.add(mo);return n;})}/>{mLbl(mo)}</label>))}</div>)}</div>)}{trackerMonthsF.size>0&&<span style={{fontSize:11,color:'#64748b',alignSelf:'center'}}>Outstanding on invoices created in the selected month(s)</span>}</div>
<div style={{overflow:'auto',maxHeight:'calc(100vh - 170px)',borderRadius:10,border:'1px solid #e2e8f0',boxShadow:'0 1px 4px rgba(0,0,0,0.05)'}}>
<table style={{borderCollapse:'collapse',width:'auto',fontSize:12}}>
<thead><tr>{hdrs.map((h,i)=><th key={i} style={{background:'#f1f5f9',color:'#64748b',fontWeight:600,fontSize:10,textTransform:'uppercase',letterSpacing:'.05em',padding:'5px 6px',textAlign:((aI.includes(i)||i===tI)?'right':'left') as 'right'|'left',whiteSpace:'nowrap',borderBottom:'2px solid #e2e8f0',position:'sticky',top:0,zIndex:2}}>{h}</th>)}</tr></thead>
<tbody>
{(()=>{
const csmIdx=2;
const grouped=new Map<string,string[][]>();
TDrows.forEach(row=>{const k=(row[csmIdx]??'').toString();if(!grouped.has(k))grouped.set(k,[]);grouped.get(k)!.push(row);});
const sortedGroups=[...grouped.entries()].sort((a,b)=>{const tA=tI>=0?a[1].reduce((s,r)=>s+pA(r[tI]),0):0;const tB=tI>=0?b[1].reduce((s,r)=>s+pA(r[tI]),0):0;return tB-tA;});
return sortedGroups.flatMap(([csm,rows])=>{
  const isOpen=expandedCSMs.has(csm);
  const toggle=()=>setExpandedCSMs(prev=>{const n=new Set(prev);if(n.has(csm))n.delete(csm);else n.add(csm);return n;});
  const csmTot=tI>=0?rows.reduce((s,r)=>s+pA(r[tI]),0):0;
  const csmAging=aI.map(ai=>ai>=0?rows.reduce((s,r)=>s+pA(r[ai]),0):0);
  const summaryRow=(
    <tr key={'csm-'+csm} style={{borderBottom:'2px solid #e2e8f0',background:'#f8fafc',cursor:'pointer'}} onClick={toggle}>
      {hdrs.map((_h,ci)=>{
        if(ci===0)return(<td key={ci} style={{padding:'5px 6px',whiteSpace:'nowrap'}}><span style={{fontWeight:700,color:'#1e293b',fontSize:12}}><button onClick={(e)=>{e.stopPropagation();setExpandedCSMs(prev=>{const n=new Set(prev);isOpen?n.delete(csm):n.add(csm);return n;});}} style={{background:'none',border:'1px solid #cbd5e1',borderRadius:3,cursor:'pointer',fontSize:11,padding:'1px 6px',marginRight:6,color:'#475569',lineHeight:1}}>{isOpen?'▼':'▶'}</button>{csm||'—'}</span></td>);
        if(ci===1)return(<td key={ci} style={{padding:'5px 6px',color:'#64748b',fontSize:11}}>{rows.length} customer{rows.length!==1?'s':''}</td>);
        if(ci===csmIdx)return(<td key={ci}/>);
        const isAge=aI.includes(ci);const isTot=ci===tI;
        if(isAge){const amt=csmAging[aI.indexOf(ci)];return(<td key={ci} style={{padding:'5px 6px',textAlign:'right',color:amt>0?AC[Math.min(aI.indexOf(ci),4)]:'#cbd5e0',fontWeight:amt>0?700:400}}>{amt>0?'$'+amt.toLocaleString('en-US',{maximumFractionDigits:0}):'—'}</td>);}
        if(isTot)return(<td key={ci} style={{padding:'5px 6px',textAlign:'right',fontWeight:800,color:'#0f172a',fontSize:13}}>{'$'+csmTot.toLocaleString('en-US',{maximumFractionDigits:0})}</td>);
        return(<td key={ci}/>);
      })}
    </tr>
  );
  if(!isOpen)return[summaryRow];
  const custRows=rows.map((row,ri)=>{const a=(ci:number)=>pA(row[ci]);return(<tr key={'cust-'+csm+'-'+ri} style={{borderBottom:'1px solid #f1f5f9',cursor:'pointer',background:'#fff'}} onClick={()=>setCustomerModal({domain:(row[0]??'').toString(),name:(row[1]??'').toString()})}>{hdrs.map((h,ci)=>{const isAge=aI.includes(ci);const isTot=ci===tI;const amt=a(ci);if(ci===0)return(<td key={ci} style={{padding:'4px 6px 4px 14px',whiteSpace:'nowrap',maxWidth:160,overflow:'hidden',textOverflow:'ellipsis'}}><span style={{color:'#6366f1',fontSize:11,fontWeight:600,textDecoration:'underline'}}>{(row[ci]??'').toString()}</span></td>);if(ci===1)return(<td key={ci} style={{padding:'4px 6px',fontWeight:500,maxWidth:180,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',fontSize:11}}>{(row[ci]??'').toString()}</td>);if(isAge){return(<td key={ci} style={{padding:'4px 6px',textAlign:'right',color:amt>0?AC[Math.min(aI.indexOf(ci),4)]:'#cbd5e0',fontWeight:amt>0?600:400,fontSize:11}}>{amt>0?'$'+amt.toLocaleString('en-US',{maximumFractionDigits:0}):'—'}</td>);}if(isTot)return(<td key={ci} style={{padding:'4px 6px',textAlign:'right',fontWeight:700,color:'#0f172a',fontSize:11}}>{'$'+amt.toLocaleString('en-US',{maximumFractionDigits:0})}</td>);return(<td key={ci} style={{padding:'4px 6px',textAlign:'left',fontSize:11}}>{(row[ci]??'').toString()}</td>);})}</tr>);});
  return[summaryRow,...custRows];
});
})()}
</tbody>
<tfoot><tr>{hdrs.map((_h,ci)=>{const st:React.CSSProperties={background:'#e2e8f0',padding:'6px',fontWeight:800,fontSize:12,position:'sticky',bottom:0,zIndex:2,borderTop:'2px solid #94a3b8',whiteSpace:'nowrap',textAlign:((aI.includes(ci)||ci===tI)?'right':'left') as 'right'|'left'};if(ci===0)return<td key={ci} style={st}>Subtotal</td>;if(ci===1)return<td key={ci} style={st}>{trackerData.rows.length} customers</td>;if(aI.includes(ci))return<td key={ci} style={st}>{fD([kp.d30,kp.d60,kp.d90,kp.d180,kp.d180p][aI.indexOf(ci)])}</td>;if(ci===tI)return<td key={ci} style={st}>{fD(kp.tot)}</td>;return<td key={ci} style={st}/>;})}</tr></tfoot>
</table>
</div>
</>);
})()
          }
        </div>
      )}
        </div>
      </div>
      {customerModal&&<CustomerTrackerModal domain={customerModal.domain} name={customerModal.name} onClose={()=>setCustomerModal(null)} data={customerModalData} loading={customerModalLoading} allInvoices={allInvoices}/>}
    </div>
  );
}

const S: Record<string, React.CSSProperties> = {
  page:        { maxWidth: 1700, margin: "0 auto", padding: "24px 20px", background: "#f8fafc", minHeight: "100vh" },
  header:      { display: "flex", alignItems: "center", justifyContent: "space-between", background: "linear-gradient(135deg,#0f172a 0%,#1e1b4b 55%,#312e81 100%)", borderRadius: 14, padding: "22px 28px", marginBottom: 20, flexWrap: "wrap", gap: 12, boxShadow: "0 4px 24px rgba(99,102,241,0.22)" },
  ghostBtn:    { background: "rgba(255,255,255,0.1)", color: "#e2e8f0", border: "1px solid rgba(255,255,255,0.2)", borderRadius: 8, padding: "9px 16px", fontWeight: 600, fontSize: 13, cursor: "pointer" },
  exportBtn:   { background: "linear-gradient(135deg,#6366f1,#4338ca)", color: "#fff", border: "none", borderRadius: 8, padding: "9px 20px", fontWeight: 700, fontSize: 13, cursor: "pointer", boxShadow: "0 2px 10px rgba(99,102,241,0.45)" },
  toast:       { background: "#f0fdf4", border: "1px solid #bbf7d0", borderRadius: 10, padding: "12px 18px", marginBottom: 16, fontSize: 13, color: "#166534", fontWeight: 600 },
  tabBar:      { display: "flex", gap: 4, marginBottom: 18, background: "#fff", padding: "6px", borderRadius: 10, boxShadow: "0 1px 3px rgba(0,0,0,0.05)", width: "fit-content" },
  tab:         { background: "none", border: "none", borderRadius: 8, padding: "8px 20px", fontWeight: 600, fontSize: 13, cursor: "pointer", color: "#64748b", transition: "all 0.15s" },
  tabActive:   { background: "linear-gradient(135deg,#6366f1,#4338ca)", color: "#fff", boxShadow: "0 2px 8px rgba(99,102,241,0.3)" },
  statsRow:    { display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(185px,1fr))", gap: 12, marginBottom: 20 },
  card:        { background: "#fff", borderRadius: 12, padding: "18px 20px", boxShadow: "0 1px 4px rgba(0,0,0,0.06)" },
  cardLabel:   { fontSize: 13, color: "#64748b", marginBottom: 4, fontWeight: 700, textTransform: "uppercase" as const, letterSpacing: 0.6 },
  cardVal:     { fontSize: 24, fontWeight: 800, marginBottom: 2 },
  cardSub:     { fontSize: 12, color: "#94a3b8" },
  sectionLabel:{ fontSize: 13, fontWeight: 700, color: "#64748b", marginBottom: 10, letterSpacing: 0.8, textTransform: "uppercase" as const },
  searchInput: { border: "1px solid #e2e8f0", borderRadius: 8, padding: "9px 14px", fontSize: 14, width: 320, outline: "none", background: "#fff" },
  tableWrap:   { background: "#fff", borderRadius: 12, boxShadow: "0 1px 4px rgba(0,0,0,0.06)", border: "1px solid #e2e8f0", overflow: "auto", marginBottom: 20, maxHeight: "calc(100vh - 440px)", minHeight: 220 },
  table:       { width: "100%", borderCollapse: "collapse", fontSize: 14 },
  th:          { textAlign: "left" as const, padding: "13px 14px", fontWeight: 700, fontSize: 13, borderBottom: "2px solid #0f172a", whiteSpace: "nowrap" as const, background: "#1e293b", color: "#94a3b8", textTransform: "uppercase" as const, letterSpacing: 0.5, position: "sticky" as const, top: 0, zIndex: 10 },
  td:          { padding: "11px 14px", borderBottom: "1px solid #f1f5f9", verticalAlign: "middle" },
  center:      { display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", height: "100vh", gap: 8, background: "#f8fafc" },
  spin:        { width: 40, height: 40, border: "4px solid #e2e8f0", borderTop: "4px solid #6366f1", borderRadius: "50%", animation: "spin 0.8s linear infinite" },
};
