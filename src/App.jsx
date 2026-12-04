import { useState, useEffect, useMemo, useCallback, useRef, Fragment } from "react";
import * as XLSX from "xlsx";
import {
  LayoutDashboard, Package, ArrowLeftRight, Building2, Tablet as TabletIcon,
  Users, Settings, Plus, Pencil, Trash2, X, Search, AlertTriangle,
  ChevronDown, ArrowUpCircle, ArrowDownCircle, RefreshCcw, CornerDownLeft,
  ShieldAlert, Ban, Loader2, Boxes, ClipboardCheck, Send, History, Inbox,
  FileText, Printer, ArrowLeft, Download, Upload, Menu, MessageSquare, Tag
} from "lucide-react";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer,
  PieChart, Pie, Cell, Legend
} from "recharts";

/* ---------------------------------------------------------------------- */
/* Constants & helpers                                                     */
/* ---------------------------------------------------------------------- */

const SUPABASE_URL = "https://frkbeuzymwuxnwohvmix.supabase.co";
const SUPABASE_ANON_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImZya2JldXp5bXd1eG53b2h2bWl4Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODM1ODI0NzQsImV4cCI6MjA5OTE1ODQ3NH0.W6qIF_XRQtpLcPpN7ECR6N-EA9jU5BSjuT6dmQ2iGgY";
const APP_STATE_ROW_ID = "main";

async function supabaseRequest(path, options = {}) {
  const res = await fetch(`${SUPABASE_URL}/rest/v1/${path}`, {
    ...options,
    headers: {
      apikey: SUPABASE_ANON_KEY,
      Authorization: `Bearer ${SUPABASE_ANON_KEY}`,
      "Content-Type": "application/json",
      Prefer: "return=representation",
      ...(options.headers || {}),
    },
  });
  if (!res.ok) {
    const text = await res.text().catch(() => "");
    throw new Error(`Supabase ${res.status}: ${text || res.statusText}`);
  }
  if (res.status === 204) return null;
  const text = await res.text();
  return text ? JSON.parse(text) : null;
}

async function loadAppState() {
  const rows = await supabaseRequest(`app_state?id=eq.${APP_STATE_ROW_ID}&select=data`);
  return rows && rows[0] ? rows[0].data : null;
}

async function saveAppState(data) {
  await supabaseRequest(`app_state?id=eq.${APP_STATE_ROW_ID}`, {
    method: "PATCH",
    body: JSON.stringify({ data }),
  });
}

const TX_TYPES = [
  { id: "RECEIVE", label: "Receive Stock", dir: 1, icon: ArrowDownCircle, color: "#0F6E56" },
  { id: "ISSUE", label: "Issue Stock", dir: -1, icon: ArrowUpCircle, color: "#993C1D" },
  { id: "TRANSFER", label: "Transfer Stock", dir: 0, icon: ArrowLeftRight, color: "#185FA5" },
  { id: "ADJUST", label: "Adjust Stock", dir: null, icon: RefreshCcw, color: "#854F0B" },
  { id: "RETURN", label: "Return Stock", dir: 1, icon: CornerDownLeft, color: "#3B6D11" },
  { id: "DAMAGED", label: "Damaged Stock", dir: -1, icon: AlertTriangle, color: "#A32D2D" },
  { id: "LOST", label: "Lost Stock", dir: -1, icon: ShieldAlert, color: "#712B13" },
  { id: "DISPOSED", label: "Disposed Stock", dir: -1, icon: Ban, color: "#444441" },
];

const WAREHOUSE_TYPES = ["Central Warehouse", "Regional Warehouse", "Hospital Warehouse"];
const TABLET_STATUSES = ["In Stock", "Assigned", "Under Repair", "Damaged", "Lost", "Disposed"];

const DEFAULT_DATA = {
  categories: [
    { id: "cat-1", name: "RDT Kits", group: "Medical Supplies" },
    { id: "cat-2", name: "Tablets", group: "Equipment" },
    { id: "cat-3", name: "Blood Testing Devices", group: "Equipment" },
    { id: "cat-4", name: "Printers", group: "Equipment" },
    { id: "cat-5", name: "Barcode Scanners", group: "Equipment" },
  ],
  units: ["Piece", "Box", "Pack", "Kit", "Unit", "Carton"],
  hospitals: [
    { id: "wh-1", name: "Central Warehouse - Islamabad", type: "Central Warehouse", location: "Islamabad" },
    { id: "wh-2", name: "Regional Warehouse - Punjab", type: "Regional Warehouse", location: "Lahore" },
    { id: "wh-3", name: "DHQ Hospital Rawalpindi", type: "Hospital Warehouse", location: "Rawalpindi" },
  ],
  designations: ["Medical Officer", "Lab Technician", "Data Encoder", "Program Coordinator", "IT Support"],
  departments: ["Hepatitis Clinic", "Laboratory", "IT", "Administration", "Pharmacy"],
  sources: ["DHO Office G9", "Program HQ Islamabad", "PITB"],
  handoverOfficers: [
    { id: "off-1", name: "Asim Rauf", designation: "IT Manager" },
    { id: "off-2", name: "Wajahat Ahmed", designation: "IT Data Officer" },
    { id: "off-3", name: "Naveed Sheikh", designation: "IT Data Officer" },
  ],
  items: [],
  stockLevels: [],
  transactions: [],
  tablets: [],
  barcodeRolls: [],
  staff: [],
  warehouseTypes: [...WAREHOUSE_TYPES],
  staffFields: [
    { id: "sf-name", key: "name", label: "Full name", type: "text", required: true, showInTable: true, locked: true },
    { id: "sf-phone", key: "phone", label: "Phone number", type: "phone", required: false, showInTable: true },
    { id: "sf-designation", key: "designation", label: "Designation", type: "select", source: "designations", required: true, showInTable: true },
    { id: "sf-department", key: "department", label: "Department", type: "select", source: "departments", required: false, showInTable: true },
    { id: "sf-hospital", key: "hospitalId", label: "Hospital", type: "select", source: "hospitals", required: true, showInTable: true, locked: true },
  ],
  hospitalFields: [
    { id: "hf-name", key: "name", label: "Name", type: "text", required: true, showInTable: true, locked: true },
    { id: "hf-type", key: "type", label: "Type", type: "select", source: "warehouseTypes", required: true, showInTable: true, locked: true },
    { id: "hf-location", key: "location", label: "Location / city", type: "text", required: false, showInTable: true },
  ],
};

const uid = (p = "id") =>
  `${p}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;

const todayISO = () => new Date().toISOString().slice(0, 10);

const fmtDate = (d) => {
  if (!d) return "-";
  try {
    return new Date(d).toLocaleDateString(undefined, { year: "numeric", month: "short", day: "numeric" });
  } catch {
    return d;
  }
};

const nowISO = () => new Date().toISOString();

const fmtTime = (d) => {
  if (!d) return "";
  try {
    return new Date(d).toLocaleTimeString(undefined, { hour: "numeric", minute: "2-digit" });
  } catch {
    return "";
  }
};

const fmtDateTime = (d) => (d ? `${fmtDate(d)}, ${fmtTime(d)}` : "-");

const isRecent = (ts, hours = 24) => !!ts && Date.now() - new Date(ts).getTime() < hours * 3600 * 1000;

const cx = (...a) => a.filter(Boolean).join(" ");

/* ---- Device search helpers: multi-word search across many fields ---- */
const queryTerms = (q) => (q || "").toLowerCase().split(/\s+/).filter(Boolean);
const escapeRegExp = (str) => str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

function deviceHaystack(t, hospitals = [], staff = []) {
  const hospitalName = hospitals.find((h) => h.id === t.currentHospitalId)?.name || "";
  const staffName = staff.find((s) => s.id === t.assignedStaffId)?.name || t.assignedStaffName || "";
  return [
    t.serialNumber, t.model, t.status, hospitalName, staffName, t.remarks,
    (t.tags || []).join(" "),
    (t.comments || []).map((c) => `${c.text} ${c.author || ""} ${(c.tags || []).join(" ")}`).join(" "),
    Object.values(t.customFields || {}).join(" "),
  ].join(" ").toLowerCase();
}

function matchesQuery(haystack, query) {
  const terms = queryTerms(query);
  return terms.every((term) => haystack.includes(term));
}

function Highlight({ text, query }) {
  const terms = queryTerms(query);
  if (!terms.length || !text) return <>{text}</>;
  const re = new RegExp(`(${terms.map(escapeRegExp).join("|")})`, "ig");
  return (
    <>
      {String(text).split(re).map((part, i) =>
        i % 2 === 1
          ? <mark key={i} className="rounded bg-amber-200 px-0.5 text-slate-900">{part}</mark>
          : <Fragment key={i}>{part}</Fragment>
      )}
    </>
  );
}


const isDigitQuery = (q) => /^\d{1,6}$/.test((q || "").trim());
const endsWithDigits = (t, q) => String(t.serialNumber || "").trim().endsWith(q.trim());
const statusTone = (s) => (s === "Assigned" ? "blue" : s === "In Stock" ? "green" : s === "Damaged" || s === "Lost" ? "red" : "amber");

// IMEI display: last 4 digits emphasised (that is what people search by). Matching suffix is highlighted.
function SerialText({ value, query }) {
  const s = String(value || "");
  const q = (query || "").trim();
  if (isDigitQuery(q) && s.endsWith(q)) {
    return <><span className="text-slate-400">{s.slice(0, -q.length)}</span><mark className="rounded bg-amber-200 px-0.5 font-bold text-slate-900">{q}</mark></>;
  }
  if (q) return <Highlight text={s} query={q} />;
  if (s.length > 4) return <><span className="text-slate-400">{s.slice(0, -4)}</span><span className="font-bold">{s.slice(-4)}</span></>;
  return <>{s}</>;
}

const TAG_PRESETS = ["Faulty", "Needs repair", "Screen damage", "Battery issue", "Missing charger", "Verified", "Follow up"];
const sameTag = (a, b) => a.trim().toLowerCase() === b.trim().toLowerCase();
const mergeTags = (existing = [], incoming = []) => {
  const out = [...existing];
  incoming.forEach((tg) => { if (tg && !out.some((x) => sameTag(x, tg))) out.push(tg); });
  return out;
};
const parseTagsText = (str) => mergeTags([], (str || "").split(",").map((x) => x.trim().replace(/^#/, "")).filter(Boolean));

/* ---------------------------------------------------------------------- */
/* Generic UI primitives                                                   */
/* ---------------------------------------------------------------------- */

function Btn({ children, variant = "secondary", className = "", ...props }) {
  const base = "inline-flex items-center gap-1.5 rounded-md px-3 py-2 text-sm font-medium transition-colors disabled:opacity-50 disabled:cursor-not-allowed";
  const styles = {
    primary: "bg-slate-900 text-white hover:bg-slate-800",
    secondary: "bg-white text-slate-700 border border-slate-300 hover:bg-slate-50",
    danger: "bg-red-600 text-white hover:bg-red-700",
    ghost: "text-slate-600 hover:bg-slate-100",
  };
  return (
    <button className={cx(base, styles[variant], className)} {...props}>
      {children}
    </button>
  );
}

function Field({ label, children, required, className = "" }) {
  return (
    <label className={cx("flex flex-col gap-1 text-sm", className)}>
      <span className="font-medium text-slate-700">
        {label} {required && <span className="text-red-500">*</span>}
      </span>
      {children}
    </label>
  );
}

const inputCls = "w-full rounded-md border border-slate-300 px-3 py-2 text-base sm:text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-slate-900/20 focus:border-slate-400 bg-white";

function TextInput(props) {
  return <input {...props} className={cx(inputCls, props.className)} />;
}
function Select({ children, ...props }) {
  return (
    <select {...props} className={cx(inputCls, "cursor-pointer", props.className)}>
      {children}
    </select>
  );
}
function TextArea(props) {
  return <textarea {...props} className={cx(inputCls, "resize-none", props.className)} />;
}

function Badge({ children, tone = "slate" }) {
  const tones = {
    slate: "bg-slate-100 text-slate-700",
    green: "bg-emerald-100 text-emerald-800",
    red: "bg-red-100 text-red-800",
    amber: "bg-amber-100 text-amber-800",
    blue: "bg-blue-100 text-blue-800",
  };
  return <span className={cx("rounded-full px-2 py-0.5 text-xs font-medium whitespace-nowrap", tones[tone])}>{children}</span>;
}

function Modal({ title, onClose, children, width = "max-w-lg" }) {
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4" onMouseDown={(e) => e.target === e.currentTarget && onClose()}>
      <div className={cx("w-full rounded-lg bg-white shadow-xl max-h-[90vh] flex flex-col", width)}>
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
          <h3 className="text-base font-semibold text-slate-900">{title}</h3>
          <button onClick={onClose} className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600" aria-label="Close">
            <X size={18} />
          </button>
        </div>
        <div className="overflow-y-auto px-5 py-4">{children}</div>
      </div>
    </div>
  );
}

function ConfirmDialog({ title = "Confirm delete", message, confirmLabel = "Delete", onConfirm, onCancel }) {
  return (
    <Modal title={title} onClose={onCancel} width="max-w-sm">
      <p className="text-sm text-slate-600">{message}</p>
      <div className="mt-5 flex justify-end gap-2">
        <Btn onClick={onCancel}>Cancel</Btn>
        <Btn variant="danger" onClick={onConfirm}><Trash2 size={14} /> {confirmLabel}</Btn>
      </div>
    </Modal>
  );
}

function EmptyState({ icon: Icon, title, subtitle }) {
  return (
    <div className="flex flex-col items-center justify-center gap-2 py-14 text-center">
      <Icon size={32} className="text-slate-300" />
      <p className="text-sm font-medium text-slate-500">{title}</p>
      {subtitle && <p className="text-xs text-slate-400">{subtitle}</p>}
    </div>
  );
}

function ConfigList({ label, items, onAdd, onEdit, onDelete, extraFields }) {
  const [draft, setDraft] = useState(extraFields ? extraFields.initial : "");
  const [editingId, setEditingId] = useState(null);
  const [editDraft, setEditDraft] = useState(null);
  const [justAddedId, setJustAddedId] = useState(null);

  useEffect(() => {
    if (!justAddedId) return;
    const t = setTimeout(() => setJustAddedId(null), 1800);
    return () => clearTimeout(t);
  }, [justAddedId]);

  return (
    <div className="rounded-lg border border-slate-200 bg-white p-4">
      <h4 className="mb-3 text-sm font-semibold text-slate-800">{label} <span className="font-normal text-slate-400">({items.length})</span></h4>
      <div className="mb-3 flex gap-2">
        {extraFields ? (
          extraFields.render(draft, setDraft)
        ) : (
          <TextInput placeholder={`Add new ${label.toLowerCase()}...`} value={draft} onChange={(e) => setDraft(e.target.value)} onKeyDown={(e) => e.key === "Enter" && submit()} />
        )}
        <Btn type="button" variant="primary" onClick={submit}><Plus size={15} /> Add</Btn>
      </div>
      <div className="flex flex-col gap-1.5 max-h-64 overflow-y-auto pr-1">
        {items.length === 0 && <p className="text-xs text-slate-400 py-2">No entries yet - add your first one above.</p>}
        {items.map((it) => {
          const id = it.id ?? it;
          const isEditing = editingId === id;
          const isNew = justAddedId === id;
          return (
            <div key={id} className={cx("flex items-center justify-between gap-2 rounded-md px-3 py-2 text-sm transition-colors", isNew ? "bg-emerald-50 ring-1 ring-emerald-300" : "bg-slate-50")}>
              {isEditing ? (
                <div className="flex flex-1 gap-2">
                  {extraFields ? extraFields.render(editDraft, setEditDraft) : <TextInput value={editDraft} onChange={(e) => setEditDraft(e.target.value)} className="py-1" />}
                </div>
              ) : (
                <span className="text-slate-700">{extraFields ? extraFields.display(it) : it}</span>
              )}
              <div className="flex shrink-0 gap-1">
                {isEditing ? (
                  <>
                    <Btn type="button" variant="ghost" className="px-2 py-1" onClick={() => { onEdit(id, editDraft); setEditingId(null); }}>Save</Btn>
                    <Btn type="button" variant="ghost" className="px-2 py-1" onClick={() => setEditingId(null)}>Cancel</Btn>
                  </>
                ) : (
                  <>
                    <button type="button" className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700" onClick={() => { setEditingId(id); setEditDraft(extraFields ? it : it); }}><Pencil size={14} /></button>
                    <button type="button" className="rounded p-1 text-slate-400 hover:bg-red-100 hover:text-red-600" onClick={() => onDelete(id)}><Trash2 size={14} /></button>
                  </>
                )}
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );

  function submit() {
    if (extraFields) {
      if (!extraFields.valid(draft)) return;
      const newId = onAdd(draft);
      setJustAddedId(newId ?? null);
      setDraft(extraFields.initial);
    } else {
      const value = draft.trim();
      if (!value) return;
      onAdd(value);
      setJustAddedId(value);
      setDraft("");
    }
  }
}

/* ---------------------------------------------------------------------- */
/* Main App                                                                */
/* ---------------------------------------------------------------------- */

const TABS = [
  { id: "dashboard", label: "Dashboard", icon: LayoutDashboard },
  { id: "inventory", label: "Inventory Items", icon: Package },
  { id: "transactions", label: "Stock Transactions", icon: ArrowLeftRight },
  { id: "warehouses", label: "Hospitals & Warehouses", icon: Building2 },
  { id: "tablets", label: "Tablet Assets", icon: TabletIcon },
  { id: "staff", label: "Staff", icon: Users },
  { id: "settings", label: "Admin Settings", icon: Settings },
];

export default function App() {
  const [data, setData] = useState(DEFAULT_DATA);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [connectionError, setConnectionError] = useState(null);
  const [activeTab, setActiveTab] = useState("dashboard");
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  useEffect(() => {
    (async () => {
      try {
        const remote = await loadAppState();
        if (remote && Object.keys(remote).length > 0) {
          setData({ ...DEFAULT_DATA, ...remote });
        } else {
          // First run: nothing saved yet in Supabase - seed it with the defaults.
          await saveAppState(DEFAULT_DATA);
        }
        setConnectionError(null);
      } catch (e) {
        console.error("Failed to load from Supabase", e);
        setConnectionError(`Could not connect to the database (${e.message}). Working locally for this session - changes won't be saved until the connection is restored.`);
      } finally {
        setLoading(false);
      }
    })();
  }, []);

  const persist = useCallback(async (next) => {
    setSaving(true);
    try {
      await saveAppState(next);
      setConnectionError(null);
    } catch (e) {
      console.error("Failed to save to Supabase", e);
      setConnectionError(`Could not save to the database (${e.message}). Your last change is only kept in this browser tab for now.`);
    } finally {
      setSaving(false);
    }
  }, []);

  const update = useCallback((updater) => {
    setData((prev) => {
      const next = typeof updater === "function" ? updater(prev) : updater;
      persist(next);
      return next;
    });
  }, [persist]);

  const selectTab = (id) => { setActiveTab(id); setMobileMenuOpen(false); };

  if (loading) {
    return (
      <div className="flex h-[70vh] items-center justify-center gap-2 text-slate-400">
        <Loader2 className="animate-spin" size={20} /> Loading inventory system...
      </div>
    );
  }

  return (
    <div className="app-shell relative flex w-full min-w-0 flex-col overflow-hidden rounded-xl border border-slate-200 bg-slate-50 text-slate-900 md:flex-row">
      {/* Mobile top bar */}
      <div className="flex items-center justify-between border-b border-slate-200 bg-white px-4 py-3 md:hidden">
        <div className="flex items-center gap-2">
          <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-slate-900 text-white">
            <Boxes size={16} />
          </div>
          <p className="text-sm font-semibold text-slate-900">HCV Program</p>
        </div>
        <button onClick={() => setMobileMenuOpen(true)} className="rounded-md p-2 text-slate-600 hover:bg-slate-100" aria-label="Open menu">
          <Menu size={20} />
        </button>
      </div>

      {/* Mobile slide-in drawer */}
      {mobileMenuOpen && (
        <div className="absolute inset-0 z-50 flex md:hidden">
          <div className="absolute inset-0 bg-slate-900/40" onClick={() => setMobileMenuOpen(false)} />
          <div className="relative flex h-full w-72 max-w-[85vw] flex-col bg-white shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 px-4 py-4">
              <p className="text-sm font-semibold text-slate-900">Menu</p>
              <button onClick={() => setMobileMenuOpen(false)} className="rounded p-1 text-slate-400 hover:bg-slate-100" aria-label="Close menu">
                <X size={18} />
              </button>
            </div>
            <SidebarNav activeTab={activeTab} setActiveTab={selectTab} saving={saving} connectionError={connectionError} />
          </div>
        </div>
      )}

      {/* Desktop sidebar */}
      <aside className="hidden w-64 shrink-0 flex-col border-r border-slate-200 bg-white md:flex">
        <div className="flex items-center gap-2 border-b border-slate-200 px-5 py-4">
          <div className="flex h-9 w-9 items-center justify-center rounded-lg bg-slate-900 text-white">
            <Boxes size={18} />
          </div>
          <div>
            <p className="text-sm font-semibold leading-tight text-slate-900">HCV Program</p>
            <p className="text-xs leading-tight text-slate-500">Inventory & Assets</p>
          </div>
        </div>
        <SidebarNav activeTab={activeTab} setActiveTab={setActiveTab} saving={saving} connectionError={connectionError} />
      </aside>

      <main className="min-w-0 flex-1 overflow-y-auto overflow-x-hidden">
        <div className="mx-auto max-w-6xl p-3 sm:p-6">
          {connectionError && (
            <div className="mb-4 flex items-start gap-2 rounded-md border border-amber-200 bg-amber-50 px-3 py-2.5 text-sm text-amber-800">
              <AlertTriangle size={16} className="mt-0.5 shrink-0" />
              <span>{connectionError}</span>
            </div>
          )}
          {activeTab === "dashboard" && <Dashboard data={data} setActiveTab={setActiveTab} />}
          {activeTab === "inventory" && <InventoryTab data={data} update={update} />}
          {activeTab === "transactions" && <TransactionsTab data={data} />}
          {activeTab === "warehouses" && <WarehousesTab data={data} update={update} />}
          {activeTab === "tablets" && <TabletsTab data={data} update={update} />}
          {activeTab === "staff" && <StaffTab data={data} update={update} />}
          {activeTab === "settings" && <SettingsTab data={data} update={update} />}
        </div>
      </main>
    </div>
  );
}

function SidebarNav({ activeTab, setActiveTab, saving, connectionError }) {
  return (
    <>
      <nav className="flex-1 space-y-0.5 overflow-y-auto p-3">
        {TABS.map((t) => {
          const Icon = t.icon;
          const active = activeTab === t.id;
          return (
            <button
              key={t.id}
              onClick={() => setActiveTab(t.id)}
              className={cx(
                "flex w-full items-center gap-2.5 rounded-md px-3 py-2.5 text-sm font-medium transition-colors",
                active ? "bg-slate-900 text-white" : "text-slate-600 hover:bg-slate-100"
              )}
            >
              <Icon size={16} />
              {t.label}
            </button>
          );
        })}
      </nav>
      <div className={cx("border-t border-slate-200 px-4 py-3 text-xs", connectionError ? "text-amber-600" : "text-slate-400")}>
        {connectionError ? "Offline - not connected" : saving ? "Saving to database..." : "Connected - all changes saved"}
      </div>
    </>
  );
}

/* ---------------------------------------------------------------------- */
/* Dashboard                                                                */
/* ---------------------------------------------------------------------- */

function Dashboard({ data, setActiveTab }) {
  const stockByItem = useMemo(() => {
    const map = {};
    data.stockLevels.forEach((s) => { map[s.itemId] = (map[s.itemId] || 0) + s.quantity; });
    return map;
  }, [data.stockLevels]);

  const totalItems = data.items.length;
  const totalStockQty = Object.values(stockByItem).reduce((a, b) => a + b, 0);
  const lowStockItems = data.items.filter((it) => (stockByItem[it.id] || 0) < (it.minThreshold ?? 0));
  const tabletsAssigned = data.tablets.filter((t) => t.status === "Assigned").length;

  const byCategory = useMemo(() => {
    return data.categories.map((c) => ({
      name: c.name,
      qty: data.items.filter((i) => i.categoryId === c.id).reduce((sum, i) => sum + (stockByItem[i.id] || 0), 0),
    })).filter((c) => c.qty > 0);
  }, [data.categories, data.items, stockByItem]);

  const byWarehouse = useMemo(() => {
    return data.hospitals.map((w) => ({
      name: w.name,
      qty: data.stockLevels.filter((s) => s.hospitalId === w.id).reduce((sum, s) => sum + s.quantity, 0),
    })).filter((w) => w.qty > 0);
  }, [data.hospitals, data.stockLevels]);

  const COLORS = ["#0F6E56", "#185FA5", "#854F0B", "#993C1D", "#534AB7", "#3B6D11", "#72243E"];

  return (
    <div className="flex flex-col gap-6">
      <div>
        <h1 className="text-xl font-semibold text-slate-900">Dashboard</h1>
        <p className="text-sm text-slate-500">Program-wide overview of inventory, warehouses and tablet assets.</p>
      </div>

      <div className="grid grid-cols-2 gap-4 md:grid-cols-4">
        <StatCard label="Inventory items" value={totalItems} icon={Package} />
        <StatCard label="Total stock quantity" value={totalStockQty.toLocaleString()} icon={Boxes} />
        <StatCard label="Low stock alerts" value={lowStockItems.length} icon={AlertTriangle} tone={lowStockItems.length ? "red" : "slate"} onClick={() => setActiveTab("inventory")} />
        <StatCard label="Tablets assigned" value={`${tabletsAssigned} / ${data.tablets.length}`} icon={TabletIcon} onClick={() => setActiveTab("tablets")} />
      </div>

      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <h3 className="mb-3 text-sm font-semibold text-slate-800">Stock quantity by category</h3>
          {byCategory.length === 0 ? (
            <EmptyState icon={Package} title="No stock recorded yet" subtitle="Receive stock against an item to see category breakdown." />
          ) : (
            <ResponsiveContainer width="100%" height={260}>
              <BarChart data={byCategory} layout="vertical" margin={{ left: 10, right: 20 }}>
                <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#e2e8f0" />
                <XAxis type="number" tick={{ fontSize: 12 }} />
                <YAxis type="category" dataKey="name" tick={{ fontSize: 12 }} width={110} />
                <Tooltip />
                <Bar dataKey="qty" fill="#185FA5" radius={[0, 4, 4, 0]} />
              </BarChart>
            </ResponsiveContainer>
          )}
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <h3 className="mb-3 text-sm font-semibold text-slate-800">Stock distribution by warehouse</h3>
          {byWarehouse.length === 0 ? (
            <EmptyState icon={Building2} title="No stock recorded yet" />
          ) : (
            <ResponsiveContainer width="100%" height={260}>
              <PieChart>
                <Pie data={byWarehouse} dataKey="qty" nameKey="name" innerRadius={55} outerRadius={90} paddingAngle={2}>
                  {byWarehouse.map((_, i) => <Cell key={i} fill={COLORS[i % COLORS.length]} />)}
                </Pie>
                <Tooltip />
                <Legend wrapperStyle={{ fontSize: 12 }} />
              </PieChart>
            </ResponsiveContainer>
          )}
        </div>
      </div>

      <div className="rounded-lg border border-slate-200 bg-white p-4">
        <div className="mb-3 flex items-center justify-between">
          <h3 className="text-sm font-semibold text-slate-800">Low stock items</h3>
          {lowStockItems.length > 0 && <Badge tone="red">{lowStockItems.length} below threshold</Badge>}
        </div>
        {lowStockItems.length === 0 ? (
          <p className="py-6 text-center text-sm text-slate-400">All items are above their minimum threshold.</p>
        ) : (
          <table className="w-full min-w-[720px] text-sm">
            <thead>
              <tr className="border-b border-slate-200 text-left text-xs uppercase text-slate-400">
                <th className="py-2">Item</th><th>SKU</th><th>Current qty</th><th>Threshold</th>
              </tr>
            </thead>
            <tbody>
              {lowStockItems.map((it) => (
                <tr key={it.id} className="border-b border-slate-100 last:border-0">
                  <td className="py-2 font-medium text-slate-700">{it.name}</td>
                  <td className="text-slate-500">{it.sku}</td>
                  <td className="text-red-600 font-medium">{stockByItem[it.id] || 0}</td>
                  <td className="text-slate-500">{it.minThreshold}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}

function StatCard({ label, value, icon: Icon, tone = "slate", onClick }) {
  const tones = { slate: "text-slate-900", red: "text-red-600" };
  return (
    <button onClick={onClick} className={cx("flex flex-col gap-2 rounded-lg border border-slate-200 bg-white p-4 text-left", onClick && "hover:border-slate-300 cursor-pointer")}>
      <div className="flex items-center justify-between">
        <span className="text-xs font-medium text-slate-500">{label}</span>
        <Icon size={16} className="text-slate-400" />
      </div>
      <span className={cx("text-2xl font-semibold", tones[tone])}>{value}</span>
    </button>
  );
}

/* ---------------------------------------------------------------------- */
/* Toolbar (search)                                                        */
/* ---------------------------------------------------------------------- */

function Toolbar({ title, subtitle, search, setSearch, children }) {
  return (
    <div className="mb-4 flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
      <div>
        <h1 className="text-xl font-semibold text-slate-900">{title}</h1>
        {subtitle && <p className="text-sm text-slate-500">{subtitle}</p>}
      </div>
      <div className="flex flex-wrap items-center gap-2">
        {setSearch && (
          <div className="relative w-full sm:w-auto">
            <Search size={14} className="absolute left-2.5 top-2.5 text-slate-400" />
            <TextInput placeholder="Search..." value={search} onChange={(e) => setSearch(e.target.value)} className="w-full pl-8 sm:w-56" />
          </div>
        )}
        {children}
      </div>
    </div>
  );
}

/* ---------------------------------------------------------------------- */
/* Inventory Items Tab                                                     */
/* ---------------------------------------------------------------------- */

function InventoryTab({ data, update }) {
  const [search, setSearch] = useState("");
  const [categoryFilter, setCategoryFilter] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [editingItem, setEditingItem] = useState(null);
  const [txItem, setTxItem] = useState(null);
  const [expanded, setExpanded] = useState(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);

  const stockByItem = useMemo(() => {
    const map = {};
    data.stockLevels.forEach((s) => { map[s.itemId] = (map[s.itemId] || 0) + s.quantity; });
    return map;
  }, [data.stockLevels]);

  const filtered = data.items.filter((it) => {
    const matchesSearch = !search || [it.name, it.sku, it.itemCode, it.serialNumber].join(" ").toLowerCase().includes(search.toLowerCase());
    const matchesCat = !categoryFilter || it.categoryId === categoryFilter;
    return matchesSearch && matchesCat;
  });

  const categoryName = (id) => data.categories.find((c) => c.id === id)?.name || "-";

  function saveItem(item, openingStock, stockEdits) {
    update((prev) => {
      const exists = prev.items.some((i) => i.id === item.id);
      const items = exists ? prev.items.map((i) => (i.id === item.id ? item : i)) : [...prev.items, item];
      let stockLevels = [...prev.stockLevels];
      let transactions = [...prev.transactions];

      if (openingStock) {
        const idx = stockLevels.findIndex((s) => s.itemId === item.id && s.hospitalId === openingStock.warehouseId);
        if (idx >= 0) stockLevels[idx] = { ...stockLevels[idx], quantity: stockLevels[idx].quantity + openingStock.qty };
        else stockLevels.push({ id: uid("stk"), itemId: item.id, hospitalId: openingStock.warehouseId, quantity: openingStock.qty });
        transactions = [{
          id: uid("txn"), itemId: item.id, itemName: item.name, type: "RECEIVE",
          qty: openingStock.qty, fromHospitalId: null, toHospitalId: openingStock.warehouseId,
          date: todayISO(), remarks: "Opening stock recorded with item creation",
        }, ...transactions];
      }

      if (stockEdits) {
        Object.entries(stockEdits).forEach(([hospitalId, newQty]) => {
          const idx = stockLevels.findIndex((s) => s.itemId === item.id && s.hospitalId === hospitalId);
          const currentQty = idx >= 0 ? stockLevels[idx].quantity : 0;
          const delta = Number(newQty) - currentQty;
          if (delta === 0) return;
          if (idx >= 0) stockLevels[idx] = { ...stockLevels[idx], quantity: Number(newQty) };
          else stockLevels.push({ id: uid("stk"), itemId: item.id, hospitalId, quantity: Number(newQty) });
          transactions = [{
            id: uid("txn"), itemId: item.id, itemName: item.name, type: "ADJUST",
            qty: delta, fromHospitalId: null, toHospitalId: hospitalId,
            date: todayISO(), remarks: "Quantity edited directly from Inventory Items",
          }, ...transactions];
        });
      }

      return { ...prev, items, stockLevels, transactions };
    });
    setShowForm(false);
    setEditingItem(null);
  }

  function deleteItem(id) {
    update((prev) => ({
      ...prev,
      items: prev.items.filter((i) => i.id !== id),
      stockLevels: prev.stockLevels.filter((s) => s.itemId !== id),
    }));
  }

  function recordTransaction(tx) {
    update((prev) => {
      let stockLevels = [...prev.stockLevels];
      const applyDelta = (itemId, hospitalId, delta) => {
        const idx = stockLevels.findIndex((s) => s.itemId === itemId && s.hospitalId === hospitalId);
        if (idx >= 0) stockLevels[idx] = { ...stockLevels[idx], quantity: stockLevels[idx].quantity + delta };
        else stockLevels.push({ id: uid("stk"), itemId, hospitalId, quantity: delta });
      };

      if (tx.type === "TRANSFER") {
        applyDelta(tx.itemId, tx.fromHospitalId, -tx.qty);
        applyDelta(tx.itemId, tx.toHospitalId, tx.qty);
      } else if (tx.type === "ADJUST") {
        applyDelta(tx.itemId, tx.toHospitalId, tx.qty);
      } else if (["RECEIVE", "RETURN"].includes(tx.type)) {
        applyDelta(tx.itemId, tx.toHospitalId, tx.qty);
      } else {
        applyDelta(tx.itemId, tx.fromHospitalId, -tx.qty);
      }

      const record = { ...tx, id: uid("txn"), date: tx.date || todayISO() };
      return { ...prev, stockLevels, transactions: [record, ...prev.transactions] };
    });
    setTxItem(null);
  }

  return (
    <div>
      <Toolbar title="Inventory items" subtitle="Stock & supplies catalog (RDT kits, printers, scanners, etc). For individually tracked tablets/devices with IMEI, use the 'Tablet Assets' tab instead." search={search} setSearch={setSearch}>
        <Select value={categoryFilter} onChange={(e) => setCategoryFilter(e.target.value)} className="w-full sm:w-48">
          <option value="">All categories</option>
          {data.categories.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
        </Select>
        <Btn variant="primary" onClick={() => { setEditingItem(null); setShowForm(true); }}><Plus size={15} /> Add item</Btn>
      </Toolbar>

      {data.items.length === 0 ? (
        <EmptyState icon={Package} title="No items yet" subtitle="Add your first inventory item to get started." />
      ) : (
        <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
          <table className="w-full min-w-[720px] text-sm">
            <thead className="bg-slate-50 text-left text-xs uppercase text-slate-400">
              <tr>
                <th className="w-6 py-2.5 px-4"></th>
                <th className="py-2.5">Item</th><th>SKU / Code</th><th>Category</th><th>Unit</th>
                <th>Total qty</th><th className="text-right pr-4">Actions</th>
              </tr>
            </thead>
            <tbody>
              {filtered.map((it) => {
                const qty = stockByItem[it.id] || 0;
                const low = qty < (it.minThreshold ?? 0);
                const isOpen = expanded === it.id;
                return (
                  <Fragment key={it.id}>
                    <tr className="border-t border-slate-100 hover:bg-slate-50">
                      <td className="pl-4">
                        <button onClick={() => setExpanded(isOpen ? null : it.id)} className="text-slate-400 hover:text-slate-700">
                          <ChevronDown size={15} className={cx("transition-transform", isOpen && "rotate-180")} />
                        </button>
                      </td>
                      <td className="py-2.5">
                        <p className="font-medium text-slate-800">{it.name}</p>
                        {it.serialNumber && <p className="text-xs text-slate-400">S/N: {it.serialNumber}</p>}
                      </td>
                      <td className="text-slate-500">{it.sku} {it.itemCode && <span className="text-slate-300">/ {it.itemCode}</span>}</td>
                      <td><Badge>{categoryName(it.categoryId)}</Badge></td>
                      <td className="text-slate-500">{it.unit}</td>
                      <td className={cx("font-medium", low ? "text-red-600" : "text-slate-700")}>
                        {qty} {low && <AlertTriangle size={13} className="inline ml-1" />}
                      </td>
                      <td className="pr-4">
                        <div className="flex justify-end gap-1">
                          <Btn className="py-1 px-2 text-xs" onClick={() => setTxItem(it)}>Record txn</Btn>
                          <button title="Edit item" className="rounded p-1.5 text-slate-400 hover:bg-slate-200 hover:text-slate-700" onClick={() => { setEditingItem(it); setShowForm(true); }}><Pencil size={14} /></button>
                          <button title="Delete item" className="rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600" onClick={() => setConfirmDeleteId(it.id)}><Trash2 size={14} /></button>
                        </div>
                      </td>
                    </tr>
                    {isOpen && (
                      <tr className="bg-slate-50/70 border-t border-slate-100">
                        <td colSpan={7} className="px-4 py-3">
                          <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Stock by warehouse / hospital</p>
                          <div className="flex flex-wrap gap-2">
                            {data.hospitals.map((w) => {
                              const lvl = data.stockLevels.find((s) => s.itemId === it.id && s.hospitalId === w.id);
                              if (!lvl || lvl.quantity === 0) return null;
                              return <Badge key={w.id} tone="blue">{w.name}: {lvl.quantity}</Badge>;
                            })}
                            {qty === 0 && <span className="text-xs text-slate-400">No stock recorded anywhere yet.</span>}
                          </div>
                        </td>
                      </tr>
                    )}
                  </Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {showForm && (
        <ItemFormModal item={editingItem} categories={data.categories} units={data.units} hospitals={data.hospitals} stockLevels={data.stockLevels} onSave={saveItem} onClose={() => { setShowForm(false); setEditingItem(null); }} />
      )}
      {txItem && (
        <TransactionModal item={txItem} hospitals={data.hospitals} onSave={recordTransaction} onClose={() => setTxItem(null)} />
      )}
      {confirmDeleteId && (
        <ConfirmDialog
          message="Delete this item? Related stock levels will also be removed. This cannot be undone."
          onCancel={() => setConfirmDeleteId(null)}
          onConfirm={() => { deleteItem(confirmDeleteId); setConfirmDeleteId(null); }}
        />
      )}
    </div>
  );
}

function ItemFormModal({ item, categories, units, hospitals, stockLevels, onSave, onClose }) {
  const [form, setForm] = useState(item || {
    id: uid("item"), sku: "", itemCode: "", name: "", categoryId: categories[0]?.id || "",
    unit: units[0] || "", serialNumber: "", minThreshold: 0, image: "",
  });
  const [openingQty, setOpeningQty] = useState(0);
  const [openingWarehouseId, setOpeningWarehouseId] = useState(hospitals[0]?.id || "");
  const [showAdvanced, setShowAdvanced] = useState(false);
  const set = (k) => (e) => setForm((f) => ({ ...f, [k]: e.target.value }));
  const isNew = !item;

  const [stockEdits, setStockEdits] = useState(() => {
    if (isNew) return {};
    const map = {};
    hospitals.forEach((h) => {
      const lvl = (stockLevels || []).find((s) => s.itemId === item.id && s.hospitalId === h.id);
      map[h.id] = lvl ? lvl.quantity : 0;
    });
    return map;
  });
  const setStockFor = (hospitalId, val) => setStockEdits((prev) => ({ ...prev, [hospitalId]: val }));

  return (
    <Modal title={item ? "Edit item" : "Add inventory item"} onClose={onClose}>
      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
        <Field label="Item name" required className="col-span-2">
          <TextInput value={form.name} onChange={set("name")} placeholder="e.g. HCV RDT Kit" autoFocus />
        </Field>
        <Field label="Item code" required>
          <TextInput value={form.itemCode} onChange={set("itemCode")} placeholder="e.g. RDT-001" />
        </Field>
        <Field label="Category" required>
          <Select value={form.categoryId} onChange={set("categoryId")}>
            {categories.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
          </Select>
        </Field>
        <Field label="Unit" required className="col-span-2">
          <Select value={form.unit} onChange={set("unit")}>
            {units.map((u) => <option key={u} value={u}>{u}</option>)}
          </Select>
        </Field>
      </div>

      {isNew && (
        <div className="col-span-2 mt-3 rounded-md border border-slate-200 bg-slate-50 p-3">
          <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Opening stock (optional)</p>
          {hospitals.length === 0 ? (
            <p className="text-xs text-amber-600">No warehouse or hospital configured yet. Add one from "Hospitals & Warehouses" first, or leave this blank and use "Record txn" later.</p>
          ) : (
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <Field label="Quantity">
                <TextInput type="number" min={0} value={openingQty} onChange={(e) => setOpeningQty(Number(e.target.value))} />
              </Field>
              <Field label="Into warehouse / hospital">
                <Select value={openingWarehouseId} onChange={(e) => setOpeningWarehouseId(e.target.value)}>
                  {hospitals.map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
                </Select>
              </Field>
            </div>
          )}
        </div>
      )}

      {!isNew && (
        <div className="mt-3 rounded-md border border-slate-200 bg-slate-50 p-3">
          <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Stock by warehouse</p>
          {hospitals.length === 0 ? (
            <p className="text-xs text-amber-600">No warehouse or hospital configured yet.</p>
          ) : (
            <div className="flex flex-col gap-2 max-h-48 overflow-y-auto pr-1">
              {hospitals.map((h) => (
                <div key={h.id} className="flex items-center justify-between gap-3">
                  <span className="text-sm text-slate-700">{h.name}</span>
                  <TextInput
                    type="number" min={0} value={stockEdits[h.id] ?? 0}
                    onChange={(e) => setStockFor(h.id, Number(e.target.value))}
                    className="w-28 text-right"
                  />
                </div>
              ))}
            </div>
          )}
          <p className="mt-2 text-xs text-slate-400">Changing a number here directly adjusts stock and records an "Adjust Stock" transaction automatically.</p>
        </div>
      )}

      <button type="button" onClick={() => setShowAdvanced((v) => !v)} className="mt-3 flex items-center gap-1 text-xs font-medium text-slate-500 hover:text-slate-700">
        <ChevronDown size={13} className={cx("transition-transform", showAdvanced && "rotate-180")} />
        {showAdvanced ? "Hide" : "Show"} more fields (SKU, serial number, threshold, image)
      </button>

      {showAdvanced && (
        <div className="mt-2 grid grid-cols-2 gap-3 rounded-md border border-slate-200 p-3">
          <Field label="SKU">
            <TextInput value={form.sku} onChange={set("sku")} placeholder="Defaults to item code" />
          </Field>
          <Field label="Serial number">
            <TextInput value={form.serialNumber} onChange={set("serialNumber")} placeholder="If applicable" />
          </Field>
          <Field label="Minimum stock threshold">
            <TextInput type="number" min={0} value={form.minThreshold} onChange={(e) => setForm((f) => ({ ...f, minThreshold: Number(e.target.value) }))} />
          </Field>
          <Field label="Image URL">
            <TextInput value={form.image} onChange={set("image")} placeholder="https://..." />
          </Field>
        </div>
      )}

      <div className="mt-5 flex justify-end gap-2">
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn
          variant="primary"
          disabled={!form.name || !form.itemCode || !form.categoryId}
          onClick={() => onSave(
            { ...form, sku: form.sku || form.itemCode },
            isNew && openingQty > 0 ? { qty: openingQty, warehouseId: openingWarehouseId } : null,
            !isNew ? stockEdits : null
          )}
        >
          Save item
        </Btn>
      </div>
    </Modal>
  );
}

function TransactionModal({ item, hospitals, onSave, onClose }) {
  const [type, setType] = useState("RECEIVE");
  const [qty, setQty] = useState(1);
  const [fromHospitalId, setFromHospitalId] = useState(hospitals[0]?.id || "");
  const [toHospitalId, setToHospitalId] = useState(hospitals[0]?.id || "");
  const [date, setDate] = useState(todayISO());
  const [remarks, setRemarks] = useState("");

  const needsFrom = ["TRANSFER", "ISSUE", "DAMAGED", "LOST", "DISPOSED"].includes(type);
  const needsTo = ["TRANSFER", "RECEIVE", "RETURN", "ADJUST"].includes(type);

  return (
    <Modal title={`Record transaction - ${item.name}`} onClose={onClose}>
      {hospitals.length === 0 && (
        <div className="mb-3 rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-700">
          No warehouse or hospital configured yet. Add one from "Hospitals & Warehouses" before recording a transaction.
        </div>
      )}
      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
        <Field label="Transaction type" required className="col-span-2">
          <Select value={type} onChange={(e) => setType(e.target.value)}>
            {TX_TYPES.map((t) => <option key={t.id} value={t.id}>{t.label}</option>)}
          </Select>
        </Field>
        <Field label="Quantity" required>
          <TextInput type="number" min={1} value={qty} onChange={(e) => setQty(Number(e.target.value))} />
        </Field>
        <Field label="Date">
          <TextInput type="date" value={date} onChange={(e) => setDate(e.target.value)} />
        </Field>
        {needsFrom && (
          <Field label="From warehouse / hospital" required className="col-span-2">
            <Select value={fromHospitalId} onChange={(e) => setFromHospitalId(e.target.value)}>
              {hospitals.map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
            </Select>
          </Field>
        )}
        {needsTo && (
          <Field label="To warehouse / hospital" required className="col-span-2">
            <Select value={toHospitalId} onChange={(e) => setToHospitalId(e.target.value)}>
              {hospitals.map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
            </Select>
          </Field>
        )}
        <Field label="Remarks" className="col-span-2">
          <TextArea rows={2} value={remarks} onChange={(e) => setRemarks(e.target.value)} placeholder="Optional notes" />
        </Field>
      </div>
      <div className="mt-5 flex justify-end gap-2">
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn variant="primary" disabled={!qty || qty <= 0 || hospitals.length === 0} onClick={() => onSave({ itemId: item.id, itemName: item.name, type, qty: Number(qty), fromHospitalId: needsFrom ? fromHospitalId : null, toHospitalId: needsTo ? toHospitalId : null, date, remarks })}>
          Save transaction
        </Btn>
      </div>
    </Modal>
  );
}

/* ---------------------------------------------------------------------- */
/* Transactions Tab                                                        */
/* ---------------------------------------------------------------------- */

function TransactionsTab({ data }) {
  const [search, setSearch] = useState("");
  const [typeFilter, setTypeFilter] = useState("");

  const hospitalName = (id) => data.hospitals.find((h) => h.id === id)?.name || "-";

  const filtered = data.transactions.filter((tx) => {
    const matchesSearch = !search || tx.itemName.toLowerCase().includes(search.toLowerCase());
    const matchesType = !typeFilter || tx.type === typeFilter;
    return matchesSearch && matchesType;
  });

  return (
    <div>
      <Toolbar title="Stock transactions" subtitle="Full audit trail of every stock movement." search={search} setSearch={setSearch}>
        <Select value={typeFilter} onChange={(e) => setTypeFilter(e.target.value)} className="w-full sm:w-48">
          <option value="">All types</option>
          {TX_TYPES.map((t) => <option key={t.id} value={t.id}>{t.label}</option>)}
        </Select>
      </Toolbar>

      {filtered.length === 0 ? (
        <EmptyState icon={ArrowLeftRight} title="No transactions recorded" subtitle="Record a transaction from the Inventory Items tab." />
      ) : (
        <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
          <table className="w-full min-w-[720px] text-sm">
            <thead className="bg-slate-50 text-left text-xs uppercase text-slate-400">
              <tr><th className="py-2.5 pl-4">Date</th><th>Item</th><th>Type</th><th>Qty</th><th>From</th><th>To</th><th className="pr-4">Remarks</th></tr>
            </thead>
            <tbody>
              {filtered.map((tx) => {
                const meta = TX_TYPES.find((t) => t.id === tx.type);
                const Icon = meta?.icon || RefreshCcw;
                return (
                  <tr key={tx.id} className="border-t border-slate-100">
                    <td className="py-2.5 pl-4 text-slate-500">{fmtDate(tx.date)}</td>
                    <td className="font-medium text-slate-700">{tx.itemName}</td>
                    <td>
                      <span className="inline-flex items-center gap-1.5 text-xs font-medium" style={{ color: meta?.color }}>
                        <Icon size={14} /> {meta?.label}
                      </span>
                    </td>
                    <td className="text-slate-700">{tx.qty}</td>
                    <td className="text-slate-500">{tx.fromHospitalId ? hospitalName(tx.fromHospitalId) : "-"}</td>
                    <td className="text-slate-500">{tx.toHospitalId ? hospitalName(tx.toHospitalId) : "-"}</td>
                    <td className="pr-4 text-slate-400">{tx.remarks || "-"}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

/* ---------------------------------------------------------------------- */
/* Configurable fields (staff + hospital forms)                            */
/* ---------------------------------------------------------------------- */

const FIELD_TYPES = [
  { id: "text", label: "Text" }, { id: "phone", label: "Phone number" }, { id: "number", label: "Number" },
  { id: "date", label: "Date" }, { id: "textarea", label: "Long text" }, { id: "select", label: "Dropdown list" },
];
const OPTION_SOURCES = {
  designations: "Designations list", departments: "Departments list", hospitals: "Hospitals & warehouses",
  warehouseTypes: "Hospital / warehouse types", custom: "Custom list (type your own options)",
};

function fieldOptions(field, data) {
  if (field.source === "hospitals") return data.hospitals.map((h) => ({ value: h.id, label: h.name }));
  if (field.source === "custom") return (field.options || []).map((o) => ({ value: o, label: o }));
  return (data[field.source] || []).map((o) => ({ value: o, label: o }));
}
function fieldDisplay(field, record, data) {
  const v = record[field.key];
  if (v === undefined || v === null || v === "") return "-";
  if (field.type === "select" && field.source === "hospitals") return data.hospitals.find((h) => h.id === v)?.name || "-";
  return String(v);
}
function initialRecord(fields, data, base) {
  const rec = { ...base };
  fields.forEach((f) => {
    if (rec[f.key] === undefined) rec[f.key] = f.type === "select" && f.required ? (fieldOptions(f, data)[0]?.value ?? "") : "";
  });
  return rec;
}
const missingRequired = (fields, form) => fields.some((f) => f.required && String(form[f.key] ?? "").trim() === "");

function DynamicFields({ fields, form, setForm, data }) {
  return (
    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
      {fields.map((f) => {
        const val = form[f.key] ?? "";
        const on = (e) => setForm((prev) => ({ ...prev, [f.key]: e.target.value }));
        return (
          <Field key={f.id} label={f.label} required={f.required} className={f.type === "textarea" ? "sm:col-span-2" : ""}>
            {f.type === "select" ? (
              <Select value={val} onChange={on}>
                <option value="">Select...</option>
                {fieldOptions(f, data).map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
              </Select>
            ) : f.type === "textarea" ? (
              <TextArea rows={2} value={val} onChange={on} />
            ) : (
              <TextInput
                type={f.type === "phone" ? "tel" : f.type === "number" ? "number" : f.type === "date" ? "date" : "text"}
                inputMode={f.type === "phone" ? "tel" : undefined}
                placeholder={f.type === "phone" ? "03XX-XXXXXXX" : ""}
                value={val} onChange={on}
              />
            )}
          </Field>
        );
      })}
    </div>
  );
}

function FieldBuilder({ title, description, fields, onChange, sources }) {
  const [confirmId, setConfirmId] = useState(null);
  const set = (id, patch) => onChange(fields.map((f) => (f.id === id ? { ...f, ...patch } : f)));
  const move = (i, d) => {
    const j = i + d;
    if (j < 0 || j >= fields.length) return;
    const a = [...fields]; [a[i], a[j]] = [a[j], a[i]]; onChange(a);
  };
  const add = () => onChange([...fields, { id: uid("fld"), key: `cf_${Date.now().toString(36)}`, label: "New field", type: "text", required: false, showInTable: false }]);
  return (
    <div className="rounded-lg border border-slate-200 bg-white p-4">
      <div className="mb-3 flex flex-wrap items-start justify-between gap-2">
        <div>
          <h4 className="text-sm font-semibold text-slate-800">{title} <span className="font-normal text-slate-400">({fields.length})</span></h4>
          <p className="text-xs text-slate-400">{description}</p>
        </div>
        <Btn type="button" variant="primary" onClick={add}><Plus size={15} /> Add field</Btn>
      </div>
      <div className="flex flex-col gap-2">
        {fields.map((f, i) => (
          <div key={f.id} className="rounded-md border border-slate-200 bg-slate-50 p-3">
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-[2fr_1fr]">
              <Field label="Field label"><TextInput value={f.label} onChange={(e) => set(f.id, { label: e.target.value })} /></Field>
              <Field label="Field type">
                <Select value={f.type} disabled={f.locked && f.type === "select"} onChange={(e) => set(f.id, { type: e.target.value, source: e.target.value === "select" ? (f.source || sources[0]) : undefined })}>
                  {FIELD_TYPES.filter((ft) => !f.locked || ft.id === f.type).map((ft) => <option key={ft.id} value={ft.id}>{ft.label}</option>)}
                </Select>
              </Field>
            </div>
            {f.type === "select" && !f.locked && (
              <div className="mt-2 grid grid-cols-1 gap-2 sm:grid-cols-2">
                <Field label="Dropdown options come from">
                  <Select value={f.source || sources[0]} onChange={(e) => set(f.id, { source: e.target.value })}>
                    {sources.map((s) => <option key={s} value={s}>{OPTION_SOURCES[s]}</option>)}
                  </Select>
                </Field>
                {f.source === "custom" && (
                  <Field label="Options (comma separated)">
                    <TextInput value={(f.options || []).join(", ")} onChange={(e) => set(f.id, { options: e.target.value.split(",").map((x) => x.trim()).filter(Boolean) })} />
                  </Field>
                )}
              </div>
            )}
            <div className="mt-2 flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-4 text-sm text-slate-700">
                <label className="flex items-center gap-1.5"><input type="checkbox" className="h-4 w-4" checked={!!f.required} disabled={f.locked} onChange={(e) => set(f.id, { required: e.target.checked })} /> Required</label>
                <label className="flex items-center gap-1.5"><input type="checkbox" className="h-4 w-4" checked={!!f.showInTable} onChange={(e) => set(f.id, { showInTable: e.target.checked })} /> Show in list</label>
                {f.locked && <span className="text-[11px] text-slate-400">Core field - can be renamed but not removed</span>}
              </div>
              <div className="flex gap-1">
                <button type="button" disabled={i === 0} onClick={() => move(i, -1)} className="rounded p-1.5 text-slate-500 hover:bg-slate-200 disabled:opacity-30" aria-label="Move up"><ChevronDown size={15} className="rotate-180" /></button>
                <button type="button" disabled={i === fields.length - 1} onClick={() => move(i, 1)} className="rounded p-1.5 text-slate-500 hover:bg-slate-200 disabled:opacity-30" aria-label="Move down"><ChevronDown size={15} /></button>
                <button type="button" disabled={f.locked} onClick={() => setConfirmId(f.id)} className="rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600 disabled:opacity-30" aria-label="Delete field"><Trash2 size={15} /></button>
              </div>
            </div>
          </div>
        ))}
      </div>
      {confirmId && (
        <ConfirmDialog
          message="Remove this field from the form? Values already saved stay in the database but will no longer be shown."
          confirmLabel="Remove field"
          onCancel={() => setConfirmId(null)}
          onConfirm={() => { onChange(fields.filter((f) => f.id !== confirmId)); setConfirmId(null); }}
        />
      )}
    </div>
  );
}

/* ---------------------------------------------------------------------- */
/* Warehouses / Hospitals Tab                                              */
/* ---------------------------------------------------------------------- */

function WarehousesTab({ data, update }) {
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);
  const fields = data.hospitalFields || [];
  const types = data.warehouseTypes || [];
  const typeTones = ["blue", "amber", "green", "slate", "red"];
  const extraFields = fields.filter((f) => f.key !== "name" && f.key !== "type");

  function save(w) {
    update((prev) => {
      const exists = prev.hospitals.some((h) => h.id === w.id);
      return { ...prev, hospitals: exists ? prev.hospitals.map((h) => (h.id === w.id ? w : h)) : [...prev.hospitals, w] };
    });
    setShowForm(false); setEditing(null);
  }

  function remove(id) {
    update((prev) => ({ ...prev, hospitals: prev.hospitals.filter((h) => h.id !== id) }));
  }

  return (
    <div>
      <Toolbar title="Hospitals & warehouses" subtitle="Configure locations. Form fields and location types can be changed from Admin Settings.">
        <Btn variant="primary" onClick={() => { setEditing(null); setShowForm(true); }}><Plus size={15} /> Add location</Btn>
      </Toolbar>

      {data.hospitals.length === 0 ? (
        <EmptyState icon={Building2} title="No warehouses or hospitals configured" />
      ) : (
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
          {data.hospitals.map((w) => {
            const ti = types.indexOf(w.type);
            return (
              <div key={w.id} className="rounded-lg border border-slate-200 bg-white p-4">
                <div className="mb-2 flex items-start justify-between">
                  <Badge tone={typeTones[(ti < 0 ? 3 : ti) % typeTones.length]}>{w.type || "-"}</Badge>
                  <div className="flex gap-1">
                    <button title="Edit" className="rounded p-1.5 text-slate-400 hover:bg-slate-200 hover:text-slate-700" onClick={() => { setEditing(w); setShowForm(true); }}><Pencil size={14} /></button>
                    <button title="Delete" className="rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600" onClick={() => setConfirmDeleteId(w.id)}><Trash2 size={14} /></button>
                  </div>
                </div>
                <p className="font-medium text-slate-800">{w.name}</p>
                <dl className="mt-1 grid grid-cols-[auto_1fr] gap-x-2 gap-y-0.5 text-xs">
                  {extraFields.filter((f) => w[f.key]).map((f) => (
                    <Fragment key={f.id}><dt className="text-slate-400">{f.label}</dt><dd className="text-slate-600">{fieldDisplay(f, w, data)}</dd></Fragment>
                  ))}
                </dl>
              </div>
            );
          })}
        </div>
      )}

      {showForm && <WarehouseFormModal warehouse={editing} data={data} onSave={save} onClose={() => { setShowForm(false); setEditing(null); }} />}
      {confirmDeleteId && (
        <ConfirmDialog
          message="Delete this warehouse / hospital? This cannot be undone."
          onCancel={() => setConfirmDeleteId(null)}
          onConfirm={() => { remove(confirmDeleteId); setConfirmDeleteId(null); }}
        />
      )}
    </div>
  );
}

function WarehouseFormModal({ warehouse, data, onSave, onClose }) {
  const fields = data.hospitalFields || [];
  const [form, setForm] = useState(() => initialRecord(fields, data, warehouse || { id: uid("wh") }));
  return (
    <Modal title={warehouse ? "Edit location" : "Add warehouse / hospital"} onClose={onClose}>
      <DynamicFields fields={fields} form={form} setForm={setForm} data={data} />
      <div className="mt-5 flex justify-end gap-2">
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn variant="primary" disabled={missingRequired(fields, form)} onClick={() => onSave(form)}>Save</Btn>
      </div>
    </Modal>
  );
}

/* ---------------------------------------------------------------------- */
/* Tablets Tab - includes Device Handover / Takeover custody workflow      */
/* ---------------------------------------------------------------------- */

const CUSTODY_TYPES = {
  TAKEOVER_SOURCE: { label: "Takeover (from source)", icon: Inbox, color: "#0F6E56", tone: "green" },
  HANDOVER: { label: "Handover (to hospital)", icon: Send, color: "#185FA5", tone: "blue" },
  TAKEOVER_HOSPITAL: { label: "Takeover (from hospital)", icon: ClipboardCheck, color: "#854F0B", tone: "amber" },
  REPLACED_OUT: { label: "Replaced - removed from hospital", icon: RefreshCcw, color: "#A32D2D", tone: "red" },
  REPLACED_IN: { label: "Replaced - issued to hospital", icon: RefreshCcw, color: "#0F6E56", tone: "green" },
  ADDED: { label: "Record created", icon: Plus, color: "#5F5E5A", tone: "slate" },
  EDITED: { label: "Details edited", icon: Pencil, color: "#5F5E5A", tone: "slate" },
};

function custodyMeta(type) {
  return CUSTODY_TYPES[type] || { label: type || "Event", icon: History, color: "#5F5E5A", tone: "slate" };
}

function TabletsTab({ data, update }) {
  const [view, setView] = useState("devices"); // 'devices' | 'log'
  const [search, setSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState(null);
  const [takeoverSourceTablet, setTakeoverSourceTablet] = useState(null); // null=closed, {} = new device, obj = existing
  const [handoverTablet, setHandoverTablet] = useState(null);
  const [takeoverHospitalTablet, setTakeoverHospitalTablet] = useState(null);
  const [showLetterModal, setShowLetterModal] = useState(false);
  const [showReplacementModal, setShowReplacementModal] = useState(false);
  const [expanded, setExpanded] = useState(null);
  const [importSummary, setImportSummary] = useState(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);
  const [selectedForHandover, setSelectedForHandover] = useState(new Set());
  const [statusFilter, setStatusFilter] = useState("");
  const [locationFilter, setLocationFilter] = useState("");
  const [tagFilter, setTagFilter] = useState("");
  const [nadraFilter, setNadraFilter] = useState("");
  const [sortBy, setSortBy] = useState("newest");
  const [notice, setNotice] = useState(null); // {text, tone}
  const [flashId, setFlashId] = useState(null);
  const [commentAuthor, setCommentAuthor] = useState("");
  const [confirmDeleteComment, setConfirmDeleteComment] = useState(null); // {tabletId, commentId}
  const fileInputRef = useRef(null);

  useEffect(() => {
    if (!flashId) return;
    const tm = setTimeout(() => setFlashId(null), 6000);
    return () => clearTimeout(tm);
  }, [flashId]);
  useEffect(() => {
    if (!notice) return;
    const tm = setTimeout(() => setNotice(null), 9000);
    return () => clearTimeout(tm);
  }, [notice]);

  const toggleSelectForHandover = (id) => setSelectedForHandover((prev) => {
    const next = new Set(prev);
    if (next.has(id)) next.delete(id); else next.add(id);
    return next;
  });

  const hospitalName = (id) => data.hospitals.find((h) => h.id === id)?.name || "-";
  const staffName = (id) => data.staff.find((s) => s.id === id)?.name || "-";

  const hasActiveFilters = !!(search || statusFilter || locationFilter || tagFilter || nadraFilter);
  const resetFilters = () => { setSearch(""); setStatusFilter(""); setLocationFilter(""); setTagFilter(""); setNadraFilter(""); };

  // After a device is added/updated: clear filters, show newest first, highlight it and tell the user.
  const announceAdded = (id, serial, wasExisting = false) => {
    resetFilters();
    setSortBy(wasExisting ? "updated" : "newest");
    setView("devices");
    setFlashId(id);
    setNotice({ tone: "ok", text: wasExisting ? `Device ${serial} updated - shown at the top of the list.` : `Device ${serial} added - shown at the top of the list with a "New" tag.` });
  };

  const statusCounts = useMemo(() => {
    const c = {};
    data.tablets.forEach((t) => { c[t.status] = (c[t.status] || 0) + 1; });
    return c;
  }, [data.tablets]);

  const usedTags = useMemo(() => {
    let all = [];
    data.tablets.forEach((t) => { all = mergeTags(all, t.tags || []); });
    return all.sort((a, b) => a.localeCompare(b));
  }, [data.tablets]);

  const locationOptions = useMemo(() => {
    const counts = {};
    data.tablets.forEach((t) => { if (t.currentHospitalId) counts[t.currentHospitalId] = (counts[t.currentHospitalId] || 0) + 1; });
    return data.hospitals.filter((h) => counts[h.id]).map((h) => ({ id: h.id, name: h.name, count: counts[h.id] }));
  }, [data.tablets, data.hospitals]);

  const filtered = useMemo(() => {
    let list = data.tablets.map((t, idx) => ({ t, idx }));
    if (statusFilter) list = list.filter(({ t }) => t.status === statusFilter);
    if (locationFilter) list = list.filter(({ t }) => t.currentHospitalId === locationFilter);
    if (tagFilter) list = list.filter(({ t }) => (t.tags || []).some((x) => sameTag(x, tagFilter)));
    if (nadraFilter) list = list.filter(({ t }) => (nadraFilter === "yes" ? !!t.nadraInstalled : !t.nadraInstalled));
    const q = search.trim();
    if (q) {
      const byEnd = isDigitQuery(q) ? list.filter(({ t }) => endsWithDigits(t, q)) : [];
      list = byEnd.length ? byEnd : list.filter(({ t }) => matchesQuery(deviceHaystack(t, data.hospitals, data.staff), q));
    }
    const created = (t) => (t.createdAt ? new Date(t.createdAt).getTime() : 0);
    const lastActivity = (t) => {
      const h = t.history && t.history[0];
      const v = (h && (h.ts || h.date)) || t.createdAt;
      return v ? new Date(v).getTime() : 0;
    };
    list.sort((a, b) => {
      if (sortBy === "oldest") return (created(a.t) - created(b.t)) || (a.idx - b.idx);
      if (sortBy === "updated") return (lastActivity(b.t) - lastActivity(a.t)) || (b.idx - a.idx);
      if (sortBy === "serial") return String(a.t.serialNumber).localeCompare(String(b.t.serialNumber), undefined, { numeric: true });
      return (created(b.t) - created(a.t)) || (b.idx - a.idx); // newest first
    });
    return list.map(({ t }) => t);
  }, [data.tablets, data.hospitals, data.staff, search, statusFilter, locationFilter, tagFilter, nadraFilter, sortBy]);

  // ---- Comments & tags on a device ----
  const addTagToDevice = (id, tag) => update((prev) => ({
    ...prev,
    tablets: prev.tablets.map((t) => (t.id === id ? { ...t, tags: mergeTags(t.tags || [], [tag.trim().replace(/^#/, "")]) } : t)),
  }));
  const removeTagFromDevice = (id, tag) => update((prev) => ({
    ...prev,
    tablets: prev.tablets.map((t) => (t.id === id ? { ...t, tags: (t.tags || []).filter((x) => !sameTag(x, tag)) } : t)),
  }));
  const addCommentToDevice = (id, { text, author, tags }) => update((prev) => ({
    ...prev,
    tablets: prev.tablets.map((t) => (t.id !== id ? t : {
      ...t,
      tags: mergeTags(t.tags || [], tags),
      comments: [{ id: uid("cmt"), text: text.trim(), author: (author || "").trim(), tags, ts: nowISO() }, ...(t.comments || [])],
    })),
  }));
  const deleteCommentFromDevice = (id, commentId) => update((prev) => ({
    ...prev,
    tablets: prev.tablets.map((t) => (t.id !== id ? t : { ...t, comments: (t.comments || []).filter((c) => c.id !== commentId) })),
  }));
  const tagSuggestions = mergeTags(usedTags, TAG_PRESETS).concat((data.handoverOfficers || []).map((o) => `@${o.name}`));
  const authorSuggestions = (data.handoverOfficers || []).map((o) => o.name);

  // Import devices in bulk from an Excel/CSV file: IMEI, App Installed, Status, Hospital Name, Handed Over To Person
  function processImportRows(rows) {
    const warnings = [];
    let created = 0, updated = 0;
    const importStart = Date.now();

    const KNOWN_FIELD_ALIASES = {
      imei: ["imei", "imei no", "imei number", "imei/serial no", "serial number", "serial no", "serial", "device serial"],
      appInstalled: ["app installed", "nadra app", "nadra app installed", "app"],
      status: ["status", "device status", "condition"],
      hospitalName: ["hospital name", "hospital", "facility", "facility name"],
      handedTo: ["handed over to person", "handed over to", "handed to", "assigned staff", "assigned to", "taken over by", "person"],
    };

    update((prev) => {
      let tablets = [...prev.tablets];
      rows.forEach((row, idx) => {
        const rowKeys = Object.keys(row);
        const consumedKeys = new Set();

        // Exact (normalized) match first, then fuzzy "contains" match as a fallback.
        const findKey = (aliases) => {
          let found = rowKeys.find((rk) => aliases.includes(rk.trim().toLowerCase()));
          if (!found) found = rowKeys.find((rk) => aliases.some((a) => rk.trim().toLowerCase().includes(a)));
          return found;
        };
        const get = (fieldKey) => {
          const found = findKey(KNOWN_FIELD_ALIASES[fieldKey]);
          if (!found) return "";
          consumedKeys.add(found);
          const val = row[found];
          return val === undefined || val === null ? "" : String(val).trim();
        };

        const imei = get("imei");
        if (!imei) { warnings.push(`Row ${idx + 2}: missing IMEI/Serial column value - skipped.`); return; }

        const appInstalledRaw = get("appInstalled").toLowerCase();
        const nadraInstalled = ["yes", "true", "installed", "1", "y"].includes(appInstalledRaw);
        const statusRaw = get("status");
        const hospitalNameRaw = get("hospitalName");
        const handedToRaw = get("handedTo");

        const hospital = hospitalNameRaw ? prev.hospitals.find((h) => h.name.toLowerCase() === hospitalNameRaw.toLowerCase()) : null;
        if (hospitalNameRaw && !hospital) warnings.push(`Row ${idx + 2}: hospital "${hospitalNameRaw}" not found - left unassigned.`);

        let assignedStaffId = null, assignedStaffName = null;
        if (handedToRaw) {
          const matchedStaff = prev.staff.find((s) => s.name.toLowerCase() === handedToRaw.toLowerCase() && (!hospital || s.hospitalId === hospital.id));
          if (matchedStaff) assignedStaffId = matchedStaff.id; else assignedStaffName = handedToRaw;
        }

        const validStatus = TABLET_STATUSES.find((s) => s.toLowerCase() === statusRaw.toLowerCase());
        const status = validStatus || (handedToRaw ? "Assigned" : "In Stock");

        // Anything in the sheet that wasn't one of the 5 known columns is preserved, not dropped.
        const customFields = {};
        rowKeys.forEach((k) => {
          if (consumedKeys.has(k)) return;
          const val = row[k];
          if (val !== undefined && val !== null && String(val).trim() !== "") customFields[k.trim()] = String(val).trim();
        });

        const existingIdx = tablets.findIndex((t) => t.serialNumber.trim().toLowerCase() === imei.toLowerCase());
        const extraNote = Object.keys(customFields).length ? ` Extra columns: ${Object.entries(customFields).map(([k, v]) => `${k}=${v}`).join(", ")}.` : "";
        const historyEntry = {
          date: todayISO(), ts: nowISO(), type: existingIdx >= 0 ? "EDITED" : "ADDED",
          detail: `Imported from Excel.${hospital ? ` Hospital: ${hospital.name}.` : ""}${handedToRaw ? ` Handed to: ${handedToRaw}.` : ""} Status: ${status}.${extraNote}`,
        };

        if (existingIdx >= 0) {
          tablets[existingIdx] = {
            ...tablets[existingIdx], nadraInstalled, status,
            currentHospitalId: hospital?.id || tablets[existingIdx].currentHospitalId,
            assignedStaffId, assignedStaffName,
            customFields: { ...(tablets[existingIdx].customFields || {}), ...customFields },
            history: [historyEntry, ...(tablets[existingIdx].history || [])],
          };
          updated++;
        } else {
          tablets.push({
            id: uid("tab"), serialNumber: imei, model: "IVAS Tablet", createdAt: new Date(importStart - idx).toISOString(), tags: [], comments: [],
            currentHospitalId: hospital?.id || "", assignedStaffId, assignedStaffName,
            nadraInstalled, batteryHealth: 100, status, remarks: "", customFields, history: [historyEntry],
          });
          created++;
        }
      });
      return { ...prev, tablets };
    });
    setImportSummary({ created, updated, warnings });
    resetFilters(); setSortBy("newest"); setView("devices");
  }

  async function handleImportFile(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
      if (rows.length === 0) { setImportSummary({ created: 0, updated: 0, warnings: ["The file has no data rows."] }); return; }
      processImportRows(rows);
    } catch (err) {
      setImportSummary({ created: 0, updated: 0, warnings: ["Could not read this file. Please upload a valid .xlsx, .xls, or .csv file."] });
    } finally {
      e.target.value = "";
    }
  }

  function save(t) {
    const isNewDevice = !data.tablets.some((x) => x.id === t.id);
    if (isNewDevice) {
      const dup = data.tablets.find((x) => String(x.serialNumber).trim().toLowerCase() === String(t.serialNumber).trim().toLowerCase());
      if (dup) {
        setShowForm(false); setEditing(null);
        resetFilters(); setSearch(dup.serialNumber); setView("devices"); setFlashId(dup.id); setExpanded(dup.id);
        setNotice({ tone: "warn", text: `A device with IMEI/serial ${dup.serialNumber} already exists - it is shown below. No duplicate was created.` });
        return;
      }
    }
    update((prev) => {
      const exists = prev.tablets.some((x) => x.id === t.id);
      const history = exists
        ? [{ date: todayISO(), ts: nowISO(), type: "EDITED", detail: "Device details updated" }, ...(t.history || [])]
        : [{ date: todayISO(), ts: nowISO(), type: "ADDED", detail: "Device record created" }];
      return {
        ...prev,
        tablets: exists
          ? prev.tablets.map((x) => (x.id === t.id ? { ...t, history } : x))
          : [...prev.tablets, { ...t, createdAt: nowISO(), comments: [], history }],
      };
    });
    setShowForm(false); setEditing(null);
    if (isNewDevice) announceAdded(t.id, t.serialNumber);
  }

  function remove(id) {
    update((prev) => ({ ...prev, tablets: prev.tablets.filter((x) => x.id !== id) }));
  }

  // Takeover from an external source (e.g. DHO office) into a warehouse, with inspection
  function takeoverFromSource(payload) {
    const newId = uid("tab");
    update((prev) => {
      const conditionOk = payload.overallCondition !== "Damaged";
      const historyEntry = {
        date: payload.date, ts: nowISO(), type: "TAKEOVER_SOURCE",
        detail: `Received from ${payload.source}${payload.receivedBy ? ` by ${payload.receivedBy}` : ""} into ${hospitalName(payload.warehouseId)}. Condition: ${payload.overallCondition}. Checklist passed: ${payload.checklist.filter(Boolean).length}/${payload.checklistLabels.length}.${payload.remarks ? " Remarks: " + payload.remarks : ""}`,
      };
      const existing = prev.tablets.find((t) => t.id === payload.tabletId);
      if (existing) {
        return {
          ...prev,
          tablets: prev.tablets.map((t) => t.id !== payload.tabletId ? t : {
            ...t, currentHospitalId: payload.warehouseId, assignedStaffId: null,
            status: conditionOk ? "In Stock" : "Damaged",
            history: [historyEntry, ...(t.history || [])],
          }),
        };
      }
      const newTablet = {
        id: newId, serialNumber: payload.serialNumber, model: payload.model, createdAt: nowISO(), tags: [], comments: [],
        currentHospitalId: payload.warehouseId, assignedStaffId: null,
        nadraInstalled: false, batteryHealth: payload.batteryHealth || 100,
        status: conditionOk ? "In Stock" : "Damaged", remarks: payload.remarks,
        history: [historyEntry],
      };
      return { ...prev, tablets: [...prev.tablets, newTablet] };
    });
    setTakeoverSourceTablet(null);
    announceAdded(payload.tabletId || newId, payload.serialNumber, !!payload.tabletId);
  }

  // Handover: dispatch a device from warehouse to a hospital + staff member
  function handover(tablet, payload) {
    update((prev) => ({
      ...prev,
      tablets: prev.tablets.map((t) => t.id !== tablet.id ? t : {
        ...t, currentHospitalId: payload.hospitalId, assignedStaffId: payload.staffId, status: "Assigned",
        history: [{
          date: payload.date, ts: nowISO(), type: "HANDOVER",
          detail: `Handed over to ${hospitalName(payload.hospitalId)} / ${staffName(payload.staffId)}${payload.handedOverBy ? ` by ${payload.handedOverBy}` : ""}. Condition: ${payload.condition}. Accessories given: ${payload.accessories.join(", ") || "None"}.${payload.remarks ? " Remarks: " + payload.remarks : ""}`,
        }, ...(t.history || [])],
      }),
    }));
    setHandoverTablet(null);
  }

  // Takeover from hospital: device returns from hospital back into custody
  function takeoverFromHospital(tablet, payload) {
    update((prev) => ({
      ...prev,
      tablets: prev.tablets.map((t) => t.id !== tablet.id ? t : {
        ...t, assignedStaffId: null, status: payload.condition === "Damaged" ? "Damaged" : "In Stock",
        remarks: payload.remarks,
        history: [{
          date: payload.date, ts: nowISO(), type: "TAKEOVER_HOSPITAL",
          detail: `Taken over from ${hospitalName(t.currentHospitalId)}${payload.receivedBy ? ` by ${payload.receivedBy}` : ""}. Condition: ${payload.condition}. Accessories returned: ${payload.accessories.join(", ") || "None"}.${payload.inspectionNotes ? " Inspection: " + payload.inspectionNotes : ""}${payload.remarks ? " Remarks: " + payload.remarks : ""}`,
        }, ...(t.history || [])],
      }),
    }));
    setTakeoverHospitalTablet(null);
  }

  // Batch handover via a formal handover letter (multiple devices, one signed document)
  function handoverViaLetter(letter) {
    update((prev) => {
      const tablets = prev.tablets.map((t) => {
        const row = letter.rows.find((r) => r.tabletId === t.id);
        if (!row) return t;
        return {
          ...t, currentHospitalId: letter.hospitalId, assignedStaffId: letter.takenOverStaffId || null,
          assignedStaffName: letter.takenOverStaffId ? null : letter.takenOverName, status: "Assigned",
          history: [{
            date: row.date, ts: nowISO(), type: "HANDOVER",
            detail: `Handed over to ${hospitalName(letter.hospitalId)} / ${letter.takenOverName}${letter.takenOverDesignation ? ` (${letter.takenOverDesignation})` : ""} by ${letter.handingOverName}${letter.handingOverDesignation ? ` (${letter.handingOverDesignation})` : ""}. Counter: ${row.counter || "-"}. Status: ${row.status || "-"}.${letter.refNo ? ` Ref: ${letter.refNo}.` : ""}`,
          }, ...(t.history || [])],
        };
      });

      // Barcode rolls: matched/created by serial number, marked Assigned to the hospital
      let barcodeRolls = [...prev.barcodeRolls];
      (letter.barcodeRows || []).forEach((row) => {
        const serial = (row.serialNumber || "").trim();
        if (!serial) return;
        const idx = barcodeRolls.findIndex((b) => b.serialNumber.trim().toLowerCase() === serial.toLowerCase());
        const historyEntry = {
          date: row.date, ts: nowISO(), type: "HANDOVER",
          detail: `Handed over to ${hospitalName(letter.hospitalId)} / ${letter.takenOverName} by ${letter.handingOverName}. Counter: ${row.counter || "-"}. Status: ${row.status || "-"}.${letter.refNo ? ` Ref: ${letter.refNo}.` : ""}`,
        };
        if (idx >= 0) {
          barcodeRolls[idx] = {
            ...barcodeRolls[idx], currentHospitalId: letter.hospitalId, status: "Assigned",
            assignedStaffId: letter.takenOverStaffId || null, assignedStaffName: letter.takenOverStaffId ? null : letter.takenOverName,
            history: [historyEntry, ...(barcodeRolls[idx].history || [])],
          };
        } else {
          barcodeRolls.push({
            id: uid("bcr"), serialNumber: serial, status: "Assigned",
            currentHospitalId: letter.hospitalId, assignedStaffId: letter.takenOverStaffId || null,
            assignedStaffName: letter.takenOverStaffId ? null : letter.takenOverName,
            history: [historyEntry],
          });
        }
      });

      // RDT kit boxes: move stock from the issuing warehouse to the hospital, logged as a Transfer
      let stockLevels = [...prev.stockLevels];
      let transactions = [...prev.transactions];
      const applyDelta = (itemId, hospitalId, delta) => {
        const idx = stockLevels.findIndex((s) => s.itemId === itemId && s.hospitalId === hospitalId);
        if (idx >= 0) stockLevels[idx] = { ...stockLevels[idx], quantity: stockLevels[idx].quantity + delta };
        else stockLevels.push({ id: uid("stk"), itemId, hospitalId, quantity: delta });
      };
      (letter.kitRows || []).forEach((row) => {
        if (!row.itemId || !row.boxes) return;
        const item = prev.items.find((i) => i.id === row.itemId);
        const qty = Number(row.boxes);
        if (letter.issuingWarehouseId) applyDelta(row.itemId, letter.issuingWarehouseId, -qty);
        applyDelta(row.itemId, letter.hospitalId, qty);
        transactions = [{
          id: uid("txn"), itemId: row.itemId, itemName: item?.name || "RDT Kits", type: "TRANSFER",
          qty, fromHospitalId: letter.issuingWarehouseId || null, toHospitalId: letter.hospitalId,
          date: row.date, remarks: `Handed over via handover letter${letter.refNo ? ` (Ref: ${letter.refNo})` : ""} to ${letter.takenOverName}.`,
        }, ...transactions];
      });

      return { ...prev, tablets, barcodeRolls, stockLevels, transactions };
    });
  }

  // Batch device replacement via a formal replacement letter (old device swapped for new device)
  function replaceViaLetter(letter) {
    update((prev) => ({
      ...prev,
      tablets: prev.tablets.map((t) => {
        const asOld = letter.rows.find((r) => r.oldTabletId === t.id);
        const asNew = letter.rows.find((r) => r.newTabletId === t.id);
        const newSerial = (id) => prev.tablets.find((x) => x.id === id)?.serialNumber || "-";

        if (asOld) {
          return {
            ...t, status: asOld.oldStatus || "Damaged", assignedStaffId: null, assignedStaffName: null,
            history: [{
              date: asOld.date, ts: nowISO(), type: "REPLACED_OUT",
              detail: `Replaced with new device IMEI ${newSerial(asOld.newTabletId)} at ${hospitalName(letter.hospitalId)}. Reason: ${asOld.reason || "-"}. Processed by ${letter.handingOverName}.${letter.refNo ? ` Ref: ${letter.refNo}.` : ""}`,
            }, ...(t.history || [])],
          };
        }
        if (asNew) {
          return {
            ...t, currentHospitalId: letter.hospitalId, assignedStaffId: letter.takenOverStaffId || null,
            assignedStaffName: letter.takenOverStaffId ? null : letter.takenOverName, status: "Assigned",
            history: [{
              date: asNew.date, ts: nowISO(), type: "REPLACED_IN",
              detail: `Issued to ${hospitalName(letter.hospitalId)} / ${letter.takenOverName} replacing old device IMEI ${newSerial(asNew.oldTabletId)}. Reason: ${asNew.reason || "-"}. Counter: ${asNew.counter || "-"}.${letter.refNo ? ` Ref: ${letter.refNo}.` : ""}`,
            }, ...(t.history || [])],
          };
        }
        return t;
      }),
    }));
  }

  const staffLabel = (t) => t.assignedStaffId ? staffName(t.assignedStaffId) : (t.assignedStaffName || "-");

  const allLogEntries = useMemo(() => {
    const rows = [];
    data.tablets.forEach((t) => (t.history || []).forEach((h) => rows.push({ ...h, tablet: t })));
    return rows.sort((a, b) => String(b.ts || b.date).localeCompare(String(a.ts || a.date)));
  }, [data.tablets]);

  const renderExpanded = (t) => (
<div className="grid grid-cols-1 gap-5 lg:grid-cols-2">
                              <DeviceNotesPanel
                                tablet={t} tagSuggestions={tagSuggestions} authorSuggestions={authorSuggestions}
                                author={commentAuthor} setAuthor={setCommentAuthor}
                                onAddTag={addTagToDevice} onRemoveTag={removeTagFromDevice}
                                onAddComment={addCommentToDevice}
                                onAskDeleteComment={(tabletId, commentId) => setConfirmDeleteComment({ tabletId, commentId })}
                                onTagClick={(tg) => setTagFilter(tg)}
                              />
                              <div>
                                <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Device details</p>
                                <dl className="mb-3 grid grid-cols-[auto_1fr] gap-x-3 gap-y-1 text-xs">
                                  <dt className="text-slate-400">Added to system</dt>
                                  <dd className="text-slate-700">{t.createdAt ? fmtDateTime(t.createdAt) : "Before time tracking started"}</dd>
                                  <dt className="text-slate-400">Last activity</dt>
                                  <dd className="text-slate-700">{t.history && t.history[0] ? (t.history[0].ts ? fmtDateTime(t.history[0].ts) : fmtDate(t.history[0].date)) : "-"}</dd>
                                  {t.remarks && (<><dt className="text-slate-400">Remarks</dt><dd className="text-slate-700">{t.remarks}</dd></>)}
                                </dl>
                                {t.customFields && Object.keys(t.customFields).length > 0 && (
                                  <div className="mb-3">
                                    <p className="mb-1.5 text-xs font-semibold uppercase text-slate-400">Additional imported fields</p>
                                    <div className="flex flex-wrap gap-1.5">
                                      {Object.entries(t.customFields).map(([k, v]) => (
                                        <Badge key={k} tone="slate">{k}: {v}</Badge>
                                      ))}
                                    </div>
                                  </div>
                                )}
                                <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Custody history</p>
                                {(!t.history || t.history.length === 0) ? (
                                  <p className="text-xs text-slate-400">No custody events recorded yet.</p>
                                ) : (
                                  <ol className="flex flex-col gap-2.5">
                                    {t.history.map((h, i) => {
                                      const meta = custodyMeta(h.type);
                                      const Icon = meta.icon;
                                      return (
                                        <li key={i} className="flex gap-2.5 text-xs">
                                          <span className="mt-0.5 shrink-0" style={{ color: meta.color }}><Icon size={14} /></span>
                                          <div>
                                            <p>
                                              <span className="font-medium text-slate-700">{meta.label}</span>{" "}
                                              <span className="text-slate-400" title={h.ts ? `Recorded ${fmtDateTime(h.ts)}` : undefined}>- {fmtDate(h.date)}{h.ts ? `, ${fmtTime(h.ts)}` : ""}</span>
                                            </p>
                                            <p className="text-slate-500">{h.detail}</p>
                                          </div>
                                        </li>
                                      );
                                    })}
                                  </ol>
                                )}
                              </div>
                            </div>
  );

  const filteredLog = allLogEntries.filter((e) => matchesQuery(`${e.tablet.serialNumber} ${e.detail} ${custodyMeta(e.type).label}`.toLowerCase(), search));

  return (
    <div>
      <Toolbar
        title="Tablet assets - handover / takeover"
        subtitle="Full chain of custody: receive from source, inspect, hand over to hospitals, and take back."
      >
        <Btn variant="primary" onClick={() => setTakeoverSourceTablet({})}><Inbox size={15} /> Takeover device</Btn>
        <Btn onClick={() => setShowLetterModal(true)}><FileText size={15} /> Handover letter</Btn>
        <Btn onClick={() => setShowReplacementModal(true)}><RefreshCcw size={15} /> Replacement letter</Btn>
        <Btn onClick={() => fileInputRef.current?.click()}><Upload size={15} /> Import from Excel</Btn>
        <input ref={fileInputRef} type="file" accept=".xlsx,.xls,.csv" className="hidden" onChange={handleImportFile} />
        <Btn onClick={() => { setEditing(null); setShowForm(true); }}><Plus size={15} /> Add manually</Btn>
      </Toolbar>

      <p className="mb-3 text-xs text-slate-400">
        Recognized columns: <span className="font-medium text-slate-500">IMEI, App Installed, Status, Hospital Name, Handed Over To Person</span> (column names are matched flexibly, so slight variations are fine). Existing devices are matched and updated by IMEI; new IMEIs create new device records. Any extra columns in your file are kept too and shown under each device's custody history.
      </p>

      <div className="mb-4 flex gap-1 rounded-md bg-slate-100 p-1 w-fit">
        <button onClick={() => setView("devices")} className={cx("rounded px-3 py-1.5 text-sm font-medium", view === "devices" ? "bg-white shadow-sm text-slate-900" : "text-slate-500")}>Devices</button>
        <button onClick={() => setView("log")} className={cx("rounded px-3 py-1.5 text-sm font-medium", view === "log" ? "bg-white shadow-sm text-slate-900" : "text-slate-500")}>Handover / takeover log</button>
      </div>

      {notice && (
        <div className={cx("mb-4 flex items-start justify-between gap-2 rounded-md border px-3 py-2.5 text-sm", notice.tone === "warn" ? "border-amber-200 bg-amber-50 text-amber-800" : "border-emerald-200 bg-emerald-50 text-emerald-800")}>
          <p className="font-medium">{notice.text}</p>
          <button type="button" onClick={() => setNotice(null)} className="shrink-0 opacity-60 hover:opacity-100"><X size={14} /></button>
        </div>
      )}

      <div className="mb-4 rounded-lg border border-slate-200 bg-white p-3">
        <div className="relative">
          <Search size={16} className="absolute left-3 top-3 text-slate-400" />
          <TextInput
            value={search} onChange={(e) => setSearch(e.target.value)}
            placeholder="Search last 3-4 digits of IMEI, hospital, staff, tag, comment..."
            className="py-2.5 pl-9 pr-9"
          />
          {search && (
            <button type="button" onClick={() => setSearch("")} title="Clear search" className="absolute right-2.5 top-2.5 rounded p-0.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700"><X size={16} /></button>
          )}
        </div>
        <p className="mt-1 text-[11px] text-slate-400">{isDigitQuery(search) && filtered.length > 0 && filtered.every((x) => endsWithDigits(x, search)) ? `Showing devices whose IMEI ends with ${search.trim()}` : "Tip: type the last 3-4 digits of the IMEI (e.g. 4821). Multiple words narrow results, e.g. \"faulty 4821\"."}</p>

        {view === "devices" && (
          <>
            <div className="mt-2.5 flex flex-wrap gap-1.5">
              {[["", "All", data.tablets.length], ...TABLET_STATUSES.filter((st) => statusCounts[st]).map((st) => [st, st, statusCounts[st]])].map(([val, label, count]) => (
                <button
                  key={val || "all"} type="button"
                  onClick={() => setStatusFilter(val && statusFilter === val ? "" : val)}
                  className={cx("rounded-full border px-2.5 py-1 text-xs font-medium transition-colors", statusFilter === val ? "border-slate-900 bg-slate-900 text-white" : "border-slate-200 text-slate-600 hover:bg-slate-50")}
                >
                  {label} <span className={statusFilter === val ? "text-slate-300" : "text-slate-400"}>{count}</span>
                </button>
              ))}
            </div>
            <div className="mt-2.5 grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-4">
              <Select value={locationFilter} onChange={(e) => setLocationFilter(e.target.value)}>
                <option value="">All locations</option>
                {locationOptions.map((l) => <option key={l.id} value={l.id}>{l.name} ({l.count})</option>)}
              </Select>
              <Select value={tagFilter} onChange={(e) => setTagFilter(e.target.value)}>
                <option value="">All tags</option>
                {usedTags.map((tg) => <option key={tg} value={tg}>{tg.startsWith("@") ? tg : `#${tg}`}</option>)}
              </Select>
              <Select value={nadraFilter} onChange={(e) => setNadraFilter(e.target.value)}>
                <option value="">NADRA app: any</option>
                <option value="yes">NADRA app installed</option>
                <option value="no">NADRA app not installed</option>
              </Select>
              <Select value={sortBy} onChange={(e) => setSortBy(e.target.value)}>
                <option value="newest">Sort: Newest added first</option>
                <option value="updated">Sort: Recently updated</option>
                <option value="oldest">Sort: Oldest first</option>
                <option value="serial">Sort: IMEI / serial</option>
              </Select>
            </div>
          </>
        )}

        <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
          <span>
            {view === "devices"
              ? `Showing ${filtered.length} of ${data.tablets.length} device${data.tablets.length === 1 ? "" : "s"}`
              : `Showing ${filteredLog.length} of ${allLogEntries.length} event${allLogEntries.length === 1 ? "" : "s"}`}
          </span>
          {hasActiveFilters && (
            <button type="button" onClick={resetFilters} className="font-medium text-slate-700 underline hover:text-slate-900">Clear search &amp; filters</button>
          )}
        </div>
      </div>

      {importSummary && (
        <div className="mb-4 rounded-md border border-blue-200 bg-blue-50 p-3 text-sm text-blue-800">
          <div className="flex items-start justify-between gap-2">
            <p className="font-medium">
              Import complete: {importSummary.created} device{importSummary.created === 1 ? "" : "s"} created, {importSummary.updated} updated.
            </p>
            <button onClick={() => setImportSummary(null)} className="shrink-0 text-blue-400 hover:text-blue-700"><X size={14} /></button>
          </div>
          {importSummary.warnings.length > 0 && (
            <ul className="mt-1.5 list-disc pl-5 text-xs text-amber-700">
              {importSummary.warnings.map((w, i) => <li key={i}>{w}</li>)}
            </ul>
          )}
        </div>
      )}

      {view === "devices" && selectedForHandover.size > 0 && (
        <div className="mb-4 flex flex-wrap items-center justify-between gap-2 rounded-md border border-slate-900 bg-slate-50 px-3 py-2.5">
          <p className="text-sm font-medium text-slate-800">{selectedForHandover.size} device{selectedForHandover.size === 1 ? "" : "s"} selected for handover</p>
          <div className="flex gap-2">
            <Btn className="py-1.5 px-2.5 text-xs" onClick={() => {
              const inStockIds = filtered.filter((t) => t.status === "In Stock").map((t) => t.id);
              setSelectedForHandover(new Set(inStockIds));
            }}>Select all in stock</Btn>
            <Btn className="py-1.5 px-2.5 text-xs" onClick={() => setSelectedForHandover(new Set())}>Clear selection</Btn>
            <Btn variant="primary" className="py-1.5 px-2.5 text-xs" onClick={() => setShowLetterModal(true)}><FileText size={13} /> Generate handover letter</Btn>
          </div>
        </div>
      )}

      {view === "devices" ? (
        data.tablets.length === 0 ? (
          <EmptyState icon={TabletIcon} title="No devices registered" subtitle="Use 'Takeover device' to record a device received from DHO office or another source." />
        ) : filtered.length === 0 ? (
          <div className="rounded-lg border border-slate-200 bg-white pb-6">
            <EmptyState icon={Search} title="No devices match your search or filters" subtitle="Try fewer words, or clear the filters." />
            <div className="text-center"><Btn onClick={resetFilters}>Clear search &amp; filters</Btn></div>
          </div>
        ) : (
          <>
          <div className="hidden md:block overflow-x-auto rounded-lg border border-slate-200 bg-white">
            <table className="w-full min-w-[720px] text-sm">
              <thead className="bg-slate-50 text-left text-xs uppercase text-slate-400">
                <tr>
                  <th className="w-6 py-2.5 pl-4"></th>
                  <th className="w-6"></th>
                  <th>Serial number</th><th>Status</th><th>Current location</th><th>Assigned staff</th><th>NADRA app</th><th>Battery</th><th className="text-right pr-4">Actions</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((t) => {
                  const isOpen = expanded === t.id;
                  const eligibleForHandover = t.status === "In Stock";
                  return (
                    <Fragment key={t.id}>
                      <tr className={cx("border-t border-slate-100 hover:bg-slate-50 transition-colors", flashId === t.id && "bg-emerald-50")}>
                        <td className="pl-4">
                          {eligibleForHandover && (
                            <input
                              type="checkbox"
                              checked={selectedForHandover.has(t.id)}
                              onChange={() => toggleSelectForHandover(t.id)}
                              title="Select for handover"
                            />
                          )}
                        </td>
                        <td>
                          <button onClick={() => setExpanded(isOpen ? null : t.id)} className="text-slate-400 hover:text-slate-700">
                            <ChevronDown size={15} className={cx("transition-transform", isOpen && "rotate-180")} />
                          </button>
                        </td>
                        <td className="py-2.5 pr-2 font-medium text-slate-700">
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="font-mono"><SerialText value={t.serialNumber} query={search} /></span>
                            {isRecent(t.createdAt) && <span className="rounded bg-emerald-100 px-1.5 py-0.5 text-[10px] font-semibold uppercase text-emerald-700">New</span>}
                          </div>
                          <p className="text-xs font-normal text-slate-400"><Highlight text={t.model} query={search} /></p>
                          {t.createdAt && <p className="text-[11px] font-normal text-slate-400">Added {fmtDateTime(t.createdAt)}</p>}
                          {((t.tags || []).length > 0 || (t.comments || []).length > 0) && (
                            <div className="mt-1 flex flex-wrap items-center gap-1">
                              {(t.tags || []).slice(0, 3).map((tg) => (
                                <button key={tg} type="button" onClick={() => setTagFilter(tg)} title="Show all devices with this tag" className="rounded-full bg-blue-50 px-1.5 py-0.5 text-[11px] font-medium text-blue-700 hover:bg-blue-100">{tg.startsWith("@") ? tg : `#${tg}`}</button>
                              ))}
                              {(t.tags || []).length > 3 && <span className="text-[11px] font-normal text-slate-400">+{(t.tags || []).length - 3}</span>}
                              {(t.comments || []).length > 0 && (
                                <button type="button" onClick={() => setExpanded(t.id)} title="Open comments" className="inline-flex items-center gap-0.5 text-[11px] font-normal text-slate-500 hover:text-slate-800"><MessageSquare size={11} /> {(t.comments || []).length}</button>
                              )}
                            </div>
                          )}
                        </td>
                        <td><Badge tone={t.status === "Assigned" ? "blue" : t.status === "In Stock" ? "green" : t.status === "Damaged" || t.status === "Lost" ? "red" : "amber"}>{t.status}</Badge></td>
                        <td className="text-slate-600">{t.currentHospitalId ? hospitalName(t.currentHospitalId) : "-"}</td>
                        <td className="text-slate-600">{staffLabel(t)}</td>
                        <td>{t.nadraInstalled ? <Badge tone="green">Installed</Badge> : <Badge>Not installed</Badge>}</td>
                        <td className="text-slate-600">{t.batteryHealth ? `${t.batteryHealth}%` : "-"}</td>
                        <td className="pr-4">
                          <div className="flex justify-end gap-1">
                            {t.status === "Assigned" ? (
                              <Btn className="py-1 px-2 text-xs" onClick={() => setTakeoverHospitalTablet(t)}><ClipboardCheck size={13} /> Takeover</Btn>
                            ) : (
                              <Btn className="py-1 px-2 text-xs" onClick={() => setHandoverTablet(t)}><Send size={13} /> Handover</Btn>
                            )}
                            <button className="rounded p-1.5 text-slate-400 hover:bg-slate-200 hover:text-slate-700" onClick={() => { setEditing(t); setShowForm(true); }}><Pencil size={14} /></button>
                            <button title="Delete device" className="rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600" onClick={() => setConfirmDeleteId(t.id)}><Trash2 size={14} /></button>
                          </div>
                        </td>
                      </tr>
                      {isOpen && (
                        <tr className="bg-slate-50/70 border-t border-slate-100">
                          <td colSpan={9} className="px-4 py-3">
                            {renderExpanded(t)}
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  );
                })}
              </tbody>
            </table>
          </div>
          <div className="flex flex-col gap-3 md:hidden">
            {filtered.map((t) => {
              const isOpen = expanded === t.id;
              return (
                <div key={t.id} className={cx("rounded-lg border p-3 transition-colors", flashId === t.id ? "border-emerald-300 bg-emerald-50" : "border-slate-200 bg-white")}>
                  <div className="flex items-start justify-between gap-2">
                    <div className="min-w-0">
                      <p className="break-all font-mono text-base text-slate-800"><SerialText value={t.serialNumber} query={search} /></p>
                      <p className="text-xs text-slate-400">{t.model}</p>
                      {t.createdAt && <p className="text-[11px] text-slate-400">Added {fmtDateTime(t.createdAt)}</p>}
                    </div>
                    <div className="flex shrink-0 flex-col items-end gap-1">
                      <Badge tone={statusTone(t.status)}>{t.status}</Badge>
                      {isRecent(t.createdAt) && <span className="rounded bg-emerald-100 px-1.5 py-0.5 text-[10px] font-semibold uppercase text-emerald-700">New</span>}
                    </div>
                  </div>
                  <dl className="mt-2 grid grid-cols-[auto_1fr] gap-x-3 gap-y-0.5 text-xs">
                    <dt className="text-slate-400">Location</dt><dd className="text-slate-700">{t.currentHospitalId ? hospitalName(t.currentHospitalId) : "-"}</dd>
                    <dt className="text-slate-400">Staff</dt><dd className="text-slate-700">{staffLabel(t)}</dd>
                    <dt className="text-slate-400">NADRA app</dt><dd className="text-slate-700">{t.nadraInstalled ? "Installed" : "Not installed"}</dd>
                    <dt className="text-slate-400">Battery</dt><dd className="text-slate-700">{t.batteryHealth ? `${t.batteryHealth}%` : "-"}</dd>
                  </dl>
                  {((t.tags || []).length > 0 || (t.comments || []).length > 0) && (
                    <div className="mt-2 flex flex-wrap items-center gap-1">
                      {(t.tags || []).map((tg) => (
                        <button key={tg} type="button" onClick={() => setTagFilter(tg)} className="rounded-full bg-blue-50 px-2 py-0.5 text-[11px] font-medium text-blue-700">{tg.startsWith("@") ? tg : `#${tg}`}</button>
                      ))}
                      {(t.comments || []).length > 0 && <span className="inline-flex items-center gap-0.5 text-[11px] text-slate-500"><MessageSquare size={11} /> {(t.comments || []).length}</span>}
                    </div>
                  )}
                  <div className="mt-3 flex flex-wrap items-center gap-2">
                    {t.status === "In Stock" && (
                      <label className="flex items-center gap-1.5 rounded-md border border-slate-200 px-2 py-1.5 text-xs text-slate-600">
                        <input type="checkbox" className="h-4 w-4" checked={selectedForHandover.has(t.id)} onChange={() => toggleSelectForHandover(t.id)} /> Select
                      </label>
                    )}
                    {t.status === "Assigned" ? (
                      <Btn className="py-2 px-3 text-xs" onClick={() => setTakeoverHospitalTablet(t)}><ClipboardCheck size={14} /> Takeover</Btn>
                    ) : (
                      <Btn className="py-2 px-3 text-xs" onClick={() => setHandoverTablet(t)}><Send size={14} /> Handover</Btn>
                    )}
                    <Btn className="py-2 px-3 text-xs" onClick={() => setExpanded(isOpen ? null : t.id)}><MessageSquare size={14} /> {isOpen ? "Hide" : "Details"}</Btn>
                    <button className="rounded p-2 text-slate-400 hover:bg-slate-200" aria-label="Edit" onClick={() => { setEditing(t); setShowForm(true); }}><Pencil size={16} /></button>
                    <button className="rounded p-2 text-slate-400 hover:bg-red-100 hover:text-red-600" aria-label="Delete" onClick={() => setConfirmDeleteId(t.id)}><Trash2 size={16} /></button>
                  </div>
                  {isOpen && <div className="mt-3 border-t border-slate-200 pt-3">{renderExpanded(t)}</div>}
                </div>
              );
            })}
          </div>
          </>
        )
      ) : (
        filteredLog.length === 0 ? (
          <EmptyState icon={History} title={allLogEntries.length > 0 ? "No events match your search" : "No handover / takeover events yet"} subtitle={allLogEntries.length > 0 ? "Try fewer words or clear the search." : "Events appear here as devices are taken over, handed over, or returned."} />
        ) : (
          <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
            <table className="w-full min-w-[720px] text-sm">
              <thead className="bg-slate-50 text-left text-xs uppercase text-slate-400">
                <tr><th className="py-2.5 pl-4">Date</th><th>Device</th><th>Event</th><th className="pr-4">Details</th></tr>
              </thead>
              <tbody>
                {filteredLog.map((e, i) => {
                  const meta = custodyMeta(e.type);
                  const Icon = meta.icon;
                  return (
                    <tr key={i} className="border-t border-slate-100">
                      <td className="py-2.5 pl-4 text-slate-500 whitespace-nowrap">{fmtDate(e.date)}{e.ts && <p className="text-[11px] text-slate-400">{fmtTime(e.ts)}</p>}</td>
                      <td className="font-medium text-slate-700 whitespace-nowrap"><Highlight text={e.tablet.serialNumber} query={search} /></td>
                      <td>
                        <span className="inline-flex items-center gap-1.5 text-xs font-medium whitespace-nowrap" style={{ color: meta.color }}>
                          <Icon size={14} /> {meta.label}
                        </span>
                      </td>
                      <td className="pr-4 text-slate-500">{e.detail}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )
      )}

      {showForm && <TabletFormModal tablet={editing} hospitals={data.hospitals} staff={data.staff} onSave={save} onClose={() => { setShowForm(false); setEditing(null); }} />}
      {takeoverSourceTablet && (
        <TakeoverSourceModal
          hospitals={data.hospitals} sources={data.sources} existingTablets={data.tablets}
          onSave={takeoverFromSource} onClose={() => setTakeoverSourceTablet(null)}
        />
      )}
      {handoverTablet && <HandoverModal tablet={handoverTablet} hospitals={data.hospitals} staff={data.staff} onSave={handover} onClose={() => setHandoverTablet(null)} />}
      {takeoverHospitalTablet && <TakeoverHospitalModal tablet={takeoverHospitalTablet} onSave={takeoverFromHospital} onClose={() => setTakeoverHospitalTablet(null)} />}
      {showLetterModal && (
        <HandoverLetterModal
          tablets={data.tablets} hospitals={data.hospitals} staff={data.staff} handoverOfficers={data.handoverOfficers}
          items={data.items} stockLevels={data.stockLevels} barcodeRolls={data.barcodeRolls}
          initialDeviceIds={Array.from(selectedForHandover)}
          onConfirm={(letter) => { handoverViaLetter(letter); setSelectedForHandover(new Set()); }}
          onClose={() => setShowLetterModal(false)}
        />
      )}
      {showReplacementModal && (
        <ReplacementLetterModal
          tablets={data.tablets} hospitals={data.hospitals} staff={data.staff} handoverOfficers={data.handoverOfficers}
          onConfirm={replaceViaLetter} onClose={() => setShowReplacementModal(false)}
        />
      )}
      {confirmDeleteComment && (
        <ConfirmDialog
          title="Delete comment"
          message="Delete this comment? This cannot be undone."
          onCancel={() => setConfirmDeleteComment(null)}
          onConfirm={() => { deleteCommentFromDevice(confirmDeleteComment.tabletId, confirmDeleteComment.commentId); setConfirmDeleteComment(null); }}
        />
      )}
      {confirmDeleteId && (
        <ConfirmDialog
          message="Delete this device record? Its custody history will also be removed. This cannot be undone."
          onCancel={() => setConfirmDeleteId(null)}
          onConfirm={() => { remove(confirmDeleteId); setConfirmDeleteId(null); }}
        />
      )}
    </div>
  );
}

const tagLabel = (tg) => (tg.startsWith("@") ? tg : `#${tg}`);

function TagChip({ tag, onClick, onRemove }) {
  return (
    <span className="inline-flex items-center gap-1 rounded-full bg-blue-50 px-2 py-0.5 text-xs font-medium text-blue-700">
      {onClick ? <button type="button" onClick={onClick} title="Show all devices with this tag" className="hover:underline">{tagLabel(tag)}</button> : tagLabel(tag)}
      {onRemove && <button type="button" onClick={onRemove} title="Remove tag" className="text-blue-400 hover:text-blue-700"><X size={11} /></button>}
    </span>
  );
}

function DeviceNotesPanel({ tablet, tagSuggestions, authorSuggestions, author, setAuthor, onAddTag, onRemoveTag, onAddComment, onAskDeleteComment, onTagClick }) {
  const [text, setText] = useState("");
  const [tags, setTags] = useState([]);
  const [tagDraft, setTagDraft] = useState("");
  const [deviceTagDraft, setDeviceTagDraft] = useState("");
  const tagListId = `tag-list-${tablet.id}`;
  const authorListId = `author-list-${tablet.id}`;
  const comments = tablet.comments || [];
  const deviceTags = tablet.tags || [];
  const clean = (v) => v.trim().replace(/^#/, "");

  const addDraftTag = () => {
    const v = clean(tagDraft);
    if (v) setTags((prev) => mergeTags(prev, [v]));
    setTagDraft("");
  };
  const toggleQuickTag = (tg) => setTags((prev) => (prev.some((x) => sameTag(x, tg)) ? prev.filter((x) => !sameTag(x, tg)) : [...prev, tg]));
  const addDeviceTag = () => {
    const v = clean(deviceTagDraft);
    if (v) onAddTag(tablet.id, v);
    setDeviceTagDraft("");
  };
  const post = () => {
    if (!text.trim()) return;
    const pending = clean(tagDraft);
    onAddComment(tablet.id, { text, author, tags: pending ? mergeTags(tags, [pending]) : tags });
    setText(""); setTags([]); setTagDraft("");
  };
  const enterOrComma = (fn) => (e) => { if (e.key === "Enter" || e.key === ",") { e.preventDefault(); fn(); } };

  return (
    <div>
      <p className="mb-2 flex items-center gap-1.5 text-xs font-semibold uppercase text-slate-400"><MessageSquare size={13} /> Comments &amp; tags</p>
      <datalist id={tagListId}>{tagSuggestions.map((x) => <option key={x} value={x} />)}</datalist>
      <datalist id={authorListId}>{authorSuggestions.map((x) => <option key={x} value={x} />)}</datalist>

      <div className="mb-3 flex flex-wrap items-center gap-1.5">
        <Tag size={13} className="text-slate-400" />
        {deviceTags.length === 0 && <span className="text-xs text-slate-400">No tags yet.</span>}
        {deviceTags.map((tg) => <TagChip key={tg} tag={tg} onClick={() => onTagClick(tg)} onRemove={() => onRemoveTag(tablet.id, tg)} />)}
        <input
          list={tagListId} value={deviceTagDraft} onChange={(e) => setDeviceTagDraft(e.target.value)} onKeyDown={enterOrComma(addDeviceTag)} onBlur={addDeviceTag}
          placeholder="+ add tag" className="w-28 rounded-full border border-dashed border-slate-300 bg-white px-2 py-0.5 text-xs focus:border-slate-500 focus:outline-none"
        />
      </div>

      <div className="rounded-md border border-slate-200 bg-white p-2.5">
        <TextArea rows={2} placeholder="Write a comment... (e.g. screen cracked, sent for repair, NADRA app updated)" value={text} onChange={(e) => setText(e.target.value)} />
        <div className="mt-2 grid grid-cols-1 gap-2 sm:grid-cols-2">
          <TextInput list={authorListId} placeholder="Your name (optional)" value={author} onChange={(e) => setAuthor(e.target.value)} />
          <TextInput list={tagListId} placeholder="Tag this comment - press Enter" value={tagDraft} onChange={(e) => setTagDraft(e.target.value)} onKeyDown={enterOrComma(addDraftTag)} />
        </div>
        {tags.length > 0 && (
          <div className="mt-2 flex flex-wrap gap-1.5">
            {tags.map((tg) => <TagChip key={tg} tag={tg} onRemove={() => setTags((prev) => prev.filter((x) => !sameTag(x, tg)))} />)}
          </div>
        )}
        <div className="mt-2 flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-1">
            <span className="text-[11px] text-slate-400">Quick tags:</span>
            {tagSuggestions.slice(0, 6).map((tg) => (
              <button
                key={tg} type="button" onClick={() => toggleQuickTag(tg)}
                className={cx("rounded-full border px-2 py-0.5 text-[11px]", tags.some((x) => sameTag(x, tg)) ? "border-blue-300 bg-blue-50 text-blue-700" : "border-slate-200 text-slate-500 hover:bg-slate-50")}
              >{tagLabel(tg)}</button>
            ))}
          </div>
          <Btn variant="primary" className="px-3 py-1.5 text-xs" disabled={!text.trim()} onClick={post}>Post comment</Btn>
        </div>
      </div>

      <div className="mt-3 flex flex-col gap-2">
        {comments.length === 0 ? (
          <p className="text-xs text-slate-400">No comments yet.</p>
        ) : comments.map((c) => (
          <div key={c.id} className="rounded-md border border-slate-200 bg-white p-2.5 text-xs">
            <div className="flex items-start justify-between gap-2">
              <p className="text-slate-500"><span className="font-medium text-slate-700">{c.author || "Unknown"}</span> - {fmtDateTime(c.ts)}</p>
              <button type="button" title="Delete comment" onClick={() => onAskDeleteComment(tablet.id, c.id)} className="rounded p-0.5 text-slate-300 hover:bg-red-50 hover:text-red-600"><Trash2 size={12} /></button>
            </div>
            <p className="mt-1 whitespace-pre-wrap text-slate-700">{c.text}</p>
            {(c.tags || []).length > 0 && (
              <div className="mt-1.5 flex flex-wrap gap-1.5">
                {c.tags.map((tg) => <TagChip key={tg} tag={tg} onClick={() => onTagClick(tg)} />)}
              </div>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}

function TabletFormModal({ tablet, hospitals, staff, onSave, onClose }) {
  const [form, setForm] = useState(tablet || {
    id: uid("tab"), serialNumber: "", model: "", currentHospitalId: hospitals[0]?.id || "",
    assignedStaffId: null, nadraInstalled: false, batteryHealth: 100, status: "In Stock", remarks: "", history: [],
  });
  const [tagsText, setTagsText] = useState(((tablet && tablet.tags) || []).join(", "));
  const eligibleStaff = staff.filter((s) => s.hospitalId === form.currentHospitalId);
  const isAssigned = form.status === "Assigned";

  return (
    <Modal title={tablet ? "Edit device" : "Add device manually"} onClose={onClose}>
      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
        <Field label="Serial number" required className="col-span-2"><TextInput value={form.serialNumber} onChange={(e) => setForm((f) => ({ ...f, serialNumber: e.target.value }))} /></Field>
        <Field label="Model"><TextInput value={form.model} onChange={(e) => setForm((f) => ({ ...f, model: e.target.value }))} placeholder="e.g. Samsung Galaxy Tab A9" /></Field>
        <Field label="Status">
          <Select value={form.status} onChange={(e) => setForm((f) => ({ ...f, status: e.target.value, assignedStaffId: e.target.value === "Assigned" ? f.assignedStaffId : null }))}>
            {TABLET_STATUSES.map((s) => <option key={s} value={s}>{s}</option>)}
          </Select>
        </Field>
        <Field label="Current location">
          <Select value={form.currentHospitalId} onChange={(e) => setForm((f) => ({ ...f, currentHospitalId: e.target.value, assignedStaffId: null }))}>
            {hospitals.map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
          </Select>
        </Field>
        {isAssigned && (
          <Field label="Assigned staff" required className="col-span-2">
            {eligibleStaff.length === 0 ? (
              <p className="text-xs text-amber-600">No staff registered at this location. Add staff first, or change the location above.</p>
            ) : (
              <Select value={form.assignedStaffId || ""} onChange={(e) => setForm((f) => ({ ...f, assignedStaffId: e.target.value }))}>
                <option value="" disabled>Select staff member</option>
                {eligibleStaff.map((s) => <option key={s.id} value={s.id}>{s.name}{s.designation ? ` - ${s.designation}` : ""}</option>)}
              </Select>
            )}
          </Field>
        )}
        <Field label="Battery health (%)"><TextInput type="number" min={0} max={100} value={form.batteryHealth} onChange={(e) => setForm((f) => ({ ...f, batteryHealth: Number(e.target.value) }))} /></Field>
        <label className="col-span-2 flex items-center gap-2 text-sm text-slate-700">
          <input type="checkbox" checked={form.nadraInstalled} onChange={(e) => setForm((f) => ({ ...f, nadraInstalled: e.target.checked }))} />
          NADRA app installed
        </label>
        <Field label="Tags (optional, comma separated)" className="col-span-2"><TextInput value={tagsText} onChange={(e) => setTagsText(e.target.value)} placeholder="e.g. new batch, needs NADRA app, Dr Soofan" /></Field>
        <Field label="Remarks" className="col-span-2"><TextArea rows={2} value={form.remarks} onChange={(e) => setForm((f) => ({ ...f, remarks: e.target.value }))} /></Field>
      </div>
      <p className="mt-3 text-xs text-slate-400">This form edits the device's current details directly without logging a custody event. For a proper chain-of-custody record, use "Handover" / "Takeover" instead.</p>
      <div className="mt-3 flex justify-end gap-2">
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn variant="primary" disabled={!form.serialNumber.trim() || (isAssigned && !form.assignedStaffId)} onClick={() => onSave({ ...form, serialNumber: form.serialNumber.trim(), tags: parseTagsText(tagsText) })}>Save device</Btn>
      </div>
    </Modal>
  );
}

const TAKEOVER_CHECKLIST = ["Physical condition OK", "Screen intact", "Charger included", "Device powers on", "Functional test passed"];

function TakeoverSourceModal({ hospitals, sources, existingTablets, onSave, onClose }) {
  const [serialNumber, setSerialNumber] = useState("");
  const [model, setModel] = useState("");
  const [source, setSource] = useState(sources[0] || "");
  const [customSource, setCustomSource] = useState("");
  const [receivedBy, setReceivedBy] = useState("");
  const [warehouseId, setWarehouseId] = useState(hospitals[0]?.id || "");
  const [date, setDate] = useState(todayISO());
  const [checklist, setChecklist] = useState(TAKEOVER_CHECKLIST.map(() => true));
  const [overallCondition, setOverallCondition] = useState("Good");
  const [batteryHealth, setBatteryHealth] = useState(100);
  const [remarks, setRemarks] = useState("");

  const matchedTablet = existingTablets.find((t) => t.serialNumber.trim().toLowerCase() === serialNumber.trim().toLowerCase());
  const toggleCheck = (i) => setChecklist((prev) => prev.map((v, idx) => (idx === i ? !v : v)));
  const finalSource = source === "__other__" ? customSource : source;

  return (
    <Modal title="Takeover device from source" onClose={onClose} width="max-w-xl">
      <p className="mb-3 text-xs text-slate-500">Record a device received from an office (e.g. DHO office), inspect it, and bring it into warehouse stock.</p>
      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
        <Field label="Device serial number" required className="col-span-2">
          <TextInput value={serialNumber} onChange={(e) => setSerialNumber(e.target.value)} placeholder="Scan or type serial number" />
          {matchedTablet && <p className="mt-1 text-xs text-blue-600">Matches existing device "{matchedTablet.model || matchedTablet.serialNumber}" - this will update it instead of creating a duplicate.</p>}
        </Field>
        {!matchedTablet && (
          <Field label="Model" className="col-span-2"><TextInput value={model} onChange={(e) => setModel(e.target.value)} placeholder="e.g. Samsung Galaxy Tab A9" /></Field>
        )}
        <Field label="Received from (source)" required>
          <Select value={source} onChange={(e) => setSource(e.target.value)}>
            {sources.map((s) => <option key={s} value={s}>{s}</option>)}
            <option value="__other__">Other...</option>
          </Select>
        </Field>
        {source === "__other__" && (
          <Field label="Specify source"><TextInput value={customSource} onChange={(e) => setCustomSource(e.target.value)} placeholder="e.g. DHO Office G9" /></Field>
        )}
        <Field label="Received by">
          <TextInput value={receivedBy} onChange={(e) => setReceivedBy(e.target.value)} placeholder="Name of person receiving" />
        </Field>
        <Field label="Date"><TextInput type="date" value={date} onChange={(e) => setDate(e.target.value)} /></Field>
        <Field label="Bring into warehouse" required className="col-span-2">
          <Select value={warehouseId} onChange={(e) => setWarehouseId(e.target.value)}>
            {hospitals.map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
          </Select>
        </Field>

        <div className="col-span-2 rounded-md border border-slate-200 p-3">
          <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Inspection checklist</p>
          <div className="grid grid-cols-2 gap-1.5">
            {TAKEOVER_CHECKLIST.map((label, i) => (
              <label key={label} className="flex items-center gap-1.5 text-sm text-slate-700">
                <input type="checkbox" checked={checklist[i]} onChange={() => toggleCheck(i)} /> {label}
              </label>
            ))}
          </div>
        </div>

        <Field label="Overall condition" required>
          <Select value={overallCondition} onChange={(e) => setOverallCondition(e.target.value)}>
            <option>Good</option><option>Minor issues</option><option>Damaged</option>
          </Select>
        </Field>
        <Field label="Battery health (%)"><TextInput type="number" min={0} max={100} value={batteryHealth} onChange={(e) => setBatteryHealth(Number(e.target.value))} /></Field>
        <Field label="Remarks" className="col-span-2"><TextArea rows={2} value={remarks} onChange={(e) => setRemarks(e.target.value)} placeholder="Any notes about the handover from source" /></Field>
      </div>
      <div className="mt-5 flex justify-end gap-2">
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn
          variant="primary"
          disabled={!serialNumber.trim() || !finalSource || !warehouseId}
          onClick={() => onSave({
            tabletId: matchedTablet?.id, serialNumber: serialNumber.trim(), model,
            source: finalSource, receivedBy, warehouseId, date, checklist, checklistLabels: TAKEOVER_CHECKLIST,
            overallCondition, batteryHealth, remarks,
          })}
        >
          Confirm takeover
        </Btn>
      </div>
    </Modal>
  );
}

function HandoverModal({ tablet, hospitals, staff, onSave, onClose }) {
  const [hospitalId, setHospitalId] = useState(tablet.currentHospitalId || hospitals[0]?.id || "");
  const eligibleStaff = staff.filter((s) => s.hospitalId === hospitalId);
  const [staffId, setStaffId] = useState(eligibleStaff[0]?.id || "");
  const [handedOverBy, setHandedOverBy] = useState("");
  const [date, setDate] = useState(todayISO());
  const [condition, setCondition] = useState("Good");
  const [accessories, setAccessories] = useState(["Charger"]);
  const [remarks, setRemarks] = useState("");
  const toggle = (a) => setAccessories((prev) => prev.includes(a) ? prev.filter((x) => x !== a) : [...prev, a]);

  useEffect(() => { setStaffId(eligibleStaff[0]?.id || ""); }, [hospitalId]);

  return (
    <Modal title={`Handover device - ${tablet.serialNumber}`} onClose={onClose}>
      <div className="flex flex-col gap-3">
        <Field label="Hospital" required>
          <Select value={hospitalId} onChange={(e) => setHospitalId(e.target.value)}>
            {hospitals.map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
          </Select>
        </Field>
        <Field label="Staff member" required>
          {eligibleStaff.length === 0 ? (
            <p className="text-xs text-amber-600">No staff registered at this hospital yet. Add staff first.</p>
          ) : (
            <Select value={staffId} onChange={(e) => setStaffId(e.target.value)}>
              {eligibleStaff.map((s) => <option key={s.id} value={s.id}>{s.name}{s.designation ? ` - ${s.designation}` : ""}</option>)}
            </Select>
          )}
        </Field>
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <Field label="Handed over by"><TextInput value={handedOverBy} onChange={(e) => setHandedOverBy(e.target.value)} placeholder="Warehouse keeper name" /></Field>
          <Field label="Date"><TextInput type="date" value={date} onChange={(e) => setDate(e.target.value)} /></Field>
        </div>
        <Field label="Condition at handover">
          <Select value={condition} onChange={(e) => setCondition(e.target.value)}>
            <option>Good</option><option>Minor wear</option><option>Damaged</option>
          </Select>
        </Field>
        <Field label="Accessories given">
          <div className="flex flex-wrap gap-4 text-sm text-slate-700">
            {["Charger", "Cable", "Case", "SIM card"].map((a) => (
              <label key={a} className="flex items-center gap-1.5">
                <input type="checkbox" checked={accessories.includes(a)} onChange={() => toggle(a)} /> {a}
              </label>
            ))}
          </div>
        </Field>
        <Field label="Remarks"><TextArea rows={2} value={remarks} onChange={(e) => setRemarks(e.target.value)} /></Field>
      </div>
      <div className="mt-5 flex justify-end gap-2">
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn variant="primary" disabled={!hospitalId || !staffId} onClick={() => onSave(tablet, { hospitalId, staffId, handedOverBy, date, condition, accessories, remarks })}>Confirm handover</Btn>
      </div>
    </Modal>
  );
}

function TakeoverHospitalModal({ tablet, onSave, onClose }) {
  const [receivedBy, setReceivedBy] = useState("");
  const [date, setDate] = useState(todayISO());
  const [condition, setCondition] = useState("Good");
  const [accessories, setAccessories] = useState([]);
  const [inspectionNotes, setInspectionNotes] = useState("");
  const [remarks, setRemarks] = useState("");
  const toggle = (a) => setAccessories((prev) => prev.includes(a) ? prev.filter((x) => x !== a) : [...prev, a]);

  return (
    <Modal title={`Takeover device from hospital - ${tablet.serialNumber}`} onClose={onClose}>
      <div className="flex flex-col gap-3">
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <Field label="Received by"><TextInput value={receivedBy} onChange={(e) => setReceivedBy(e.target.value)} placeholder="Warehouse keeper name" /></Field>
          <Field label="Date"><TextInput type="date" value={date} onChange={(e) => setDate(e.target.value)} /></Field>
        </div>
        <Field label="Condition on return" required>
          <Select value={condition} onChange={(e) => setCondition(e.target.value)}>
            <option>Good</option><option>Minor wear</option><option>Damaged</option>
          </Select>
        </Field>
        <Field label="Accessories returned">
          <div className="flex flex-wrap gap-4 text-sm text-slate-700">
            {["Charger", "Cable", "Case", "SIM card"].map((a) => (
              <label key={a} className="flex items-center gap-1.5">
                <input type="checkbox" checked={accessories.includes(a)} onChange={() => toggle(a)} /> {a}
              </label>
            ))}
          </div>
        </Field>
        <Field label="Inspection notes"><TextArea rows={2} value={inspectionNotes} onChange={(e) => setInspectionNotes(e.target.value)} placeholder="Physical condition, screen, functionality..." /></Field>
        <Field label="Remarks"><TextArea rows={2} value={remarks} onChange={(e) => setRemarks(e.target.value)} /></Field>
        <p className="text-xs text-slate-400">Photos of returned condition can be attached once file upload is enabled for this deployment.</p>
      </div>
      <div className="mt-5 flex justify-end gap-2">
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn variant="primary" onClick={() => onSave(tablet, { receivedBy, date, condition, accessories, inspectionNotes, remarks })}>Confirm takeover</Btn>
      </div>
    </Modal>
  );
}

/* ---------------------------------------------------------------------- */
/* Handover Letter - dynamic form + printable government-format document  */
/* ---------------------------------------------------------------------- */

const NUM_WORDS = ["Zero", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen", "Twenty"];
const numWord = (n) => NUM_WORDS[n] || String(n);
const pad2 = (n) => String(n).padStart(2, "0");
const ordinal = (n) => { const s = ["th", "st", "nd", "rd"], v = n % 100; return n + (s[(v - 20) % 10] || s[v] || s[0]); };
const formatLetterDate = (iso) => {
  if (!iso) return "-";
  const d = new Date(iso);
  return `${ordinal(d.getDate())} ${d.toLocaleString(undefined, { month: "long" })}, ${d.getFullYear()}`;
};

// Combines tablets, barcode rolls, and RDT kit boxes into one unified row list for the handover letter table.
function combineHandoverRows({ rows = [], tablets = [], barcodeRows = [], kitRows = [], items = [] }) {
  const tabletRows = rows.map((r) => {
    const t = tablets.find((x) => x.id === r.tabletId);
    return { description: "IVAS Tablet", serial: t?.serialNumber || "", counter: r.counter, date: r.date, status: r.status };
  });
  const bRows = barcodeRows.map((r) => ({ description: "Barcode Roll", serial: r.serialNumber, counter: r.counter, date: r.date, status: r.status }));
  const kRows = kitRows.map((r) => {
    const item = items.find((i) => i.id === r.itemId);
    const boxes = Number(r.boxes) || 0;
    return {
      description: `${item?.name || "RDT Kits"} (Box)`,
      serial: `${boxes} box${boxes === 1 ? "" : "es"} (${boxes * 30} kits)`,
      counter: r.counter, date: r.date, status: r.status,
    };
  });
  return [...tabletRows, ...bRows, ...kRows];
}

function buildLetterHTML({ refNo, letterDate, hospitalName, hospitalLocation, handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, focalPerson, rows, tablets, barcodeRows = [], kitRows = [], items = [] }) {
  const combined = combineHandoverRows({ rows, tablets, barcodeRows, kitRows, items });
  const includedTypeLabels = [
    rows.length > 0 && "Android Tablet Device(s)",
    barcodeRows.length > 0 && "Barcode Roll(s)",
    kitRows.length > 0 && "RDT Kit Box(es)",
  ].filter(Boolean);
  const typesText = includedTypeLabels.length <= 1
    ? (includedTypeLabels[0] || "Item(s)")
    : includedTypeLabels.slice(0, -1).join(", ") + " and " + includedTypeLabels[includedTypeLabels.length - 1];
  const subjectText = `Handing-Over of ${numWord(combined.length)} (${pad2(combined.length)}) ${typesText} for Data Entry / Screening under &quot;Prime Minister Programme for the Elimination of Hepatitis C Infection&quot;.`;
  const tableRows = combined.map((r, i) => {
    return `<tr>
      <td style="border:1px solid #1e293b;padding:6px;text-align:center;">${i + 1}.</td>
      <td style="border:1px solid #1e293b;padding:6px;">${r.description}</td>
      <td style="border:1px solid #1e293b;padding:6px;">${r.serial || ""}</td>
      <td style="border:1px solid #1e293b;padding:6px;">${r.counter || ""}</td>
      <td style="border:1px solid #1e293b;padding:6px;text-align:center;">${fmtDate(r.date)}</td>
      <td style="border:1px solid #1e293b;padding:6px;">${r.status || ""}</td>
    </tr>`;
  }).join("");

  return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8" />
<title>Handover Letter ${refNo || ""}</title>
<style>
  @page { size: A4; margin: 20mm; }
  body { font-family: Georgia, 'Times New Roman', serif; font-size: 13px; line-height: 1.6; color: #0f172a; max-width: 800px; margin: 0 auto; padding: 24px; }
  table { border-collapse: collapse; width: 100%; font-size: 12px; margin-top: 12px; }
  .center { text-align: center; }
  .bold { font-weight: bold; }
  .underline { text-decoration: underline; }
  .row { display: flex; justify-content: space-between; margin-top: 16px; }
  .sig-grid { display: flex; justify-content: space-between; gap: 24px; margin-top: 48px; }
  .sig-line { margin-top: 44px; }
  @media print { body { padding: 0; } }
</style>
</head>
<body>
  <div class="center">
    <p class="bold">GOVERNMENT OF PAKISTAN</p>
    <p class="bold">Ministry of National Health Services, Regulations &amp; Coordination,</p>
    <p>3rd Floor Kohsar Block, New Pak Secretariat, Islamabad</p>
    <p style="letter-spacing:3px;">**********</p>
  </div>
  <div class="row">
    <p>F. No: ${refNo || "_______________"}</p>
    <p>Islamabad, the ${formatLetterDate(letterDate)}</p>
  </div>
  <p><span class="bold underline">Subject:</span> <span class="bold underline">${subjectText}</span></p>
  <p>I, <b>${handingOverName}</b>${handingOverDesignation ? `, Designation <b>${handingOverDesignation}</b>` : ""} (Hep-C Elimination Program) is hereby handing over ${numWord(combined.length)} (${pad2(combined.length)}) ${typesText} to <b>${takenOverName}</b> with following details: -</p>
  <table>
    <thead><tr style="background:#f8fafc;">
      <th style="border:1px solid #1e293b;padding:6px;">S.#</th>
      <th style="border:1px solid #1e293b;padding:6px;">Item Description</th>
      <th style="border:1px solid #1e293b;padding:6px;">Serial No./IMEI No.</th>
      <th style="border:1px solid #1e293b;padding:6px;">Counter</th>
      <th style="border:1px solid #1e293b;padding:6px;">Handing over Date</th>
      <th style="border:1px solid #1e293b;padding:6px;">Status</th>
    </tr></thead>
    <tbody>${tableRows}</tbody>
  </table>
  <p style="margin-top:12px;">The above item(s) shall be utilized exclusively for data entry, screening and related activities under the Hepatitis C Elimination Program${focalPerson ? ` under the supervision of focal person <b>${focalPerson}</b>` : ""} from ${hospitalName}.</p>
  <div class="sig-grid">
    <div>
      <p class="bold">HANDED OVER BY</p>
      <div class="sig-line"></div>
      <p>Name: ${handingOverName}</p>
      <p>Designation: ${handingOverDesignation || "-"}</p>
      <p style="margin-top:16px;">On behalf of.</p>
      <p class="bold">PM's Hepatitis C Elimination Program</p>
      <p class="bold">Ministry of NHSR&amp;C</p>
    </div>
    <div>
      <p class="bold">TAKEN OVER BY</p>
      <div class="sig-line"></div>
      <p>Name: ${takenOverName}</p>
      <p>Designation: ${takenOverDesignation || "-"}</p>
      <p>Contact No.: ${takenOverContact || "-"}</p>
      <p style="margin-top:16px;">On behalf of.</p>
      <p class="bold">${hospitalName}</p>
      ${hospitalLocation ? `<p>${hospitalLocation}</p>` : ""}
    </div>
  </div>
</body>
</html>`;
}

function downloadFile(content, filename, mimeType) {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function downloadLetterHTML(html, filename) {
  downloadFile(html, filename, "text/html");
}

// Wraps the same letter HTML with Microsoft Word namespaces so it opens directly and editable in MS Word.
function downloadLetterWord(html, filename) {
  const wordHtml = html
    .replace("<html>", '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">')
    .replace("<head>", '<head>\n<meta name="ProgId" content="Word.Document">\n<meta name="Generator" content="Microsoft Word">');
  downloadFile(wordHtml, filename, "application/msword");
}

function HandoverLetterModal({ tablets, hospitals, staff, handoverOfficers = [], initialDeviceIds = [], items = [], stockLevels = [], barcodeRolls = [], onConfirm, onClose }) {
  const [step, setStep] = useState("form"); // 'form' | 'preview'
  const [refNo, setRefNo] = useState("");
  const [letterDate, setLetterDate] = useState(todayISO());
  const [hospitalId, setHospitalId] = useState(hospitals[0]?.id || "");
  const [handingOverOfficerId, setHandingOverOfficerId] = useState("");
  const [manualOfficerName, setManualOfficerName] = useState("");
  const [manualOfficerDesignation, setManualOfficerDesignation] = useState("");
  const [takenOverStaffId, setTakenOverStaffId] = useState("");
  const [manualName, setManualName] = useState("");
  const [manualDesignation, setManualDesignation] = useState("");
  const [manualContact, setManualContact] = useState("");
  const [focalPerson, setFocalPerson] = useState("");
  const [rows, setRows] = useState(() => tablets
    .filter((t) => initialDeviceIds.includes(t.id) && t.status === "In Stock")
    .map((t) => ({ tabletId: t.id, counter: "", date: todayISO(), status: "Working" }))
  );
  const [deviceSearch, setDeviceSearch] = useState("");
  const [barcodeRows, setBarcodeRows] = useState([]); // [{serialNumber, counter, date, status}]
  const [kitRows, setKitRows] = useState([]); // [{itemId, boxes, counter, date, status}]
  const [issuingWarehouseId, setIssuingWarehouseId] = useState(hospitals[0]?.id || "");

  const availableTablets = tablets.filter((t) => t.status === "In Stock");
  const filteredAvailableTablets = availableTablets.filter((t) => matchesQuery(deviceHaystack(t, hospitals, staff), deviceSearch));
  const eligibleStaff = staff.filter((s) => s.hospitalId === hospitalId);
  const hospital = hospitals.find((h) => h.id === hospitalId);
  const isOfficerManual = handingOverOfficerId === "__manual__";
  const selectedOfficer = handoverOfficers.find((o) => o.id === handingOverOfficerId);
  const handingOverName = isOfficerManual ? manualOfficerName : (selectedOfficer?.name || "");
  const handingOverDesignation = isOfficerManual ? manualOfficerDesignation : (selectedOfficer?.designation || "");
  const isManual = takenOverStaffId === "__manual__";
  const selectedStaff = eligibleStaff.find((s) => s.id === takenOverStaffId);
  const takenOverName = isManual ? manualName : (selectedStaff?.name || "");
  const takenOverDesignation = isManual ? manualDesignation : (selectedStaff?.designation || "");
  const takenOverContact = isManual ? manualContact : "";
  const rdtKitItems = items.filter((i) => (i.name || "").toLowerCase().includes("rdt"));
  const kitItemOptions = rdtKitItems.length > 0 ? rdtKitItems : items;
  const stockAt = (itemId, whId) => stockLevels.find((s) => s.itemId === itemId && s.hospitalId === whId)?.quantity || 0;

  const toggleDevice = (t) => setRows((prev) =>
    prev.some((r) => r.tabletId === t.id)
      ? prev.filter((r) => r.tabletId !== t.id)
      : [...prev, { tabletId: t.id, counter: "", date: letterDate, status: "Working" }]
  );
  const updateRow = (id, patch) => setRows((prev) => prev.map((r) => (r.tabletId === id ? { ...r, ...patch } : r)));
  const selectAllFiltered = () => setRows((prev) => {
    const existingIds = new Set(prev.map((r) => r.tabletId));
    const toAdd = filteredAvailableTablets.filter((t) => !existingIds.has(t.id))
      .map((t) => ({ tabletId: t.id, counter: "", date: letterDate, status: "Working" }));
    return [...prev, ...toAdd];
  });
  const clearAllFiltered = () => setRows((prev) => {
    const filteredIds = new Set(filteredAvailableTablets.map((t) => t.id));
    return prev.filter((r) => !filteredIds.has(r.tabletId));
  });

  const addBarcodeRow = () => setBarcodeRows((prev) => [...prev, { serialNumber: "", counter: "", date: letterDate, status: "Working" }]);
  const updateBarcodeRow = (idx, patch) => setBarcodeRows((prev) => prev.map((r, i) => (i === idx ? { ...r, ...patch } : r)));
  const removeBarcodeRow = (idx) => setBarcodeRows((prev) => prev.filter((_, i) => i !== idx));

  const addKitRow = () => setKitRows((prev) => [...prev, { itemId: kitItemOptions[0]?.id || "", boxes: 1, counter: "", date: letterDate, status: "Working" }]);
  const updateKitRow = (idx, patch) => setKitRows((prev) => prev.map((r, i) => (i === idx ? { ...r, ...patch } : r)));
  const removeKitRow = (idx) => setKitRows((prev) => prev.filter((_, i) => i !== idx));

  const totalHandoverCount = rows.length + barcodeRows.filter((r) => r.serialNumber.trim()).length + kitRows.filter((r) => r.itemId && r.boxes > 0).length;
  const canPreview = hospitalId && handingOverName.trim() && takenOverName.trim() && totalHandoverCount > 0;
  const includedTypeLabels = [
    rows.length > 0 && "Android Tablet Device(s)",
    barcodeRows.filter((r) => r.serialNumber.trim()).length > 0 && "Barcode Roll(s)",
    kitRows.filter((r) => r.itemId && r.boxes > 0).length > 0 && "RDT Kit Box(es)",
  ].filter(Boolean);
  const typesText = includedTypeLabels.length <= 1
    ? (includedTypeLabels[0] || "Item(s)")
    : includedTypeLabels.slice(0, -1).join(", ") + " and " + includedTypeLabels[includedTypeLabels.length - 1];
  const subjectText = `Handing-Over of ${numWord(totalHandoverCount)} (${pad2(totalHandoverCount)}) ${typesText} for Data Entry / Screening under "Prime Minister Programme for the Elimination of Hepatitis C Infection".`;

  function handleConfirm() {
    onConfirm({
      refNo, letterDate, hospitalId, handingOverName, handingOverDesignation,
      takenOverStaffId: isManual ? null : takenOverStaffId, takenOverName, takenOverDesignation, takenOverContact,
      focalPerson, rows,
      barcodeRows: barcodeRows.filter((r) => r.serialNumber.trim()),
      kitRows: kitRows.filter((r) => r.itemId && Number(r.boxes) > 0),
      issuingWarehouseId,
    });
    onClose();
  }

  return (
    <Modal title={step === "form" ? "Generate handover letter" : "Handover letter preview"} onClose={onClose} width="max-w-3xl">
      <style>{`
        @page { size: A4; margin: 15mm; }
        @media print {
          body * { visibility: hidden; }
          .print-area, .print-area * { visibility: visible; }
          .print-area { position: absolute; top: 0; left: 0; width: 100%; padding: 0; margin: 0; border: none !important; box-shadow: none !important; }
          .no-print { display: none !important; }
        }
      `}</style>

      {step === "form" && (
        <div className="flex flex-col gap-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <Field label="Reference / F. No"><TextInput value={refNo} onChange={(e) => setRefNo(e.target.value)} placeholder="1-2025/26/Hep-C/Proc/" /></Field>
            <Field label="Letter date"><TextInput type="date" value={letterDate} onChange={(e) => setLetterDate(e.target.value)} /></Field>
            <Field label="Hospital" required className="col-span-2">
              <Select value={hospitalId} onChange={(e) => { setHospitalId(e.target.value); setTakenOverStaffId(""); }}>
                {hospitals.map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
              </Select>
            </Field>
          </div>

          <div className="rounded-md border border-slate-200 p-3">
            <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Handed over by</p>
            <Field label="Officer" required>
              <Select value={handingOverOfficerId} onChange={(e) => setHandingOverOfficerId(e.target.value)}>
                <option value="">Select handing-over officer...</option>
                {handoverOfficers.map((o) => <option key={o.id} value={o.id}>{o.name} - {o.designation}</option>)}
                <option value="__manual__">Enter manually...</option>
              </Select>
            </Field>
            {isOfficerManual && (
              <div className="mt-3 grid grid-cols-1 sm:grid-cols-2 gap-3">
                <Field label="Name" required><TextInput value={manualOfficerName} onChange={(e) => setManualOfficerName(e.target.value)} placeholder="e.g. Wajahat Ahmed" /></Field>
                <Field label="Designation"><TextInput value={manualOfficerDesignation} onChange={(e) => setManualOfficerDesignation(e.target.value)} placeholder="e.g. IT / Data Officer" /></Field>
              </div>
            )}
          </div>

          <div className="rounded-md border border-slate-200 p-3">
            <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Taken over by</p>
            <Field label="Person" required>
              <Select value={takenOverStaffId} onChange={(e) => setTakenOverStaffId(e.target.value)}>
                <option value="">Select hospital staff...</option>
                {eligibleStaff.map((s) => <option key={s.id} value={s.id}>{s.name}{s.designation ? ` - ${s.designation}` : ""}</option>)}
                <option value="__manual__">Enter manually...</option>
              </Select>
            </Field>
            {isManual && (
              <div className="mt-3 grid grid-cols-2 gap-3">
                <Field label="Name" required><TextInput value={manualName} onChange={(e) => setManualName(e.target.value)} /></Field>
                <Field label="Designation"><TextInput value={manualDesignation} onChange={(e) => setManualDesignation(e.target.value)} /></Field>
                <Field label="Contact No." className="col-span-2"><TextInput value={manualContact} onChange={(e) => setManualContact(e.target.value)} /></Field>
              </div>
            )}
          </div>

          <Field label="Focal person supervising usage (optional)">
            <TextInput value={focalPerson} onChange={(e) => setFocalPerson(e.target.value)} placeholder="e.g. Mr. Ihtisham Afzal Khan" />
          </Field>

          <div>
            <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
              <p className="text-xs font-semibold uppercase text-slate-400">
                Devices ({rows.length} selected) - only devices currently "In Stock" are shown
              </p>
              {availableTablets.length > 0 && (
                <div className="flex gap-2">
                  <button type="button" onClick={selectAllFiltered} className="text-xs font-medium text-slate-600 hover:text-slate-900 hover:underline">Select all{deviceSearch ? " filtered" : ""}</button>
                  <span className="text-xs text-slate-300">|</span>
                  <button type="button" onClick={clearAllFiltered} className="text-xs font-medium text-slate-600 hover:text-slate-900 hover:underline">Clear{deviceSearch ? " filtered" : ""}</button>
                </div>
              )}
            </div>
            {availableTablets.length === 0 ? (
              <p className="rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-700">No devices with status "In Stock". Use "Takeover device" first to bring devices into a warehouse.</p>
            ) : (
              <>
                <div className="relative mb-2">
                  <Search size={14} className="absolute left-2.5 top-2.5 text-slate-400" />
                  <TextInput placeholder="Search by IMEI, hospital, tag, comment..." value={deviceSearch} onChange={(e) => setDeviceSearch(e.target.value)} className="pl-8" />
                </div>
                {filteredAvailableTablets.length === 0 ? (
                  <p className="rounded-md bg-slate-50 px-3 py-2 text-xs text-slate-400">No devices match "{deviceSearch}".</p>
                ) : (
                  <div className="flex flex-col gap-2 max-h-72 overflow-y-auto pr-1">
                    {filteredAvailableTablets.map((t) => {
                      const row = rows.find((r) => r.tabletId === t.id);
                      const checked = !!row;
                      return (
                        <div key={t.id} className={cx("rounded-md border p-2.5", checked ? "border-slate-900 bg-slate-50" : "border-slate-200")}>
                          <label className="flex items-center gap-2 text-sm">
                            <input type="checkbox" checked={checked} onChange={() => toggleDevice(t)} />
                            <span className="font-medium text-slate-800">{t.serialNumber}</span>
                            <span className="text-xs text-slate-400">IVAS Tablet</span>
                          </label>
                          {checked && (
                            <div className="mt-2 grid grid-cols-3 gap-2 pl-6">
                              <TextInput placeholder="Counter (e.g. OPD Counter - Ground Floor)" value={row.counter} onChange={(e) => updateRow(t.id, { counter: e.target.value })} className="col-span-3 sm:col-span-1" />
                              <TextInput type="date" value={row.date} onChange={(e) => updateRow(t.id, { date: e.target.value })} />
                              <TextInput placeholder="Status (e.g. Working)" value={row.status} onChange={(e) => updateRow(t.id, { status: e.target.value })} />
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                )}
              </>
            )}
          </div>

          <div className="rounded-md border border-slate-200 p-3">
            <div className="mb-2 flex items-center justify-between">
              <p className="text-xs font-semibold uppercase text-slate-400">Barcode rolls (optional)</p>
              <Btn type="button" className="py-1 px-2 text-xs" onClick={addBarcodeRow}><Plus size={13} /> Add roll</Btn>
            </div>
            {barcodeRows.length === 0 ? (
              <p className="text-xs text-slate-400">No barcode rolls added. Only the serial/series number is recorded for these.</p>
            ) : (
              <div className="flex flex-col gap-2">
                {barcodeRows.map((row, idx) => (
                  <div key={idx} className="grid grid-cols-1 sm:grid-cols-[2fr_1fr_1fr_1fr_auto] gap-2 items-center">
                    <TextInput placeholder="Serial / series number" value={row.serialNumber} onChange={(e) => updateBarcodeRow(idx, { serialNumber: e.target.value })} />
                    <TextInput placeholder="Counter" value={row.counter} onChange={(e) => updateBarcodeRow(idx, { counter: e.target.value })} />
                    <TextInput type="date" value={row.date} onChange={(e) => updateBarcodeRow(idx, { date: e.target.value })} />
                    <TextInput placeholder="Status" value={row.status} onChange={(e) => updateBarcodeRow(idx, { status: e.target.value })} />
                    <button type="button" onClick={() => removeBarcodeRow(idx)} className="justify-self-start rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600"><Trash2 size={14} /></button>
                  </div>
                ))}
              </div>
            )}
          </div>

          <div className="rounded-md border border-slate-200 p-3">
            <div className="mb-2 flex items-center justify-between">
              <p className="text-xs font-semibold uppercase text-slate-400">RDT kit boxes (optional, 30 kits per box)</p>
              <Btn type="button" className="py-1 px-2 text-xs" disabled={kitItemOptions.length === 0} onClick={addKitRow}><Plus size={13} /> Add box line</Btn>
            </div>
            {kitItemOptions.length === 0 ? (
              <p className="text-xs text-amber-600">No RDT Kit item exists yet in Inventory Items. Add one there first (category "RDT Kits") to hand out boxes here.</p>
            ) : (
              <>
                <Field label="Issuing warehouse" className="mb-2">
                  <Select value={issuingWarehouseId} onChange={(e) => setIssuingWarehouseId(e.target.value)}>
                    {hospitals.map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
                  </Select>
                </Field>
                {kitRows.length === 0 ? (
                  <p className="text-xs text-slate-400">No RDT kit boxes added yet.</p>
                ) : (
                  <div className="flex flex-col gap-2">
                    {kitRows.map((row, idx) => {
                      const stock = stockAt(row.itemId, issuingWarehouseId);
                      return (
                        <div key={idx} className="rounded-md bg-slate-50 p-2.5">
                          <div className="grid grid-cols-1 sm:grid-cols-[2fr_1fr_auto] gap-2 items-center">
                            <Select value={row.itemId} onChange={(e) => updateKitRow(idx, { itemId: e.target.value })}>
                              {kitItemOptions.map((it) => <option key={it.id} value={it.id}>{it.name}</option>)}
                            </Select>
                            <TextInput type="number" min={1} placeholder="Boxes" value={row.boxes} onChange={(e) => updateKitRow(idx, { boxes: Number(e.target.value) })} />
                            <button type="button" onClick={() => removeKitRow(idx)} className="justify-self-start rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600"><Trash2 size={14} /></button>
                          </div>
                          <p className="mt-1 text-xs text-slate-400">Available at issuing warehouse: {stock} box{stock === 1 ? "" : "es"}{Number(row.boxes) > stock ? " - not enough stock" : ""}</p>
                          <div className="mt-2 grid grid-cols-3 gap-2">
                            <TextInput placeholder="Counter" value={row.counter} onChange={(e) => updateKitRow(idx, { counter: e.target.value })} />
                            <TextInput type="date" value={row.date} onChange={(e) => updateKitRow(idx, { date: e.target.value })} />
                            <TextInput placeholder="Status" value={row.status} onChange={(e) => updateKitRow(idx, { status: e.target.value })} />
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}
              </>
            )}
          </div>

          <div className="flex justify-end gap-2">
            <Btn onClick={onClose}>Cancel</Btn>
            <Btn variant="primary" disabled={!canPreview} onClick={() => setStep("preview")}>
              <FileText size={15} /> Preview letter
            </Btn>
          </div>
        </div>
      )}

      {step === "preview" && (
        <div>
          <div className="print-area rounded-md border border-slate-300 bg-white p-6 text-[13px] leading-relaxed text-slate-900" style={{ fontFamily: "Georgia, 'Times New Roman', serif" }}>
            <div className="text-center">
              <p className="font-bold">GOVERNMENT OF PAKISTAN</p>
              <p className="font-semibold">Ministry of National Health Services, Regulations &amp; Coordination,</p>
              <p>3rd Floor Kohsar Block, New Pak Secretariat, Islamabad</p>
              <p className="tracking-widest">**********</p>
            </div>
            <div className="mt-4 flex justify-between text-sm">
              <p>F. No: {refNo || "_______________"}</p>
              <p>Islamabad, the {formatLetterDate(letterDate)}</p>
            </div>
            <p className="mt-4"><span className="font-semibold underline">Subject:</span> <span className="font-semibold underline">{subjectText}</span></p>
            <p className="mt-3">
              I, <b>{handingOverName}</b>{handingOverDesignation && <>, Designation <b>{handingOverDesignation}</b></>} (Hep-C Elimination Program) is hereby handing over {numWord(totalHandoverCount)} ({pad2(totalHandoverCount)}) {typesText} to <b>{takenOverName}</b> with following details: -
            </p>
            <table className="mt-3 w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50">
                  <th className="border border-slate-800 p-1.5">S.#</th>
                  <th className="border border-slate-800 p-1.5">Item Description</th>
                  <th className="border border-slate-800 p-1.5">Serial No./IMEI No.</th>
                  <th className="border border-slate-800 p-1.5">Counter</th>
                  <th className="border border-slate-800 p-1.5">Handing over Date</th>
                  <th className="border border-slate-800 p-1.5">Status</th>
                </tr>
              </thead>
              <tbody>
                {combineHandoverRows({
                  rows, tablets,
                  barcodeRows: barcodeRows.filter((r) => r.serialNumber.trim()),
                  kitRows: kitRows.filter((r) => r.itemId && Number(r.boxes) > 0),
                  items,
                }).map((r, i) => (
                  <tr key={i}>
                    <td className="border border-slate-800 p-1.5 text-center">{i + 1}.</td>
                    <td className="border border-slate-800 p-1.5">{r.description}</td>
                    <td className="border border-slate-800 p-1.5">{r.serial}</td>
                    <td className="border border-slate-800 p-1.5">{r.counter}</td>
                    <td className="border border-slate-800 p-1.5 text-center">{fmtDate(r.date)}</td>
                    <td className="border border-slate-800 p-1.5">{r.status}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <p className="mt-3">
              The above item(s) shall be utilized exclusively for data entry, screening and related activities under the Hepatitis C Elimination Program{focalPerson ? <> under the supervision of focal person <b>{focalPerson}</b></> : ""} from {hospital?.name}.
            </p>
            <div className="mt-10 grid grid-cols-2 gap-6 text-sm">
              <div>
                <p className="font-semibold">HANDED OVER BY</p>
                <div className="mt-11" />
                <p className="mt-1">Name: {handingOverName}</p>
                <p>Designation: {handingOverDesignation || "-"}</p>
                <p className="mt-4">On behalf of.</p>
                <p className="font-semibold">PM's Hepatitis C Elimination Program</p>
                <p className="font-semibold">Ministry of NHSR&amp;C</p>
              </div>
              <div>
                <p className="font-semibold">TAKEN OVER BY</p>
                <div className="mt-11" />
                <p className="mt-1">Name: {takenOverName}</p>
                <p>Designation: {takenOverDesignation || "-"}</p>
                <p>Contact No.: {takenOverContact || "-"}</p>
                <p className="mt-4">On behalf of.</p>
                <p className="font-semibold">{hospital?.name}</p>
                {hospital?.location && <p>{hospital.location}</p>}
              </div>
            </div>
          </div>

          <div className="no-print mt-4 flex justify-between gap-2">
            <Btn onClick={() => setStep("form")}><ArrowLeft size={15} /> Back to form</Btn>
            <div className="flex flex-wrap justify-end gap-2">
              <Btn onClick={() => window.print()}><Printer size={15} /> Print</Btn>
              <Btn
                onClick={() => downloadLetterWord(
                  buildLetterHTML({ refNo, letterDate, hospitalName: hospital?.name || "", hospitalLocation: hospital?.location || "", handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, focalPerson, rows, tablets, barcodeRows: barcodeRows.filter((r) => r.serialNumber.trim()), kitRows: kitRows.filter((r) => r.itemId && Number(r.boxes) > 0), items }),
                  `Handover-Letter-${(refNo || todayISO()).replace(/[^\w-]+/g, "_")}.doc`
                )}
              >
                <FileText size={15} /> Export Word
              </Btn>
              <Btn
                onClick={() => downloadLetterHTML(
                  buildLetterHTML({ refNo, letterDate, hospitalName: hospital?.name || "", hospitalLocation: hospital?.location || "", handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, focalPerson, rows, tablets, barcodeRows: barcodeRows.filter((r) => r.serialNumber.trim()), kitRows: kitRows.filter((r) => r.itemId && Number(r.boxes) > 0), items }),
                  `Handover-Letter-${(refNo || todayISO()).replace(/[^\w-]+/g, "_")}.html`
                )}
              >
                <Download size={15} /> Export PDF
              </Btn>
              <Btn variant="primary" onClick={handleConfirm}><Send size={15} /> Confirm handover</Btn>
            </div>
          </div>
          <p className="no-print mt-2 text-xs text-slate-400">
            "Print" opens your browser's print dialog directly. If it doesn't respond (some browsers block printing from embedded previews), use "Export PDF" - it downloads a print-ready file; open it and choose "Save as PDF" from its print dialog. "Export Word" downloads an editable .doc file that opens directly in Microsoft Word.
          </p>
        </div>
      )}
    </Modal>
  );
}

/* ---------------------------------------------------------------------- */
/* Replacement Letter - old device swapped for a new device                */
/* ---------------------------------------------------------------------- */

function buildReplacementLetterHTML({ refNo, letterDate, hospitalName, hospitalLocation, handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, rows, tablets }) {
  const subjectText = `Replacement of ${numWord(rows.length)} (${pad2(rows.length)}) Android Tablet Device${rows.length > 1 ? "s" : ""} under &quot;Prime Minister Programme for the Elimination of Hepatitis C Infection&quot;.`;
  const tableRows = rows.map((r, i) => {
    const oldT = tablets.find((x) => x.id === r.oldTabletId);
    const newT = tablets.find((x) => x.id === r.newTabletId);
    return `<tr>
      <td style="border:1px solid #1e293b;padding:6px;text-align:center;">${i + 1}.</td>
      <td style="border:1px solid #1e293b;padding:6px;">${oldT?.serialNumber || ""}</td>
      <td style="border:1px solid #1e293b;padding:6px;">${newT?.serialNumber || ""}</td>
      <td style="border:1px solid #1e293b;padding:6px;">${r.reason || ""}</td>
      <td style="border:1px solid #1e293b;padding:6px;">${r.counter || ""}</td>
      <td style="border:1px solid #1e293b;padding:6px;text-align:center;">${fmtDate(r.date)}</td>
      <td style="border:1px solid #1e293b;padding:6px;">${r.status || ""}</td>
    </tr>`;
  }).join("");

  return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8" />
<title>Replacement Letter ${refNo || ""}</title>
<style>
  @page { size: A4; margin: 20mm; }
  body { font-family: Georgia, 'Times New Roman', serif; font-size: 13px; line-height: 1.6; color: #0f172a; max-width: 800px; margin: 0 auto; padding: 24px; }
  table { border-collapse: collapse; width: 100%; font-size: 11px; margin-top: 12px; }
  .center { text-align: center; }
  .bold { font-weight: bold; }
  .underline { text-decoration: underline; }
  .row { display: flex; justify-content: space-between; margin-top: 16px; }
  .sig-grid { display: flex; justify-content: space-between; gap: 24px; margin-top: 48px; }
  .sig-line { margin-top: 44px; }
  @media print { body { padding: 0; } }
</style>
</head>
<body>
  <div class="center">
    <p class="bold">GOVERNMENT OF PAKISTAN</p>
    <p class="bold">Ministry of National Health Services, Regulations &amp; Coordination,</p>
    <p>3rd Floor Kohsar Block, New Pak Secretariat, Islamabad</p>
    <p style="letter-spacing:3px;">**********</p>
  </div>
  <div class="row">
    <p>F. No: ${refNo || "_______________"}</p>
    <p>Islamabad, the ${formatLetterDate(letterDate)}</p>
  </div>
  <p><span class="bold underline">Subject:</span> <span class="bold underline">${subjectText}</span></p>
  <p>I, <b>${handingOverName}</b>${handingOverDesignation ? `, Designation <b>${handingOverDesignation}</b>` : ""} (Hep-C Elimination Program) am hereby replacing the following faulty/damaged device(s) at <b>${hospitalName}</b> and handing over the replacement device(s) to <b>${takenOverName}</b> with following details: -</p>
  <table>
    <thead><tr style="background:#f8fafc;">
      <th style="border:1px solid #1e293b;padding:6px;">S.#</th>
      <th style="border:1px solid #1e293b;padding:6px;">Old Device<br/>IMEI (Returned)</th>
      <th style="border:1px solid #1e293b;padding:6px;">New Device<br/>IMEI (Issued)</th>
      <th style="border:1px solid #1e293b;padding:6px;">Reason for Replacement</th>
      <th style="border:1px solid #1e293b;padding:6px;">Counter</th>
      <th style="border:1px solid #1e293b;padding:6px;">Replacement Date</th>
      <th style="border:1px solid #1e293b;padding:6px;">Status</th>
    </tr></thead>
    <tbody>${tableRows}</tbody>
  </table>
  <p style="margin-top:12px;">The replacement device(s) shall be utilized exclusively for data entry of citizens/individuals related to Hepatitis C screening, testing, and treatment at ${hospitalName}. The returned/faulty device(s) shall be taken back into program custody for inspection and repair.</p>
  <div class="sig-grid">
    <div>
      <p class="bold">HANDED OVER BY</p>
      <div class="sig-line"></div>
      <p>Name: ${handingOverName}</p>
      <p>Designation: ${handingOverDesignation || "-"}</p>
      <p style="margin-top:16px;">On behalf of.</p>
      <p class="bold">PM's Hepatitis C Elimination Program</p>
      <p class="bold">Ministry of NHSR&amp;C</p>
    </div>
    <div>
      <p class="bold">TAKEN OVER BY</p>
      <div class="sig-line"></div>
      <p>Name: ${takenOverName}</p>
      <p>Designation: ${takenOverDesignation || "-"}</p>
      <p>Contact No.: ${takenOverContact || "-"}</p>
      <p style="margin-top:16px;">On behalf of.</p>
      <p class="bold">${hospitalName}</p>
      ${hospitalLocation ? `<p>${hospitalLocation}</p>` : ""}
    </div>
  </div>
</body>
</html>`;
}

function ReplacementLetterModal({ tablets, hospitals, staff, handoverOfficers = [], onConfirm, onClose }) {
  const [step, setStep] = useState("form"); // 'form' | 'preview'
  const [refNo, setRefNo] = useState("");
  const [letterDate, setLetterDate] = useState(todayISO());
  const [hospitalId, setHospitalId] = useState(hospitals[0]?.id || "");
  const [handingOverOfficerId, setHandingOverOfficerId] = useState("");
  const [manualOfficerName, setManualOfficerName] = useState("");
  const [manualOfficerDesignation, setManualOfficerDesignation] = useState("");
  const [takenOverStaffId, setTakenOverStaffId] = useState("");
  const [manualName, setManualName] = useState("");
  const [manualDesignation, setManualDesignation] = useState("");
  const [manualContact, setManualContact] = useState("");
  const [rows, setRows] = useState([]); // [{oldTabletId, newTabletId, reason, counter, date, status, oldStatus}]
  const [deviceSearch, setDeviceSearch] = useState("");

  const assignedAtHospital = tablets.filter((t) => t.status === "Assigned" && t.currentHospitalId === hospitalId);
  const filteredAssignedAtHospital = assignedAtHospital.filter((t) => matchesQuery(deviceHaystack(t, hospitals, staff), deviceSearch));
  const availableTablets = tablets.filter((t) => t.status === "In Stock");
  const eligibleStaff = staff.filter((s) => s.hospitalId === hospitalId);
  const hospital = hospitals.find((h) => h.id === hospitalId);
  const isOfficerManual = handingOverOfficerId === "__manual__";
  const selectedOfficer = handoverOfficers.find((o) => o.id === handingOverOfficerId);
  const handingOverName = isOfficerManual ? manualOfficerName : (selectedOfficer?.name || "");
  const handingOverDesignation = isOfficerManual ? manualOfficerDesignation : (selectedOfficer?.designation || "");
  const isManual = takenOverStaffId === "__manual__";
  const selectedStaff = eligibleStaff.find((s) => s.id === takenOverStaffId);
  const takenOverName = isManual ? manualName : (selectedStaff?.name || "");
  const takenOverDesignation = isManual ? manualDesignation : (selectedStaff?.designation || "");
  const takenOverContact = isManual ? manualContact : "";
  const usedNewIds = rows.map((r) => r.newTabletId).filter(Boolean);

  const toggleOld = (t) => setRows((prev) =>
    prev.some((r) => r.oldTabletId === t.id)
      ? prev.filter((r) => r.oldTabletId !== t.id)
      : [...prev, { oldTabletId: t.id, newTabletId: "", reason: "", counter: "", date: letterDate, status: "Working", oldStatus: "Damaged" }]
  );
  const updateRow = (oldId, patch) => setRows((prev) => prev.map((r) => (r.oldTabletId === oldId ? { ...r, ...patch } : r)));

  const canPreview = hospitalId && handingOverName.trim() && takenOverName.trim() && rows.length > 0 && rows.every((r) => r.newTabletId);
  const subjectText = `Replacement of ${numWord(rows.length)} (${pad2(rows.length)}) Android Tablet Device${rows.length > 1 ? "s" : ""} under "Prime Minister Programme for the Elimination of Hepatitis C Infection".`;

  function handleConfirm() {
    onConfirm({
      refNo, letterDate, hospitalId, handingOverName, handingOverDesignation,
      takenOverStaffId: isManual ? null : takenOverStaffId, takenOverName, takenOverDesignation, takenOverContact,
      rows,
    });
    onClose();
  }

  return (
    <Modal title={step === "form" ? "Generate replacement letter" : "Replacement letter preview"} onClose={onClose} width="max-w-3xl">
      <style>{`
        @page { size: A4; margin: 15mm; }
        @media print {
          body * { visibility: hidden; }
          .print-area, .print-area * { visibility: visible; }
          .print-area { position: absolute; top: 0; left: 0; width: 100%; padding: 0; margin: 0; border: none !important; box-shadow: none !important; }
          .no-print { display: none !important; }
        }
      `}</style>

      {step === "form" && (
        <div className="flex flex-col gap-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <Field label="Reference / F. No"><TextInput value={refNo} onChange={(e) => setRefNo(e.target.value)} /></Field>
            <Field label="Letter date"><TextInput type="date" value={letterDate} onChange={(e) => setLetterDate(e.target.value)} /></Field>
            <Field label="Hospital" required className="col-span-2">
              <Select value={hospitalId} onChange={(e) => { setHospitalId(e.target.value); setTakenOverStaffId(""); setRows([]); setDeviceSearch(""); }}>
                {hospitals.map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
              </Select>
            </Field>
          </div>

          <div className="rounded-md border border-slate-200 p-3">
            <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Handed over by</p>
            <Field label="Officer" required>
              <Select value={handingOverOfficerId} onChange={(e) => setHandingOverOfficerId(e.target.value)}>
                <option value="">Select handing-over officer...</option>
                {handoverOfficers.map((o) => <option key={o.id} value={o.id}>{o.name} - {o.designation}</option>)}
                <option value="__manual__">Enter manually...</option>
              </Select>
            </Field>
            {isOfficerManual && (
              <div className="mt-3 grid grid-cols-1 sm:grid-cols-2 gap-3">
                <Field label="Name" required><TextInput value={manualOfficerName} onChange={(e) => setManualOfficerName(e.target.value)} placeholder="e.g. Wajahat Ahmed" /></Field>
                <Field label="Designation"><TextInput value={manualOfficerDesignation} onChange={(e) => setManualOfficerDesignation(e.target.value)} placeholder="e.g. IT / Data Officer" /></Field>
              </div>
            )}
          </div>

          <div className="rounded-md border border-slate-200 p-3">
            <p className="mb-2 text-xs font-semibold uppercase text-slate-400">Taken over by (receiving replacement)</p>
            <Field label="Person" required>
              <Select value={takenOverStaffId} onChange={(e) => setTakenOverStaffId(e.target.value)}>
                <option value="">Select hospital staff...</option>
                {eligibleStaff.map((s) => <option key={s.id} value={s.id}>{s.name}{s.designation ? ` - ${s.designation}` : ""}</option>)}
                <option value="__manual__">Enter manually...</option>
              </Select>
            </Field>
            {isManual && (
              <div className="mt-3 grid grid-cols-2 gap-3">
                <Field label="Name" required><TextInput value={manualName} onChange={(e) => setManualName(e.target.value)} /></Field>
                <Field label="Designation"><TextInput value={manualDesignation} onChange={(e) => setManualDesignation(e.target.value)} /></Field>
                <Field label="Contact No." className="col-span-2"><TextInput value={manualContact} onChange={(e) => setManualContact(e.target.value)} /></Field>
              </div>
            )}
          </div>

          <div>
            <p className="mb-2 text-xs font-semibold uppercase text-slate-400">
              Devices to replace ({rows.length} selected) - devices currently Assigned at this hospital
            </p>
            {!hospitalId ? (
              <p className="text-xs text-slate-400">Select a hospital first.</p>
            ) : assignedAtHospital.length === 0 ? (
              <p className="rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-700">No devices are currently Assigned at this hospital.</p>
            ) : (
              <>
                <div className="relative mb-2">
                  <Search size={14} className="absolute left-2.5 top-2.5 text-slate-400" />
                  <TextInput placeholder="Search by IMEI, hospital, tag, comment..." value={deviceSearch} onChange={(e) => setDeviceSearch(e.target.value)} className="pl-8" />
                </div>
                {filteredAssignedAtHospital.length === 0 ? (
                  <p className="rounded-md bg-slate-50 px-3 py-2 text-xs text-slate-400">No devices match "{deviceSearch}".</p>
                ) : (
              <div className="flex flex-col gap-2 max-h-80 overflow-y-auto pr-1">
                {filteredAssignedAtHospital.map((t) => {
                  const row = rows.find((r) => r.oldTabletId === t.id);
                  const checked = !!row;
                  const newOptions = availableTablets.filter((nt) => nt.id === row?.newTabletId || !usedNewIds.includes(nt.id));
                  return (
                    <div key={t.id} className={cx("rounded-md border p-2.5", checked ? "border-slate-900 bg-slate-50" : "border-slate-200")}>
                      <label className="flex items-center gap-2 text-sm">
                        <input type="checkbox" checked={checked} onChange={() => toggleOld(t)} />
                        <span className="font-medium text-slate-800">{t.serialNumber}</span>
                        <span className="text-xs text-slate-400">IVAS Tablet (old device)</span>
                      </label>
                      {checked && (
                        <div className="mt-2 flex flex-col gap-2 pl-6">
                          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                            <Field label="Replacement device" required>
                              {newOptions.length === 0 ? (
                                <p className="text-xs text-amber-600">No available "In Stock" devices left. Takeover a device first.</p>
                              ) : (
                                <Select value={row.newTabletId} onChange={(e) => updateRow(t.id, { newTabletId: e.target.value })}>
                                  <option value="">Select new device...</option>
                                  {newOptions.map((nt) => <option key={nt.id} value={nt.id}>{nt.serialNumber}</option>)}
                                </Select>
                              )}
                            </Field>
                            <Field label="Old device becomes">
                              <Select value={row.oldStatus} onChange={(e) => updateRow(t.id, { oldStatus: e.target.value })}>
                                {TABLET_STATUSES.filter((s) => s !== "Assigned").map((s) => <option key={s} value={s}>{s}</option>)}
                              </Select>
                            </Field>
                          </div>
                          <TextInput placeholder="Reason for replacement (e.g. screen damage, malfunction)" value={row.reason} onChange={(e) => updateRow(t.id, { reason: e.target.value })} />
                          <div className="grid grid-cols-3 gap-2">
                            <TextInput placeholder="Counter" value={row.counter} onChange={(e) => updateRow(t.id, { counter: e.target.value })} className="col-span-1" />
                            <TextInput type="date" value={row.date} onChange={(e) => updateRow(t.id, { date: e.target.value })} />
                            <TextInput placeholder="Status" value={row.status} onChange={(e) => updateRow(t.id, { status: e.target.value })} />
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
                )}
              </>
            )}
          </div>

          <div className="flex justify-end gap-2">
            <Btn onClick={onClose}>Cancel</Btn>
            <Btn variant="primary" disabled={!canPreview} onClick={() => setStep("preview")}>
              <FileText size={15} /> Preview letter
            </Btn>
          </div>
        </div>
      )}

      {step === "preview" && (
        <div>
          <div className="print-area rounded-md border border-slate-300 bg-white p-6 text-[13px] leading-relaxed text-slate-900" style={{ fontFamily: "Georgia, 'Times New Roman', serif" }}>
            <div className="text-center">
              <p className="font-bold">GOVERNMENT OF PAKISTAN</p>
              <p className="font-semibold">Ministry of National Health Services, Regulations &amp; Coordination,</p>
              <p>3rd Floor Kohsar Block, New Pak Secretariat, Islamabad</p>
              <p className="tracking-widest">**********</p>
            </div>
            <div className="mt-4 flex justify-between text-sm">
              <p>F. No: {refNo || "_______________"}</p>
              <p>Islamabad, the {formatLetterDate(letterDate)}</p>
            </div>
            <p className="mt-4"><span className="font-semibold underline">Subject:</span> <span className="font-semibold underline">{subjectText}</span></p>
            <p className="mt-3">
              I, <b>{handingOverName}</b>{handingOverDesignation && <>, Designation <b>{handingOverDesignation}</b></>} (Hep-C Elimination Program) am hereby replacing the following faulty/damaged device(s) at <b>{hospital?.name}</b> and handing over the replacement device(s) to <b>{takenOverName}</b> with following details: -
            </p>
            <table className="mt-3 w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50">
                  <th className="border border-slate-800 p-1.5">S.#</th>
                  <th className="border border-slate-800 p-1.5">Old Device IMEI (Returned)</th>
                  <th className="border border-slate-800 p-1.5">New Device IMEI (Issued)</th>
                  <th className="border border-slate-800 p-1.5">Reason for Replacement</th>
                  <th className="border border-slate-800 p-1.5">Counter</th>
                  <th className="border border-slate-800 p-1.5">Replacement Date</th>
                  <th className="border border-slate-800 p-1.5">Status</th>
                </tr>
              </thead>
              <tbody>
                {rows.map((r, i) => {
                  const oldT = tablets.find((x) => x.id === r.oldTabletId);
                  const newT = tablets.find((x) => x.id === r.newTabletId);
                  return (
                    <tr key={r.oldTabletId}>
                      <td className="border border-slate-800 p-1.5 text-center">{i + 1}.</td>
                      <td className="border border-slate-800 p-1.5">{oldT?.serialNumber}</td>
                      <td className="border border-slate-800 p-1.5">{newT?.serialNumber}</td>
                      <td className="border border-slate-800 p-1.5">{r.reason}</td>
                      <td className="border border-slate-800 p-1.5">{r.counter}</td>
                      <td className="border border-slate-800 p-1.5 text-center">{fmtDate(r.date)}</td>
                      <td className="border border-slate-800 p-1.5">{r.status}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
            <p className="mt-3">
              The replacement device(s) shall be utilized exclusively for data entry of citizens/individuals related to Hepatitis C screening, testing, and treatment at {hospital?.name}. The returned/faulty device(s) shall be taken back into program custody for inspection and repair.
            </p>
            <div className="mt-10 grid grid-cols-2 gap-6 text-sm">
              <div>
                <p className="font-semibold">HANDED OVER BY</p>
                <div className="mt-11" />
                <p className="mt-1">Name: {handingOverName}</p>
                <p>Designation: {handingOverDesignation || "-"}</p>
                <p className="mt-4">On behalf of.</p>
                <p className="font-semibold">PM's Hepatitis C Elimination Program</p>
                <p className="font-semibold">Ministry of NHSR&amp;C</p>
              </div>
              <div>
                <p className="font-semibold">TAKEN OVER BY</p>
                <div className="mt-11" />
                <p className="mt-1">Name: {takenOverName}</p>
                <p>Designation: {takenOverDesignation || "-"}</p>
                <p>Contact No.: {takenOverContact || "-"}</p>
                <p className="mt-4">On behalf of.</p>
                <p className="font-semibold">{hospital?.name}</p>
                {hospital?.location && <p>{hospital.location}</p>}
              </div>
            </div>
          </div>

          <div className="no-print mt-4 flex justify-between gap-2">
            <Btn onClick={() => setStep("form")}><ArrowLeft size={15} /> Back to form</Btn>
            <div className="flex flex-wrap justify-end gap-2">
              <Btn onClick={() => window.print()}><Printer size={15} /> Print</Btn>
              <Btn
                onClick={() => downloadLetterWord(
                  buildReplacementLetterHTML({ refNo, letterDate, hospitalName: hospital?.name || "", hospitalLocation: hospital?.location || "", handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, rows, tablets }),
                  `Replacement-Letter-${(refNo || todayISO()).replace(/[^\w-]+/g, "_")}.doc`
                )}
              >
                <FileText size={15} /> Export Word
              </Btn>
              <Btn
                onClick={() => downloadLetterHTML(
                  buildReplacementLetterHTML({ refNo, letterDate, hospitalName: hospital?.name || "", hospitalLocation: hospital?.location || "", handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, rows, tablets }),
                  `Replacement-Letter-${(refNo || todayISO()).replace(/[^\w-]+/g, "_")}.html`
                )}
              >
                <Download size={15} /> Export PDF
              </Btn>
              <Btn variant="primary" onClick={handleConfirm}><Send size={15} /> Confirm replacement</Btn>
            </div>
          </div>
          <p className="no-print mt-2 text-xs text-slate-400">
            "Print" opens your browser's print dialog directly. If it doesn't respond, use "Export PDF" - it downloads a print-ready file; open it and choose "Save as PDF". "Export Word" downloads an editable .doc file that opens directly in Microsoft Word.
          </p>
        </div>
      )}
    </Modal>
  );
}

/* ---------------------------------------------------------------------- */
/* Staff Tab                                                               */
/* ---------------------------------------------------------------------- */

function StaffTab({ data, update }) {
  const [search, setSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);

  const fields = data.staffFields || [];
  const cols = fields.filter((f) => f.showInTable);
  const filtered = data.staff.filter((s) => !search.trim() || matchesQuery(fields.map((f) => fieldDisplay(f, s, data)).join(" ").toLowerCase(), search));

  function save(s) {
    update((prev) => {
      const exists = prev.staff.some((x) => x.id === s.id);
      return { ...prev, staff: exists ? prev.staff.map((x) => (x.id === s.id ? s : x)) : [...prev.staff, s] };
    });
    setShowForm(false); setEditing(null);
  }

  function remove(id) {
    update((prev) => ({ ...prev, staff: prev.staff.filter((x) => x.id !== id) }));
  }

  const actions = (s) => (
    <div className="flex justify-end gap-1">
      <button title="Edit" className="rounded p-2 text-slate-400 hover:bg-slate-200 hover:text-slate-700" onClick={() => { setEditing(s); setShowForm(true); }}><Pencil size={15} /></button>
      <button title="Delete" className="rounded p-2 text-slate-400 hover:bg-red-100 hover:text-red-600" onClick={() => setConfirmDeleteId(s.id)}><Trash2 size={15} /></button>
    </div>
  );

  return (
    <div>
      <Toolbar title="Hospital staff" subtitle="Directory of staff eligible for tablet and asset assignment. Form fields are configurable in Admin Settings." search={search} setSearch={setSearch}>
        <Btn variant="primary" onClick={() => { setEditing(null); setShowForm(true); }}><Plus size={15} /> Add staff</Btn>
      </Toolbar>

      {data.staff.length === 0 ? (
        <EmptyState icon={Users} title="No staff registered yet" />
      ) : filtered.length === 0 ? (
        <EmptyState icon={Search} title="No staff match your search" />
      ) : (
        <>
          <div className="hidden md:block overflow-x-auto rounded-lg border border-slate-200 bg-white">
            <table className="w-full text-sm">
              <thead className="bg-slate-50 text-left text-xs uppercase text-slate-400">
                <tr>
                  {cols.map((f, i) => <th key={f.id} className={cx("py-2.5", i === 0 && "pl-4")}>{f.label}</th>)}
                  <th className="text-right pr-4">Actions</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((s) => (
                  <tr key={s.id} className="border-t border-slate-100 hover:bg-slate-50">
                    {cols.map((f, i) => (
                      <td key={f.id} className={cx("py-2.5", i === 0 ? "pl-4 font-medium text-slate-700" : "text-slate-600")}>{fieldDisplay(f, s, data)}</td>
                    ))}
                    <td className="pr-4">{actions(s)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="flex flex-col gap-3 md:hidden">
            {filtered.map((s) => (
              <div key={s.id} className="rounded-lg border border-slate-200 bg-white p-3">
                <div className="flex items-start justify-between gap-2">
                  <p className="font-medium text-slate-800">{cols[0] ? fieldDisplay(cols[0], s, data) : s.name}</p>
                  {actions(s)}
                </div>
                <dl className="mt-1 grid grid-cols-[auto_1fr] gap-x-3 gap-y-0.5 text-xs">
                  {cols.slice(1).map((f) => (
                    <Fragment key={f.id}><dt className="text-slate-400">{f.label}</dt><dd className="break-words text-slate-700">{fieldDisplay(f, s, data)}</dd></Fragment>
                  ))}
                </dl>
              </div>
            ))}
          </div>
        </>
      )}

      {showForm && <StaffFormModal staff={editing} data={data} onSave={save} onClose={() => { setShowForm(false); setEditing(null); }} />}
      {confirmDeleteId && (
        <ConfirmDialog
          message="Delete this staff member? This cannot be undone."
          onCancel={() => setConfirmDeleteId(null)}
          onConfirm={() => { remove(confirmDeleteId); setConfirmDeleteId(null); }}
        />
      )}
    </div>
  );
}

function StaffFormModal({ staff, data, onSave, onClose }) {
  const fields = data.staffFields || [];
  const [form, setForm] = useState(() => initialRecord(fields, data, staff || { id: uid("staff") }));
  return (
    <Modal title={staff ? "Edit staff member" : "Add staff member"} onClose={onClose}>
      <DynamicFields fields={fields} form={form} setForm={setForm} data={data} />
      <div className="mt-5 flex justify-end gap-2">
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn variant="primary" disabled={missingRequired(fields, form)} onClick={() => onSave(form)}>Save staff member</Btn>
      </div>
    </Modal>
  );
}

/* ---------------------------------------------------------------------- */
/* Settings / Admin Tab                                                    */
/* ---------------------------------------------------------------------- */

function SettingsTab({ data, update }) {
  const setCategories = (categories) => update((prev) => ({ ...prev, categories }));
  const setUnits = (units) => update((prev) => ({ ...prev, units }));
  const setDesignations = (designations) => update((prev) => ({ ...prev, designations }));
  const setDepartments = (departments) => update((prev) => ({ ...prev, departments }));
  const setSources = (sources) => update((prev) => ({ ...prev, sources }));
  const setHandoverOfficers = (handoverOfficers) => update((prev) => ({ ...prev, handoverOfficers }));
  const setWarehouseTypes = (warehouseTypes) => update((prev) => ({ ...prev, warehouseTypes }));
  const setStaffFields = (staffFields) => update((prev) => ({ ...prev, staffFields }));
  const setHospitalFields = (hospitalFields) => update((prev) => ({ ...prev, hospitalFields }));

  return (
    <div>
      <Toolbar title="Admin settings" subtitle="Configure master data used across the system - no code changes required." />
      <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
        <ConfigList
          label="Inventory categories"
          items={data.categories}
          extraFields={{
            initial: { name: "", group: "" },
            valid: (d) => d.name.trim(),
            display: (c) => `${c.name}${c.group ? ` (${c.group})` : ""}`,
            render: (d, setD) => (
              <div className="flex flex-1 gap-2">
                <TextInput placeholder="Category name" value={d.name} onChange={(e) => setD({ ...d, name: e.target.value })} />
                <TextInput placeholder="Group (optional)" value={d.group} onChange={(e) => setD({ ...d, group: e.target.value })} />
              </div>
            ),
          }}
          onAdd={(d) => {
            const id = uid("cat");
            setCategories([{ id, ...d }, ...data.categories]);
            return id;
          }}
          onEdit={(id, d) => setCategories(data.categories.map((c) => (c.id === id ? { ...c, ...d } : c)))}
          onDelete={(id) => setCategories(data.categories.filter((c) => c.id !== id))}
        />

        <ConfigList
          label="Units of measure"
          items={data.units}
          onAdd={(v) => setUnits([v, ...data.units])}
          onEdit={(id, v) => setUnits(data.units.map((u) => (u === id ? v : u)))}
          onDelete={(id) => setUnits(data.units.filter((u) => u !== id))}
        />

        <ConfigList
          label="Staff designations"
          items={data.designations}
          onAdd={(v) => setDesignations([v, ...data.designations])}
          onEdit={(id, v) => setDesignations(data.designations.map((d) => (d === id ? v : d)))}
          onDelete={(id) => setDesignations(data.designations.filter((d) => d !== id))}
        />

        <ConfigList
          label="Departments"
          items={data.departments}
          onAdd={(v) => setDepartments([v, ...data.departments])}
          onEdit={(id, v) => setDepartments(data.departments.map((d) => (d === id ? v : d)))}
          onDelete={(id) => setDepartments(data.departments.filter((d) => d !== id))}
        />

        <ConfigList
          label="Device handover / takeover sources"
          items={data.sources}
          onAdd={(v) => setSources([v, ...data.sources])}
          onEdit={(id, v) => setSources(data.sources.map((s) => (s === id ? v : s)))}
          onDelete={(id) => setSources(data.sources.filter((s) => s !== id))}
        />

        <ConfigList
          label="Handing-over officers"
          items={data.handoverOfficers}
          extraFields={{
            initial: { name: "", designation: "" },
            valid: (d) => d.name.trim(),
            display: (o) => `${o.name}${o.designation ? ` (${o.designation})` : ""}`,
            render: (d, setD) => (
              <div className="flex flex-1 gap-2">
                <TextInput placeholder="Name" value={d.name} onChange={(e) => setD({ ...d, name: e.target.value })} />
                <TextInput placeholder="Designation" value={d.designation} onChange={(e) => setD({ ...d, designation: e.target.value })} />
              </div>
            ),
          }}
          onAdd={(d) => {
            const id = uid("off");
            setHandoverOfficers([{ id, ...d }, ...data.handoverOfficers]);
            return id;
          }}
          onEdit={(id, d) => setHandoverOfficers(data.handoverOfficers.map((o) => (o.id === id ? { ...o, ...d } : o)))}
          onDelete={(id) => setHandoverOfficers(data.handoverOfficers.filter((o) => o.id !== id))}
        />

        <ConfigList
          label="Hospital / warehouse types"
          items={data.warehouseTypes || []}
          onAdd={(v) => setWarehouseTypes([...(data.warehouseTypes || []), v])}
          onEdit={(id, v) => update((prev) => ({ ...prev, warehouseTypes: prev.warehouseTypes.map((x) => (x === id ? v : x)), hospitals: prev.hospitals.map((h) => (h.type === id ? { ...h, type: v } : h)) }))}
          onDelete={(id) => setWarehouseTypes((data.warehouseTypes || []).filter((x) => x !== id))}
        />
      </div>

      <div className="mt-4 flex flex-col gap-4">
        <FieldBuilder
          title="Staff form fields"
          description="Add, rename, reorder or remove the fields shown when adding staff (e.g. phone number). Name and Hospital are core fields."
          fields={data.staffFields || []} onChange={setStaffFields}
          sources={["designations", "departments", "hospitals", "warehouseTypes", "custom"]}
        />
        <FieldBuilder
          title="Hospital / warehouse form fields"
          description="Choose which details are collected for each hospital or warehouse."
          fields={data.hospitalFields || []} onChange={setHospitalFields}
          sources={["warehouseTypes", "designations", "departments", "custom"]}
        />
      </div>
      <p className="mt-4 text-xs text-slate-400">
        Staff designations, departments and hospital types are lists above; the form field builders decide where they appear.
      </p>
    </div>
  );
}
