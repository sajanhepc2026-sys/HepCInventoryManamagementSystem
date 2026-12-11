// src/entry.jsx
import React from "react";
import { createRoot } from "react-dom/client";

// src/App.jsx
import { useState, useEffect, useMemo, useCallback, useRef, Fragment } from "react";
import * as XLSX from "xlsx";
import {
  LayoutDashboard,
  Package,
  ArrowLeftRight,
  Building2,
  Tablet as TabletIcon,
  Users,
  Settings,
  Plus,
  Pencil,
  Trash2,
  X,
  Search,
  AlertTriangle,
  ChevronDown,
  ArrowUpCircle,
  ArrowDownCircle,
  RefreshCcw,
  CornerDownLeft,
  ShieldAlert,
  Ban,
  Loader2,
  Boxes,
  ClipboardCheck,
  Send,
  History,
  Inbox,
  FileText,
  Printer,
  ArrowLeft,
  Download,
  Upload,
  Menu,
  MessageSquare,
  Tag,
  Check,
  Camera
} from "lucide-react";
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  ResponsiveContainer,
  PieChart,
  Pie,
  Cell,
  Legend
} from "recharts";
import { Fragment as Fragment2, jsx, jsxs } from "react/jsx-runtime";
var SUPABASE_URL = "https://frkbeuzymwuxnwohvmix.supabase.co";
var SUPABASE_ANON_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImZya2JldXp5bXd1eG53b2h2bWl4Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODM1ODI0NzQsImV4cCI6MjA5OTE1ODQ3NH0.W6qIF_XRQtpLcPpN7ECR6N-EA9jU5BSjuT6dmQ2iGgY";
var APP_STATE_ROW_ID = "main";
async function supabaseRequest(path, options = {}) {
  const res = await fetch(`${SUPABASE_URL}/rest/v1/${path}`, {
    ...options,
    headers: {
      apikey: SUPABASE_ANON_KEY,
      Authorization: `Bearer ${SUPABASE_ANON_KEY}`,
      "Content-Type": "application/json",
      Prefer: "return=representation",
      ...options.headers || {}
    }
  });
  if (!res.ok) {
    const text2 = await res.text().catch(() => "");
    throw new Error(`Supabase ${res.status}: ${text2 || res.statusText}`);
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
    body: JSON.stringify({ data })
  });
}
var TX_TYPES = [
  { id: "RECEIVE", label: "Receive Stock", dir: 1, icon: ArrowDownCircle, color: "#0F6E56" },
  { id: "ISSUE", label: "Issue Stock", dir: -1, icon: ArrowUpCircle, color: "#993C1D" },
  { id: "TRANSFER", label: "Transfer Stock", dir: 0, icon: ArrowLeftRight, color: "#185FA5" },
  { id: "ADJUST", label: "Adjust Stock", dir: null, icon: RefreshCcw, color: "#854F0B" },
  { id: "RETURN", label: "Return Stock", dir: 1, icon: CornerDownLeft, color: "#3B6D11" },
  { id: "DAMAGED", label: "Damaged Stock", dir: -1, icon: AlertTriangle, color: "#A32D2D" },
  { id: "LOST", label: "Lost Stock", dir: -1, icon: ShieldAlert, color: "#712B13" },
  { id: "DISPOSED", label: "Disposed Stock", dir: -1, icon: Ban, color: "#444441" }
];
var WAREHOUSE_TYPES = ["Central Warehouse", "Regional Warehouse", "Hospital Warehouse"];
var TABLET_STATUSES = ["In Stock", "Assigned", "Under Repair", "Damaged", "Lost", "Disposed"];
var DEFAULT_DATA = {
  categories: [
    { id: "cat-1", name: "RDT Kits", group: "Medical Supplies" },
    { id: "cat-2", name: "Tablets", group: "Equipment" },
    { id: "cat-3", name: "Blood Testing Devices", group: "Equipment" },
    { id: "cat-4", name: "Printers", group: "Equipment" },
    { id: "cat-5", name: "Barcode Scanners", group: "Equipment" }
  ],
  units: ["Piece", "Box", "Pack", "Kit", "Unit", "Carton"],
  hospitals: [
    { id: "wh-1", name: "Central Warehouse - Islamabad", type: "Central Warehouse", location: "Islamabad" },
    { id: "wh-2", name: "Regional Warehouse - Punjab", type: "Regional Warehouse", location: "Lahore" },
    { id: "wh-3", name: "DHQ Hospital Rawalpindi", type: "Hospital Warehouse", location: "Rawalpindi" }
  ],
  designations: ["Medical Officer", "Lab Technician", "Data Encoder", "Program Coordinator", "IT Support"],
  departments: ["Hepatitis Clinic", "Laboratory", "IT", "Administration", "Pharmacy"],
  sources: ["DHO Office G9", "Program HQ Islamabad", "PITB"],
  handoverOfficers: [
    { id: "off-1", name: "Asim Rauf", designation: "IT Manager" },
    { id: "off-2", name: "Wajahat Ahmed", designation: "IT Data Officer" },
    { id: "off-3", name: "Naveed Sheikh", designation: "IT Data Officer" }
  ],
  items: [],
  stockLevels: [],
  transactions: [],
  tablets: [],
  barcodeRolls: [],
  letters: [],
  dismissedLetterKeys: [],
  staff: [],
  warehouseTypes: [...WAREHOUSE_TYPES],
  staffFields: [
    { id: "sf-name", key: "name", label: "Full name", type: "text", required: true, showInTable: true, locked: true },
    { id: "sf-phone", key: "phone", label: "Phone number", type: "phone", required: false, showInTable: true, unique: true },
    { id: "sf-designation", key: "designation", label: "Designation", type: "select", source: "designations", required: true, showInTable: true },
    { id: "sf-department", key: "department", label: "Department", type: "select", source: "departments", required: false, showInTable: true },
    { id: "sf-hospital", key: "hospitalId", label: "Hospital", type: "select", source: "hospitals", required: true, showInTable: true, locked: true }
  ],
  hospitalFields: [
    { id: "hf-name", key: "name", label: "Name", type: "text", required: true, showInTable: true, locked: true, unique: true },
    { id: "hf-type", key: "type", label: "Type", type: "select", source: "warehouseTypes", required: true, showInTable: true, locked: true },
    { id: "hf-location", key: "location", label: "Location / city", type: "text", required: false, showInTable: true }
  ]
};
var uid = (p = "id") => `${p}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
var todayISO = () => (/* @__PURE__ */ new Date()).toISOString().slice(0, 10);
var fmtDate = (d) => {
  if (!d) return "-";
  try {
    return new Date(d).toLocaleDateString(void 0, { year: "numeric", month: "short", day: "numeric" });
  } catch {
    return d;
  }
};
var nowISO = () => (/* @__PURE__ */ new Date()).toISOString();
var fmtTime = (d) => {
  if (!d) return "";
  try {
    return new Date(d).toLocaleTimeString(void 0, { hour: "numeric", minute: "2-digit" });
  } catch {
    return "";
  }
};
var fmtDateTime = (d) => d ? `${fmtDate(d)}, ${fmtTime(d)}` : "-";
var isRecent = (ts, hours = 24) => !!ts && Date.now() - new Date(ts).getTime() < hours * 3600 * 1e3;
var cx = (...a) => a.filter(Boolean).join(" ");
var queryTerms = (q) => (q || "").toLowerCase().split(/\s+/).filter(Boolean);
var escapeRegExp = (str) => str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
function deviceHaystack(t, hospitals = [], staff = []) {
  const hospitalName = hospitals.find((h) => h.id === t.currentHospitalId)?.name || "";
  const staffName = staff.find((s) => s.id === t.assignedStaffId)?.name || t.assignedStaffName || "";
  return [
    t.serialNumber,
    t.model,
    t.status,
    hospitalName,
    staffName,
    t.remarks,
    (t.tags || []).join(" "),
    (t.comments || []).map((c) => `${c.text} ${c.author || ""} ${(c.tags || []).join(" ")}`).join(" "),
    Object.values(t.customFields || {}).join(" ")
  ].join(" ").toLowerCase();
}
function matchesQuery(haystack, query) {
  const terms = queryTerms(query);
  return terms.every((term) => haystack.includes(term));
}
function Highlight({ text, query }) {
  const terms = queryTerms(query);
  if (!terms.length || !text) return /* @__PURE__ */ jsx(Fragment2, { children: text });
  const re = new RegExp(`(${terms.map(escapeRegExp).join("|")})`, "ig");
  return /* @__PURE__ */ jsx(Fragment2, { children: String(text).split(re).map(
    (part, i) => i % 2 === 1 ? /* @__PURE__ */ jsx("mark", { className: "rounded bg-amber-200 px-0.5 text-slate-900", children: part }, i) : /* @__PURE__ */ jsx(Fragment, { children: part }, i)
  ) });
}
var isDigitQuery = (q) => /^\d{1,6}$/.test((q || "").trim());
var endsWithDigits = (t, q) => String(t.serialNumber || "").trim().endsWith(q.trim());
var statusTone = (s) => s === "Assigned" ? "blue" : s === "In Stock" ? "green" : s === "Damaged" || s === "Lost" ? "red" : "amber";
function SerialText({ value, query }) {
  const s = String(value || "");
  const q = (query || "").trim();
  if (isDigitQuery(q) && s.endsWith(q)) {
    return /* @__PURE__ */ jsxs(Fragment2, { children: [
      /* @__PURE__ */ jsx("span", { className: "text-slate-400", children: s.slice(0, -q.length) }),
      /* @__PURE__ */ jsx("mark", { className: "rounded bg-amber-200 px-0.5 font-bold text-slate-900", children: q })
    ] });
  }
  if (q) return /* @__PURE__ */ jsx(Highlight, { text: s, query: q });
  if (s.length > 4) return /* @__PURE__ */ jsxs(Fragment2, { children: [
    /* @__PURE__ */ jsx("span", { className: "text-slate-400", children: s.slice(0, -4) }),
    /* @__PURE__ */ jsx("span", { className: "font-bold", children: s.slice(-4) })
  ] });
  return /* @__PURE__ */ jsx(Fragment2, { children: s });
}
var normSerial = (s) => String(s ?? "").toLowerCase().replace(/[\s\-]+/g, "");
var normText = (s) => String(s ?? "").toLowerCase().replace(/\s+/g, " ").trim();
var findTabletDup = (tablets, serial, exceptId) => {
  const k = normSerial(serial);
  if (!k) return null;
  return tablets.find((t) => t.id !== exceptId && normSerial(t.serialNumber) === k) || null;
};
var luhnOk = (d) => {
  let sum = 0;
  for (let i = 0; i < d.length; i++) {
    let n = Number(d[d.length - 1 - i]);
    if (i % 2 === 1) {
      n *= 2;
      if (n > 9) n -= 9;
    }
    sum += n;
  }
  return sum % 10 === 0;
};
function extractImeis(text) {
  const cands = [];
  const push = (v) => {
    if (v.length >= 14 && v.length <= 16 && !cands.some((c) => c.value === v)) cands.push({ value: v, valid: v.length === 15 && luhnOk(v) });
  };
  String(text || "").split(/\r?\n/).forEach((line) => {
    (line.match(/\d[\d \-]{11,}\d/g) || []).forEach((m) => {
      const d = m.replace(/\D/g, "");
      if (d.length === 30) {
        push(d.slice(0, 15));
        push(d.slice(15));
      } else push(d);
    });
  });
  return cands.sort((a, b) => Number(b.valid) - Number(a.valid));
}
async function prepImage(file) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((res, rej) => {
      const i = new window.Image();
      i.onload = () => res(i);
      i.onerror = () => rej(new Error("Could not open this image."));
      i.src = url;
    });
    const scale = Math.min(1, 1800 / Math.max(img.width, img.height));
    const c = document.createElement("canvas");
    c.width = Math.max(1, Math.round(img.width * scale));
    c.height = Math.max(1, Math.round(img.height * scale));
    const ctx = c.getContext("2d");
    ctx.drawImage(img, 0, 0, c.width, c.height);
    const im = ctx.getImageData(0, 0, c.width, c.height);
    const px = im.data;
    let lo = 255, hi = 0;
    for (let i = 0; i < px.length; i += 4) {
      const g = px[i] * 0.3 + px[i + 1] * 0.59 + px[i + 2] * 0.11;
      px[i] = g;
      if (g < lo) lo = g;
      if (g > hi) hi = g;
    }
    const span = Math.max(1, hi - lo);
    for (let i = 0; i < px.length; i += 4) {
      const g = (px[i] - lo) * 255 / span;
      px[i] = px[i + 1] = px[i + 2] = g;
    }
    ctx.putImageData(im, 0, 0);
    return c;
  } finally {
    URL.revokeObjectURL(url);
  }
}
var tesseractPromise = null;
function loadTesseract() {
  if (window.Tesseract) return Promise.resolve(window.Tesseract);
  if (!tesseractPromise) {
    tesseractPromise = new Promise((res, rej) => {
      const s = document.createElement("script");
      s.src = "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js";
      s.onload = () => res(window.Tesseract);
      s.onerror = () => {
        tesseractPromise = null;
        rej(new Error("Text-reading engine could not load - check your internet connection, or type the IMEI manually."));
      };
      document.head.appendChild(s);
    });
  }
  return tesseractPromise;
}
async function readImeisFromImage(file, onProgress) {
  const canvas = await prepImage(file);
  let found = [];
  if ("BarcodeDetector" in window) {
    try {
      const codes = await new window.BarcodeDetector().detect(canvas);
      codes.forEach((c) => extractImeis(c.rawValue).forEach((x) => {
        if (!found.some((f) => f.value === x.value)) found.push(x);
      }));
    } catch (e) {
    }
  }
  if (!found.length) {
    const T = await loadTesseract();
    const worker = await T.createWorker("eng", 1, { logger: (m) => {
      if (m.status === "recognizing text") onProgress && onProgress(Math.round(m.progress * 100));
    } });
    try {
      await worker.setParameters({ tessedit_char_whitelist: "0123456789 -:/", tessedit_pageseg_mode: "11" });
      const r = await worker.recognize(canvas);
      found = extractImeis(r.data.text);
    } finally {
      await worker.terminate();
    }
  }
  return found;
}
function ImeiInput({ label = "IMEI / Serial number", value, onChange, tablets = [], exceptId, allowExisting = false }) {
  const camRef = useRef(null);
  const fileRef = useRef(null);
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState(null);
  const [msg, setMsg] = useState(null);
  const [choices, setChoices] = useState([]);
  const dup = findTabletDup(tablets, value, exceptId);
  async function handleFile(e) {
    const file = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!file) return;
    setBusy(true);
    setMsg(null);
    setChoices([]);
    setProgress(0);
    try {
      const found = await readImeisFromImage(file, setProgress);
      if (found.length === 0) {
        setMsg({ tone: "warn", text: "Could not find an IMEI in this photo. Retake it closer, flat and well lit - or type the number." });
      } else {
        onChange(found[0].value);
        if (found.length > 1) {
          setChoices(found);
          setMsg({ tone: "ok", text: "More than one number found - tap the correct one." });
        } else setMsg(found[0].valid ? { tone: "ok", text: "IMEI read from photo - please confirm the digits." } : { tone: "warn", text: "Read from photo, but it does not look like a valid 15-digit IMEI - please check every digit." });
      }
    } catch (err) {
      setMsg({ tone: "warn", text: err && err.message || "Could not read the photo." });
    } finally {
      setBusy(false);
      setProgress(null);
    }
  }
  return /* @__PURE__ */ jsxs("div", { className: "flex flex-col gap-1.5 text-sm", children: [
    /* @__PURE__ */ jsxs("span", { className: "font-medium text-slate-700", children: [
      label,
      " ",
      /* @__PURE__ */ jsx("span", { className: "text-red-500", children: "*" })
    ] }),
    /* @__PURE__ */ jsx(TextInput, { value, onChange: (e) => onChange(e.target.value), placeholder: "Type, or use camera / photo", className: "font-mono" }),
    /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap gap-2", children: [
      /* @__PURE__ */ jsxs(Btn, { type: "button", disabled: busy, className: "py-2.5", onClick: () => camRef.current && camRef.current.click(), children: [
        /* @__PURE__ */ jsx(Camera, { size: 16 }),
        " Scan with camera"
      ] }),
      /* @__PURE__ */ jsxs(Btn, { type: "button", disabled: busy, className: "py-2.5", onClick: () => fileRef.current && fileRef.current.click(), children: [
        /* @__PURE__ */ jsx(Upload, { size: 16 }),
        " Upload photo"
      ] }),
      /* @__PURE__ */ jsx("input", { ref: camRef, type: "file", accept: "image/*", capture: "environment", className: "hidden", onChange: handleFile }),
      /* @__PURE__ */ jsx("input", { ref: fileRef, type: "file", accept: "image/*", className: "hidden", onChange: handleFile })
    ] }),
    busy && /* @__PURE__ */ jsxs("p", { className: "flex items-center gap-1.5 text-xs text-slate-500", children: [
      /* @__PURE__ */ jsx(Loader2, { size: 13, className: "animate-spin" }),
      " Reading IMEI from photo",
      progress ? ` ${progress}%` : "..."
    ] }),
    msg && /* @__PURE__ */ jsx("p", { className: cx("text-xs", msg.tone === "ok" ? "text-emerald-700" : "text-amber-700"), children: msg.text }),
    choices.length > 1 && /* @__PURE__ */ jsx("div", { className: "flex flex-wrap gap-1.5", children: choices.map((c) => /* @__PURE__ */ jsxs("button", { type: "button", onClick: () => onChange(c.value), className: cx("rounded-full border px-2.5 py-1 font-mono text-xs", value === c.value ? "border-slate-900 bg-slate-900 text-white" : "border-slate-300 text-slate-700"), children: [
      c.value,
      c.valid ? " \u2713" : ""
    ] }, c.value)) }),
    dup && (allowExisting ? /* @__PURE__ */ jsxs("p", { className: "text-xs text-blue-600", children: [
      "This IMEI is already registered (",
      dup.status,
      ") - saving will update that device, not create a duplicate."
    ] }) : /* @__PURE__ */ jsxs("p", { className: "text-xs font-medium text-red-600", children: [
      "Duplicate: this IMEI/serial is already registered (",
      dup.status,
      "). Duplicates are not allowed."
    ] }))
  ] });
}
var TAG_PRESETS = ["Faulty", "Needs repair", "Screen damage", "Battery issue", "Missing charger", "Verified", "Follow up"];
var sameTag = (a, b) => a.trim().toLowerCase() === b.trim().toLowerCase();
var mergeTags = (existing = [], incoming = []) => {
  const out = [...existing];
  incoming.forEach((tg) => {
    if (tg && !out.some((x) => sameTag(x, tg))) out.push(tg);
  });
  return out;
};
var parseTagsText = (str) => mergeTags([], (str || "").split(",").map((x) => x.trim().replace(/^#/, "")).filter(Boolean));
function Btn({ children, variant = "secondary", className = "", ...props }) {
  const base = "inline-flex items-center gap-1.5 rounded-md px-3 py-2 text-sm font-medium transition-colors disabled:opacity-50 disabled:cursor-not-allowed";
  const styles = {
    primary: "bg-slate-900 text-white hover:bg-slate-800",
    secondary: "bg-white text-slate-700 border border-slate-300 hover:bg-slate-50",
    danger: "bg-red-600 text-white hover:bg-red-700",
    ghost: "text-slate-600 hover:bg-slate-100"
  };
  return /* @__PURE__ */ jsx("button", { className: cx(base, styles[variant], className), ...props, children });
}
function Field({ label, children, required, className = "" }) {
  return /* @__PURE__ */ jsxs("label", { className: cx("flex flex-col gap-1 text-sm", className), children: [
    /* @__PURE__ */ jsxs("span", { className: "font-medium text-slate-700", children: [
      label,
      " ",
      required && /* @__PURE__ */ jsx("span", { className: "text-red-500", children: "*" })
    ] }),
    children
  ] });
}
var inputCls = "w-full rounded-md border border-slate-300 px-3 py-2 text-base sm:text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-slate-900/20 focus:border-slate-400 bg-white";
function TextInput(props) {
  return /* @__PURE__ */ jsx("input", { ...props, className: cx(inputCls, props.className) });
}
function Select({ children, ...props }) {
  return /* @__PURE__ */ jsx("select", { ...props, className: cx(inputCls, "cursor-pointer", props.className), children });
}
function TextArea(props) {
  return /* @__PURE__ */ jsx("textarea", { ...props, className: cx(inputCls, "resize-none", props.className) });
}
function Badge({ children, tone = "slate" }) {
  const tones = {
    slate: "bg-slate-100 text-slate-700",
    green: "bg-emerald-100 text-emerald-800",
    red: "bg-red-100 text-red-800",
    amber: "bg-amber-100 text-amber-800",
    blue: "bg-blue-100 text-blue-800"
  };
  return /* @__PURE__ */ jsx("span", { className: cx("rounded-full px-2 py-0.5 text-xs font-medium whitespace-nowrap", tones[tone]), children });
}
function Modal({ title, onClose, children, width = "max-w-lg" }) {
  return /* @__PURE__ */ jsx("div", { className: "fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4", onMouseDown: (e) => e.target === e.currentTarget && onClose(), children: /* @__PURE__ */ jsxs("div", { className: cx("w-full rounded-lg bg-white shadow-xl max-h-[90vh] flex flex-col", width), children: [
    /* @__PURE__ */ jsxs("div", { className: "flex items-center justify-between border-b border-slate-200 px-5 py-3.5", children: [
      /* @__PURE__ */ jsx("h3", { className: "text-base font-semibold text-slate-900", children: title }),
      /* @__PURE__ */ jsx("button", { onClick: onClose, className: "rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600", "aria-label": "Close", children: /* @__PURE__ */ jsx(X, { size: 18 }) })
    ] }),
    /* @__PURE__ */ jsx("div", { className: "overflow-y-auto px-5 py-4", children })
  ] }) });
}
function ConfirmDialog({ title = "Confirm delete", message, confirmLabel = "Delete", onConfirm, onCancel }) {
  return /* @__PURE__ */ jsxs(Modal, { title, onClose: onCancel, width: "max-w-sm", children: [
    /* @__PURE__ */ jsx("p", { className: "text-sm text-slate-600", children: message }),
    /* @__PURE__ */ jsxs("div", { className: "mt-5 flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onCancel, children: "Cancel" }),
      /* @__PURE__ */ jsxs(Btn, { variant: "danger", onClick: onConfirm, children: [
        /* @__PURE__ */ jsx(Trash2, { size: 14 }),
        " ",
        confirmLabel
      ] })
    ] })
  ] });
}
function EmptyState({ icon: Icon, title, subtitle }) {
  return /* @__PURE__ */ jsxs("div", { className: "flex flex-col items-center justify-center gap-2 py-14 text-center", children: [
    /* @__PURE__ */ jsx(Icon, { size: 32, className: "text-slate-300" }),
    /* @__PURE__ */ jsx("p", { className: "text-sm font-medium text-slate-500", children: title }),
    subtitle && /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: subtitle })
  ] });
}
function ConfigList({ label, items, onAdd, onEdit, onDelete, extraFields }) {
  const [draft, setDraft] = useState(extraFields ? extraFields.initial : "");
  const [editingId, setEditingId] = useState(null);
  const [editDraft, setEditDraft] = useState(null);
  const [justAddedId, setJustAddedId] = useState(null);
  const [dupError, setDupError] = useState("");
  const nameOf = (x) => normText(typeof x === "string" ? x : x && x.name || "");
  const isDup = (draftVal, exceptItem) => !!nameOf(draftVal) && items.some((it) => it !== exceptItem && nameOf(it) === nameOf(draftVal));
  useEffect(() => {
    if (!justAddedId) return;
    const t = setTimeout(() => setJustAddedId(null), 1800);
    return () => clearTimeout(t);
  }, [justAddedId]);
  return /* @__PURE__ */ jsxs("div", { className: "rounded-lg border border-slate-200 bg-white p-4", children: [
    /* @__PURE__ */ jsxs("h4", { className: "mb-3 text-sm font-semibold text-slate-800", children: [
      label,
      " ",
      /* @__PURE__ */ jsxs("span", { className: "font-normal text-slate-400", children: [
        "(",
        items.length,
        ")"
      ] })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "mb-3 flex gap-2", children: [
      extraFields ? extraFields.render(draft, setDraft) : /* @__PURE__ */ jsx(TextInput, { placeholder: `Add new ${label.toLowerCase()}...`, value: draft, onChange: (e) => setDraft(e.target.value), onKeyDown: (e) => e.key === "Enter" && submit() }),
      /* @__PURE__ */ jsxs(Btn, { type: "button", variant: "primary", onClick: submit, children: [
        /* @__PURE__ */ jsx(Plus, { size: 15 }),
        " Add"
      ] })
    ] }),
    dupError && /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-medium text-red-600", children: dupError }),
    /* @__PURE__ */ jsxs("div", { className: "flex flex-col gap-1.5 max-h-64 overflow-y-auto pr-1", children: [
      items.length === 0 && /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400 py-2", children: "No entries yet - add your first one above." }),
      items.map((it) => {
        const id = it.id ?? it;
        const isEditing = editingId === id;
        const isNew = justAddedId === id;
        return /* @__PURE__ */ jsxs("div", { className: cx("flex items-center justify-between gap-2 rounded-md px-3 py-2 text-sm transition-colors", isNew ? "bg-emerald-50 ring-1 ring-emerald-300" : "bg-slate-50"), children: [
          isEditing ? /* @__PURE__ */ jsx("div", { className: "flex flex-1 gap-2", children: extraFields ? extraFields.render(editDraft, setEditDraft) : /* @__PURE__ */ jsx(TextInput, { value: editDraft, onChange: (e) => setEditDraft(e.target.value), className: "py-1" }) }) : /* @__PURE__ */ jsx("span", { className: "text-slate-700", children: extraFields ? extraFields.display(it) : it }),
          /* @__PURE__ */ jsx("div", { className: "flex shrink-0 gap-1", children: isEditing ? /* @__PURE__ */ jsxs(Fragment2, { children: [
            /* @__PURE__ */ jsx(Btn, { type: "button", variant: "ghost", className: "px-2 py-1", onClick: () => {
              if (isDup(editDraft, it)) {
                setDupError(`"${typeof editDraft === "string" ? editDraft : editDraft.name}" already exists - duplicates are not allowed.`);
                return;
              }
              setDupError("");
              onEdit(id, editDraft);
              setEditingId(null);
            }, children: "Save" }),
            /* @__PURE__ */ jsx(Btn, { type: "button", variant: "ghost", className: "px-2 py-1", onClick: () => setEditingId(null), children: "Cancel" })
          ] }) : /* @__PURE__ */ jsxs(Fragment2, { children: [
            /* @__PURE__ */ jsx("button", { type: "button", className: "rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700", onClick: () => {
              setEditingId(id);
              setEditDraft(extraFields ? it : it);
            }, children: /* @__PURE__ */ jsx(Pencil, { size: 14 }) }),
            /* @__PURE__ */ jsx("button", { type: "button", className: "rounded p-1 text-slate-400 hover:bg-red-100 hover:text-red-600", onClick: () => onDelete(id), children: /* @__PURE__ */ jsx(Trash2, { size: 14 }) })
          ] }) })
        ] }, id);
      })
    ] })
  ] });
  function submit() {
    if (extraFields) {
      if (!extraFields.valid(draft)) return;
      if (isDup(draft)) {
        setDupError(`"${draft.name}" already exists - duplicates are not allowed.`);
        return;
      }
      setDupError("");
      const newId = onAdd(draft);
      setJustAddedId(newId ?? null);
      setDraft(extraFields.initial);
    } else {
      const value = draft.trim();
      if (!value) return;
      if (isDup(value)) {
        setDupError(`"${value}" already exists - duplicates are not allowed.`);
        return;
      }
      setDupError("");
      onAdd(value);
      setJustAddedId(value);
      setDraft("");
    }
  }
}
var TABS = [
  { id: "dashboard", label: "Dashboard", icon: LayoutDashboard },
  { id: "inventory", label: "Inventory Items", icon: Package },
  { id: "transactions", label: "Stock Transactions", icon: ArrowLeftRight },
  { id: "warehouses", label: "Hospitals & Warehouses", icon: Building2 },
  { id: "tablets", label: "Tablet Assets", icon: TabletIcon },
  { id: "staff", label: "Staff", icon: Users },
  { id: "settings", label: "Admin Settings", icon: Settings }
];
function App() {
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
  const selectTab = (id) => {
    setActiveTab(id);
    setMobileMenuOpen(false);
  };
  if (loading) {
    return /* @__PURE__ */ jsxs("div", { className: "flex h-[70vh] items-center justify-center gap-2 text-slate-400", children: [
      /* @__PURE__ */ jsx(Loader2, { className: "animate-spin", size: 20 }),
      " Loading inventory system..."
    ] });
  }
  return /* @__PURE__ */ jsxs("div", { className: "app-shell relative flex w-full min-w-0 flex-col overflow-hidden rounded-xl border border-slate-200 bg-slate-50 text-slate-900 md:flex-row", children: [
    /* @__PURE__ */ jsxs("div", { className: "flex items-center justify-between border-b border-slate-200 bg-white px-4 py-3 md:hidden", children: [
      /* @__PURE__ */ jsxs("div", { className: "flex items-center gap-2", children: [
        /* @__PURE__ */ jsx("div", { className: "flex h-8 w-8 items-center justify-center rounded-lg bg-slate-900 text-white", children: /* @__PURE__ */ jsx(Boxes, { size: 16 }) }),
        /* @__PURE__ */ jsx("p", { className: "text-sm font-semibold text-slate-900", children: "HCV Program" })
      ] }),
      /* @__PURE__ */ jsx("button", { onClick: () => setMobileMenuOpen(true), className: "rounded-md p-2 text-slate-600 hover:bg-slate-100", "aria-label": "Open menu", children: /* @__PURE__ */ jsx(Menu, { size: 20 }) })
    ] }),
    mobileMenuOpen && /* @__PURE__ */ jsxs("div", { className: "absolute inset-0 z-50 flex md:hidden", children: [
      /* @__PURE__ */ jsx("div", { className: "absolute inset-0 bg-slate-900/40", onClick: () => setMobileMenuOpen(false) }),
      /* @__PURE__ */ jsxs("div", { className: "relative flex h-full w-72 max-w-[85vw] flex-col bg-white shadow-xl", children: [
        /* @__PURE__ */ jsxs("div", { className: "flex items-center justify-between border-b border-slate-200 px-4 py-4", children: [
          /* @__PURE__ */ jsx("p", { className: "text-sm font-semibold text-slate-900", children: "Menu" }),
          /* @__PURE__ */ jsx("button", { onClick: () => setMobileMenuOpen(false), className: "rounded p-1 text-slate-400 hover:bg-slate-100", "aria-label": "Close menu", children: /* @__PURE__ */ jsx(X, { size: 18 }) })
        ] }),
        /* @__PURE__ */ jsx(SidebarNav, { activeTab, setActiveTab: selectTab, saving, connectionError })
      ] })
    ] }),
    /* @__PURE__ */ jsxs("aside", { className: "hidden w-64 shrink-0 flex-col border-r border-slate-200 bg-white md:flex", children: [
      /* @__PURE__ */ jsxs("div", { className: "flex items-center gap-2 border-b border-slate-200 px-5 py-4", children: [
        /* @__PURE__ */ jsx("div", { className: "flex h-9 w-9 items-center justify-center rounded-lg bg-slate-900 text-white", children: /* @__PURE__ */ jsx(Boxes, { size: 18 }) }),
        /* @__PURE__ */ jsxs("div", { children: [
          /* @__PURE__ */ jsx("p", { className: "text-sm font-semibold leading-tight text-slate-900", children: "HCV Program" }),
          /* @__PURE__ */ jsx("p", { className: "text-xs leading-tight text-slate-500", children: "Inventory & Assets" })
        ] })
      ] }),
      /* @__PURE__ */ jsx(SidebarNav, { activeTab, setActiveTab, saving, connectionError })
    ] }),
    /* @__PURE__ */ jsx("main", { className: "min-w-0 flex-1 overflow-y-auto overflow-x-hidden", children: /* @__PURE__ */ jsxs("div", { className: "mx-auto max-w-6xl p-3 sm:p-6", children: [
      connectionError && /* @__PURE__ */ jsxs("div", { className: "mb-4 flex items-start gap-2 rounded-md border border-amber-200 bg-amber-50 px-3 py-2.5 text-sm text-amber-800", children: [
        /* @__PURE__ */ jsx(AlertTriangle, { size: 16, className: "mt-0.5 shrink-0" }),
        /* @__PURE__ */ jsx("span", { children: connectionError })
      ] }),
      activeTab === "dashboard" && /* @__PURE__ */ jsx(Dashboard, { data, setActiveTab }),
      activeTab === "inventory" && /* @__PURE__ */ jsx(InventoryTab, { data, update }),
      activeTab === "transactions" && /* @__PURE__ */ jsx(TransactionsTab, { data }),
      activeTab === "warehouses" && /* @__PURE__ */ jsx(WarehousesTab, { data, update }),
      activeTab === "tablets" && /* @__PURE__ */ jsx(TabletsTab, { data, update }),
      activeTab === "staff" && /* @__PURE__ */ jsx(StaffTab, { data, update }),
      activeTab === "settings" && /* @__PURE__ */ jsx(SettingsTab, { data, update })
    ] }) })
  ] });
}
function SidebarNav({ activeTab, setActiveTab, saving, connectionError }) {
  return /* @__PURE__ */ jsxs(Fragment2, { children: [
    /* @__PURE__ */ jsx("nav", { className: "flex-1 space-y-0.5 overflow-y-auto p-3", children: TABS.map((t) => {
      const Icon = t.icon;
      const active = activeTab === t.id;
      return /* @__PURE__ */ jsxs(
        "button",
        {
          onClick: () => setActiveTab(t.id),
          className: cx(
            "flex w-full items-center gap-2.5 rounded-md px-3 py-2.5 text-sm font-medium transition-colors",
            active ? "bg-slate-900 text-white" : "text-slate-600 hover:bg-slate-100"
          ),
          children: [
            /* @__PURE__ */ jsx(Icon, { size: 16 }),
            t.label
          ]
        },
        t.id
      );
    }) }),
    /* @__PURE__ */ jsx("div", { className: cx("border-t border-slate-200 px-4 py-3 text-xs", connectionError ? "text-amber-600" : "text-slate-400"), children: connectionError ? "Offline - not connected" : saving ? "Saving to database..." : "Connected - all changes saved" })
  ] });
}
function Dashboard({ data, setActiveTab }) {
  const stockByItem = useMemo(() => {
    const map = {};
    data.stockLevels.forEach((s) => {
      map[s.itemId] = (map[s.itemId] || 0) + s.quantity;
    });
    return map;
  }, [data.stockLevels]);
  const totalItems = data.items.length;
  const totalStockQty = Object.values(stockByItem).reduce((a, b) => a + b, 0);
  const lowStockItems = data.items.filter((it) => (stockByItem[it.id] || 0) < (it.minThreshold ?? 0));
  const tabletsAssigned = data.tablets.filter((t) => t.status === "Assigned").length;
  const byCategory = useMemo(() => {
    return data.categories.map((c) => ({
      name: c.name,
      qty: data.items.filter((i) => i.categoryId === c.id).reduce((sum, i) => sum + (stockByItem[i.id] || 0), 0)
    })).filter((c) => c.qty > 0);
  }, [data.categories, data.items, stockByItem]);
  const byWarehouse = useMemo(() => {
    return data.hospitals.map((w) => ({
      name: w.name,
      qty: data.stockLevels.filter((s) => s.hospitalId === w.id).reduce((sum, s) => sum + s.quantity, 0)
    })).filter((w) => w.qty > 0);
  }, [data.hospitals, data.stockLevels]);
  const COLORS = ["#0F6E56", "#185FA5", "#854F0B", "#993C1D", "#534AB7", "#3B6D11", "#72243E"];
  return /* @__PURE__ */ jsxs("div", { className: "flex flex-col gap-6", children: [
    /* @__PURE__ */ jsxs("div", { children: [
      /* @__PURE__ */ jsx("h1", { className: "text-xl font-semibold text-slate-900", children: "Dashboard" }),
      /* @__PURE__ */ jsx("p", { className: "text-sm text-slate-500", children: "Program-wide overview of inventory, warehouses and tablet assets." })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-2 gap-4 md:grid-cols-4", children: [
      /* @__PURE__ */ jsx(StatCard, { label: "Inventory items", value: totalItems, icon: Package }),
      /* @__PURE__ */ jsx(StatCard, { label: "Total stock quantity", value: totalStockQty.toLocaleString(), icon: Boxes }),
      /* @__PURE__ */ jsx(StatCard, { label: "Low stock alerts", value: lowStockItems.length, icon: AlertTriangle, tone: lowStockItems.length ? "red" : "slate", onClick: () => setActiveTab("inventory") }),
      /* @__PURE__ */ jsx(StatCard, { label: "Tablets assigned", value: `${tabletsAssigned} / ${data.tablets.length}`, icon: TabletIcon, onClick: () => setActiveTab("tablets") })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 gap-4 lg:grid-cols-2", children: [
      /* @__PURE__ */ jsxs("div", { className: "rounded-lg border border-slate-200 bg-white p-4", children: [
        /* @__PURE__ */ jsx("h3", { className: "mb-3 text-sm font-semibold text-slate-800", children: "Stock quantity by category" }),
        byCategory.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: Package, title: "No stock recorded yet", subtitle: "Receive stock against an item to see category breakdown." }) : /* @__PURE__ */ jsx(ResponsiveContainer, { width: "100%", height: 260, children: /* @__PURE__ */ jsxs(BarChart, { data: byCategory, layout: "vertical", margin: { left: 10, right: 20 }, children: [
          /* @__PURE__ */ jsx(CartesianGrid, { strokeDasharray: "3 3", horizontal: false, stroke: "#e2e8f0" }),
          /* @__PURE__ */ jsx(XAxis, { type: "number", tick: { fontSize: 12 } }),
          /* @__PURE__ */ jsx(YAxis, { type: "category", dataKey: "name", tick: { fontSize: 12 }, width: 110 }),
          /* @__PURE__ */ jsx(Tooltip, {}),
          /* @__PURE__ */ jsx(Bar, { dataKey: "qty", fill: "#185FA5", radius: [0, 4, 4, 0] })
        ] }) })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "rounded-lg border border-slate-200 bg-white p-4", children: [
        /* @__PURE__ */ jsx("h3", { className: "mb-3 text-sm font-semibold text-slate-800", children: "Stock distribution by warehouse" }),
        byWarehouse.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: Building2, title: "No stock recorded yet" }) : /* @__PURE__ */ jsx(ResponsiveContainer, { width: "100%", height: 260, children: /* @__PURE__ */ jsxs(PieChart, { children: [
          /* @__PURE__ */ jsx(Pie, { data: byWarehouse, dataKey: "qty", nameKey: "name", innerRadius: 55, outerRadius: 90, paddingAngle: 2, children: byWarehouse.map((_, i) => /* @__PURE__ */ jsx(Cell, { fill: COLORS[i % COLORS.length] }, i)) }),
          /* @__PURE__ */ jsx(Tooltip, {}),
          /* @__PURE__ */ jsx(Legend, { wrapperStyle: { fontSize: 12 } })
        ] }) })
      ] })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "rounded-lg border border-slate-200 bg-white p-4", children: [
      /* @__PURE__ */ jsxs("div", { className: "mb-3 flex items-center justify-between", children: [
        /* @__PURE__ */ jsx("h3", { className: "text-sm font-semibold text-slate-800", children: "Low stock items" }),
        lowStockItems.length > 0 && /* @__PURE__ */ jsxs(Badge, { tone: "red", children: [
          lowStockItems.length,
          " below threshold"
        ] })
      ] }),
      lowStockItems.length === 0 ? /* @__PURE__ */ jsx("p", { className: "py-6 text-center text-sm text-slate-400", children: "All items are above their minimum threshold." }) : /* @__PURE__ */ jsxs("table", { className: "w-full min-w-[720px] text-sm", children: [
        /* @__PURE__ */ jsx("thead", { children: /* @__PURE__ */ jsxs("tr", { className: "border-b border-slate-200 text-left text-xs uppercase text-slate-400", children: [
          /* @__PURE__ */ jsx("th", { className: "py-2", children: "Item" }),
          /* @__PURE__ */ jsx("th", { children: "SKU" }),
          /* @__PURE__ */ jsx("th", { children: "Current qty" }),
          /* @__PURE__ */ jsx("th", { children: "Threshold" })
        ] }) }),
        /* @__PURE__ */ jsx("tbody", { children: lowStockItems.map((it) => /* @__PURE__ */ jsxs("tr", { className: "border-b border-slate-100 last:border-0", children: [
          /* @__PURE__ */ jsx("td", { className: "py-2 font-medium text-slate-700", children: it.name }),
          /* @__PURE__ */ jsx("td", { className: "text-slate-500", children: it.sku }),
          /* @__PURE__ */ jsx("td", { className: "text-red-600 font-medium", children: stockByItem[it.id] || 0 }),
          /* @__PURE__ */ jsx("td", { className: "text-slate-500", children: it.minThreshold })
        ] }, it.id)) })
      ] })
    ] })
  ] });
}
function StatCard({ label, value, icon: Icon, tone = "slate", onClick }) {
  const tones = { slate: "text-slate-900", red: "text-red-600" };
  return /* @__PURE__ */ jsxs("button", { onClick, className: cx("flex flex-col gap-2 rounded-lg border border-slate-200 bg-white p-4 text-left", onClick && "hover:border-slate-300 cursor-pointer"), children: [
    /* @__PURE__ */ jsxs("div", { className: "flex items-center justify-between", children: [
      /* @__PURE__ */ jsx("span", { className: "text-xs font-medium text-slate-500", children: label }),
      /* @__PURE__ */ jsx(Icon, { size: 16, className: "text-slate-400" })
    ] }),
    /* @__PURE__ */ jsx("span", { className: cx("text-2xl font-semibold", tones[tone]), children: value })
  ] });
}
function Toolbar({ title, subtitle, search, setSearch, children }) {
  return /* @__PURE__ */ jsxs("div", { className: "mb-4 flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between", children: [
    /* @__PURE__ */ jsxs("div", { children: [
      /* @__PURE__ */ jsx("h1", { className: "text-xl font-semibold text-slate-900", children: title }),
      subtitle && /* @__PURE__ */ jsx("p", { className: "text-sm text-slate-500", children: subtitle })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap items-center gap-2", children: [
      setSearch && /* @__PURE__ */ jsxs("div", { className: "relative w-full sm:w-auto", children: [
        /* @__PURE__ */ jsx(Search, { size: 14, className: "absolute left-2.5 top-2.5 text-slate-400" }),
        /* @__PURE__ */ jsx(TextInput, { placeholder: "Search...", value: search, onChange: (e) => setSearch(e.target.value), className: "w-full pl-8 sm:w-56" })
      ] }),
      children
    ] })
  ] });
}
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
    data.stockLevels.forEach((s) => {
      map[s.itemId] = (map[s.itemId] || 0) + s.quantity;
    });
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
      const items = exists ? prev.items.map((i) => i.id === item.id ? item : i) : [...prev.items, item];
      let stockLevels = [...prev.stockLevels];
      let transactions = [...prev.transactions];
      if (openingStock) {
        const idx = stockLevels.findIndex((s) => s.itemId === item.id && s.hospitalId === openingStock.warehouseId);
        if (idx >= 0) stockLevels[idx] = { ...stockLevels[idx], quantity: stockLevels[idx].quantity + openingStock.qty };
        else stockLevels.push({ id: uid("stk"), itemId: item.id, hospitalId: openingStock.warehouseId, quantity: openingStock.qty });
        transactions = [{
          id: uid("txn"),
          itemId: item.id,
          itemName: item.name,
          type: "RECEIVE",
          qty: openingStock.qty,
          fromHospitalId: null,
          toHospitalId: openingStock.warehouseId,
          date: todayISO(),
          remarks: "Opening stock recorded with item creation"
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
            id: uid("txn"),
            itemId: item.id,
            itemName: item.name,
            type: "ADJUST",
            qty: delta,
            fromHospitalId: null,
            toHospitalId: hospitalId,
            date: todayISO(),
            remarks: "Quantity edited directly from Inventory Items"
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
      stockLevels: prev.stockLevels.filter((s) => s.itemId !== id)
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
  return /* @__PURE__ */ jsxs("div", { children: [
    /* @__PURE__ */ jsxs(Toolbar, { title: "Inventory items", subtitle: "Stock & supplies catalog (RDT kits, printers, scanners, etc). For individually tracked tablets/devices with IMEI, use the 'Tablet Assets' tab instead.", search, setSearch, children: [
      /* @__PURE__ */ jsxs(Select, { value: categoryFilter, onChange: (e) => setCategoryFilter(e.target.value), className: "w-full sm:w-48", children: [
        /* @__PURE__ */ jsx("option", { value: "", children: "All categories" }),
        data.categories.map((c) => /* @__PURE__ */ jsx("option", { value: c.id, children: c.name }, c.id))
      ] }),
      /* @__PURE__ */ jsxs(Btn, { variant: "primary", onClick: () => {
        setEditingItem(null);
        setShowForm(true);
      }, children: [
        /* @__PURE__ */ jsx(Plus, { size: 15 }),
        " Add item"
      ] })
    ] }),
    data.items.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: Package, title: "No items yet", subtitle: "Add your first inventory item to get started." }) : /* @__PURE__ */ jsx("div", { className: "overflow-x-auto rounded-lg border border-slate-200 bg-white", children: /* @__PURE__ */ jsxs("table", { className: "w-full min-w-[720px] text-sm", children: [
      /* @__PURE__ */ jsx("thead", { className: "bg-slate-50 text-left text-xs uppercase text-slate-400", children: /* @__PURE__ */ jsxs("tr", { children: [
        /* @__PURE__ */ jsx("th", { className: "w-6 py-2.5 px-4" }),
        /* @__PURE__ */ jsx("th", { className: "py-2.5", children: "Item" }),
        /* @__PURE__ */ jsx("th", { children: "SKU / Code" }),
        /* @__PURE__ */ jsx("th", { children: "Category" }),
        /* @__PURE__ */ jsx("th", { children: "Unit" }),
        /* @__PURE__ */ jsx("th", { children: "Total qty" }),
        /* @__PURE__ */ jsx("th", { className: "text-right pr-4", children: "Actions" })
      ] }) }),
      /* @__PURE__ */ jsx("tbody", { children: filtered.map((it) => {
        const qty = stockByItem[it.id] || 0;
        const low = qty < (it.minThreshold ?? 0);
        const isOpen = expanded === it.id;
        return /* @__PURE__ */ jsxs(Fragment, { children: [
          /* @__PURE__ */ jsxs("tr", { className: "border-t border-slate-100 hover:bg-slate-50", children: [
            /* @__PURE__ */ jsx("td", { className: "pl-4", children: /* @__PURE__ */ jsx("button", { onClick: () => setExpanded(isOpen ? null : it.id), className: "text-slate-400 hover:text-slate-700", children: /* @__PURE__ */ jsx(ChevronDown, { size: 15, className: cx("transition-transform", isOpen && "rotate-180") }) }) }),
            /* @__PURE__ */ jsxs("td", { className: "py-2.5", children: [
              /* @__PURE__ */ jsx("p", { className: "font-medium text-slate-800", children: it.name }),
              it.serialNumber && /* @__PURE__ */ jsxs("p", { className: "text-xs text-slate-400", children: [
                "S/N: ",
                it.serialNumber
              ] })
            ] }),
            /* @__PURE__ */ jsxs("td", { className: "text-slate-500", children: [
              it.sku,
              " ",
              it.itemCode && /* @__PURE__ */ jsxs("span", { className: "text-slate-300", children: [
                "/ ",
                it.itemCode
              ] })
            ] }),
            /* @__PURE__ */ jsx("td", { children: /* @__PURE__ */ jsx(Badge, { children: categoryName(it.categoryId) }) }),
            /* @__PURE__ */ jsx("td", { className: "text-slate-500", children: it.unit }),
            /* @__PURE__ */ jsxs("td", { className: cx("font-medium", low ? "text-red-600" : "text-slate-700"), children: [
              qty,
              " ",
              low && /* @__PURE__ */ jsx(AlertTriangle, { size: 13, className: "inline ml-1" })
            ] }),
            /* @__PURE__ */ jsx("td", { className: "pr-4", children: /* @__PURE__ */ jsxs("div", { className: "flex justify-end gap-1", children: [
              /* @__PURE__ */ jsx(Btn, { className: "py-1 px-2 text-xs", onClick: () => setTxItem(it), children: "Record txn" }),
              /* @__PURE__ */ jsx("button", { title: "Edit item", className: "rounded p-1.5 text-slate-400 hover:bg-slate-200 hover:text-slate-700", onClick: () => {
                setEditingItem(it);
                setShowForm(true);
              }, children: /* @__PURE__ */ jsx(Pencil, { size: 14 }) }),
              /* @__PURE__ */ jsx("button", { title: "Delete item", className: "rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600", onClick: () => setConfirmDeleteId(it.id), children: /* @__PURE__ */ jsx(Trash2, { size: 14 }) })
            ] }) })
          ] }),
          isOpen && /* @__PURE__ */ jsx("tr", { className: "bg-slate-50/70 border-t border-slate-100", children: /* @__PURE__ */ jsxs("td", { colSpan: 7, className: "px-4 py-3", children: [
            /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Stock by warehouse / hospital" }),
            /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap gap-2", children: [
              data.hospitals.map((w) => {
                const lvl = data.stockLevels.find((s) => s.itemId === it.id && s.hospitalId === w.id);
                if (!lvl || lvl.quantity === 0) return null;
                return /* @__PURE__ */ jsxs(Badge, { tone: "blue", children: [
                  w.name,
                  ": ",
                  lvl.quantity
                ] }, w.id);
              }),
              qty === 0 && /* @__PURE__ */ jsx("span", { className: "text-xs text-slate-400", children: "No stock recorded anywhere yet." })
            ] })
          ] }) })
        ] }, it.id);
      }) })
    ] }) }),
    showForm && /* @__PURE__ */ jsx(ItemFormModal, { item: editingItem, items: data.items, categories: data.categories, units: data.units, hospitals: data.hospitals, stockLevels: data.stockLevels, onSave: saveItem, onClose: () => {
      setShowForm(false);
      setEditingItem(null);
    } }),
    txItem && /* @__PURE__ */ jsx(TransactionModal, { item: txItem, hospitals: data.hospitals, onSave: recordTransaction, onClose: () => setTxItem(null) }),
    confirmDeleteId && /* @__PURE__ */ jsx(
      ConfirmDialog,
      {
        message: "Delete this item? Related stock levels will also be removed. This cannot be undone.",
        onCancel: () => setConfirmDeleteId(null),
        onConfirm: () => {
          deleteItem(confirmDeleteId);
          setConfirmDeleteId(null);
        }
      }
    )
  ] });
}
function ItemFormModal({ item, items = [], categories, units, hospitals, stockLevels, onSave, onClose }) {
  const [form, setForm] = useState(item || {
    id: uid("item"),
    sku: "",
    itemCode: "",
    name: "",
    categoryId: categories[0]?.id || "",
    unit: units[0] || "",
    serialNumber: "",
    minThreshold: 0,
    image: ""
  });
  const [openingQty, setOpeningQty] = useState(0);
  const [openingWarehouseId, setOpeningWarehouseId] = useState(hospitals[0]?.id || "");
  const [showAdvanced, setShowAdvanced] = useState(false);
  const set = (k) => (e) => setForm((f) => ({ ...f, [k]: e.target.value }));
  const isNew = !item;
  const itemDupes = (() => {
    const out = [];
    const others = items.filter((i) => i.id !== form.id);
    const same = (a, b) => normText(a) && normText(a) === normText(b);
    const code = others.find((i) => same(i.itemCode, form.itemCode) || same(i.sku, form.itemCode));
    if (code) out.push(`Item code "${form.itemCode}" is already used by "${code.name}".`);
    if (form.sku) {
      const s = others.find((i) => same(i.sku, form.sku) || same(i.itemCode, form.sku));
      if (s) out.push(`SKU "${form.sku}" is already used by "${s.name}".`);
    }
    if (form.serialNumber) {
      const s = others.find((i) => same(i.serialNumber, form.serialNumber));
      if (s) out.push(`Serial number "${form.serialNumber}" is already used by "${s.name}".`);
    }
    const n = others.find((i) => same(i.name, form.name) && i.categoryId === form.categoryId);
    if (n) out.push(`An item named "${form.name}" already exists in this category.`);
    return out;
  })();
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
  return /* @__PURE__ */ jsxs(Modal, { title: item ? "Edit item" : "Add inventory item", onClose, children: [
    /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
      /* @__PURE__ */ jsx(Field, { label: "Item name", required: true, className: "col-span-2", children: /* @__PURE__ */ jsx(TextInput, { value: form.name, onChange: set("name"), placeholder: "e.g. HCV RDT Kit", autoFocus: true }) }),
      /* @__PURE__ */ jsx(Field, { label: "Item code", required: true, children: /* @__PURE__ */ jsx(TextInput, { value: form.itemCode, onChange: set("itemCode"), placeholder: "e.g. RDT-001" }) }),
      /* @__PURE__ */ jsx(Field, { label: "Category", required: true, children: /* @__PURE__ */ jsx(Select, { value: form.categoryId, onChange: set("categoryId"), children: categories.map((c) => /* @__PURE__ */ jsx("option", { value: c.id, children: c.name }, c.id)) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Unit", required: true, className: "col-span-2", children: /* @__PURE__ */ jsx(Select, { value: form.unit, onChange: set("unit"), children: units.map((u) => /* @__PURE__ */ jsx("option", { value: u, children: u }, u)) }) })
    ] }),
    isNew && /* @__PURE__ */ jsxs("div", { className: "col-span-2 mt-3 rounded-md border border-slate-200 bg-slate-50 p-3", children: [
      /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Opening stock (optional)" }),
      hospitals.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-amber-600", children: 'No warehouse or hospital configured yet. Add one from "Hospitals & Warehouses" first, or leave this blank and use "Record txn" later.' }) : /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
        /* @__PURE__ */ jsx(Field, { label: "Quantity", children: /* @__PURE__ */ jsx(TextInput, { type: "number", min: 0, value: openingQty, onChange: (e) => setOpeningQty(Number(e.target.value)) }) }),
        /* @__PURE__ */ jsx(Field, { label: "Into warehouse / hospital", children: /* @__PURE__ */ jsx(Select, { value: openingWarehouseId, onChange: (e) => setOpeningWarehouseId(e.target.value), children: hospitals.map((h) => /* @__PURE__ */ jsx("option", { value: h.id, children: h.name }, h.id)) }) })
      ] })
    ] }),
    !isNew && /* @__PURE__ */ jsxs("div", { className: "mt-3 rounded-md border border-slate-200 bg-slate-50 p-3", children: [
      /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Stock by warehouse" }),
      hospitals.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-amber-600", children: "No warehouse or hospital configured yet." }) : /* @__PURE__ */ jsx("div", { className: "flex flex-col gap-2 max-h-48 overflow-y-auto pr-1", children: hospitals.map((h) => /* @__PURE__ */ jsxs("div", { className: "flex items-center justify-between gap-3", children: [
        /* @__PURE__ */ jsx("span", { className: "text-sm text-slate-700", children: h.name }),
        /* @__PURE__ */ jsx(
          TextInput,
          {
            type: "number",
            min: 0,
            value: stockEdits[h.id] ?? 0,
            onChange: (e) => setStockFor(h.id, Number(e.target.value)),
            className: "w-28 text-right"
          }
        )
      ] }, h.id)) }),
      /* @__PURE__ */ jsx("p", { className: "mt-2 text-xs text-slate-400", children: 'Changing a number here directly adjusts stock and records an "Adjust Stock" transaction automatically.' })
    ] }),
    /* @__PURE__ */ jsxs("button", { type: "button", onClick: () => setShowAdvanced((v) => !v), className: "mt-3 flex items-center gap-1 text-xs font-medium text-slate-500 hover:text-slate-700", children: [
      /* @__PURE__ */ jsx(ChevronDown, { size: 13, className: cx("transition-transform", showAdvanced && "rotate-180") }),
      showAdvanced ? "Hide" : "Show",
      " more fields (SKU, serial number, threshold, image)"
    ] }),
    showAdvanced && /* @__PURE__ */ jsxs("div", { className: "mt-2 grid grid-cols-2 gap-3 rounded-md border border-slate-200 p-3", children: [
      /* @__PURE__ */ jsx(Field, { label: "SKU", children: /* @__PURE__ */ jsx(TextInput, { value: form.sku, onChange: set("sku"), placeholder: "Defaults to item code" }) }),
      /* @__PURE__ */ jsx(Field, { label: "Serial number", children: /* @__PURE__ */ jsx(TextInput, { value: form.serialNumber, onChange: set("serialNumber"), placeholder: "If applicable" }) }),
      /* @__PURE__ */ jsx(Field, { label: "Minimum stock threshold", children: /* @__PURE__ */ jsx(TextInput, { type: "number", min: 0, value: form.minThreshold, onChange: (e) => setForm((f) => ({ ...f, minThreshold: Number(e.target.value) })) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Image URL", children: /* @__PURE__ */ jsx(TextInput, { value: form.image, onChange: set("image"), placeholder: "https://..." }) })
    ] }),
    itemDupes.length > 0 && /* @__PURE__ */ jsx("div", { className: "mt-3 rounded-md bg-red-50 px-3 py-2 text-xs font-medium text-red-700", children: itemDupes.map((m) => /* @__PURE__ */ jsx("p", { children: m }, m)) }),
    /* @__PURE__ */ jsxs("div", { className: "mt-5 flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
      /* @__PURE__ */ jsx(
        Btn,
        {
          variant: "primary",
          disabled: !form.name || !form.itemCode || !form.categoryId || itemDupes.length > 0,
          onClick: () => onSave(
            { ...form, sku: form.sku || form.itemCode },
            isNew && openingQty > 0 ? { qty: openingQty, warehouseId: openingWarehouseId } : null,
            !isNew ? stockEdits : null
          ),
          children: "Save item"
        }
      )
    ] })
  ] });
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
  return /* @__PURE__ */ jsxs(Modal, { title: `Record transaction - ${item.name}`, onClose, children: [
    hospitals.length === 0 && /* @__PURE__ */ jsx("div", { className: "mb-3 rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-700", children: 'No warehouse or hospital configured yet. Add one from "Hospitals & Warehouses" before recording a transaction.' }),
    /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
      /* @__PURE__ */ jsx(Field, { label: "Transaction type", required: true, className: "col-span-2", children: /* @__PURE__ */ jsx(Select, { value: type, onChange: (e) => setType(e.target.value), children: TX_TYPES.map((t) => /* @__PURE__ */ jsx("option", { value: t.id, children: t.label }, t.id)) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Quantity", required: true, children: /* @__PURE__ */ jsx(TextInput, { type: "number", min: 1, value: qty, onChange: (e) => setQty(Number(e.target.value)) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Date", children: /* @__PURE__ */ jsx(TextInput, { type: "date", value: date, onChange: (e) => setDate(e.target.value) }) }),
      needsFrom && /* @__PURE__ */ jsx(Field, { label: "From warehouse / hospital", required: true, className: "col-span-2", children: /* @__PURE__ */ jsx(Select, { value: fromHospitalId, onChange: (e) => setFromHospitalId(e.target.value), children: hospitals.map((h) => /* @__PURE__ */ jsx("option", { value: h.id, children: h.name }, h.id)) }) }),
      needsTo && /* @__PURE__ */ jsx(Field, { label: "To warehouse / hospital", required: true, className: "col-span-2", children: /* @__PURE__ */ jsx(Select, { value: toHospitalId, onChange: (e) => setToHospitalId(e.target.value), children: hospitals.map((h) => /* @__PURE__ */ jsx("option", { value: h.id, children: h.name }, h.id)) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Remarks", className: "col-span-2", children: /* @__PURE__ */ jsx(TextArea, { rows: 2, value: remarks, onChange: (e) => setRemarks(e.target.value), placeholder: "Optional notes" }) })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "mt-5 flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
      /* @__PURE__ */ jsx(Btn, { variant: "primary", disabled: !qty || qty <= 0 || hospitals.length === 0, onClick: () => onSave({ itemId: item.id, itemName: item.name, type, qty: Number(qty), fromHospitalId: needsFrom ? fromHospitalId : null, toHospitalId: needsTo ? toHospitalId : null, date, remarks }), children: "Save transaction" })
    ] })
  ] });
}
function TransactionsTab({ data }) {
  const [search, setSearch] = useState("");
  const [typeFilter, setTypeFilter] = useState("");
  const hospitalName = (id) => data.hospitals.find((h) => h.id === id)?.name || "-";
  const filtered = data.transactions.filter((tx) => {
    const matchesSearch = !search || tx.itemName.toLowerCase().includes(search.toLowerCase());
    const matchesType = !typeFilter || tx.type === typeFilter;
    return matchesSearch && matchesType;
  });
  return /* @__PURE__ */ jsxs("div", { children: [
    /* @__PURE__ */ jsx(Toolbar, { title: "Stock transactions", subtitle: "Full audit trail of every stock movement.", search, setSearch, children: /* @__PURE__ */ jsxs(Select, { value: typeFilter, onChange: (e) => setTypeFilter(e.target.value), className: "w-full sm:w-48", children: [
      /* @__PURE__ */ jsx("option", { value: "", children: "All types" }),
      TX_TYPES.map((t) => /* @__PURE__ */ jsx("option", { value: t.id, children: t.label }, t.id))
    ] }) }),
    filtered.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: ArrowLeftRight, title: "No transactions recorded", subtitle: "Record a transaction from the Inventory Items tab." }) : /* @__PURE__ */ jsx("div", { className: "overflow-x-auto rounded-lg border border-slate-200 bg-white", children: /* @__PURE__ */ jsxs("table", { className: "w-full min-w-[720px] text-sm", children: [
      /* @__PURE__ */ jsx("thead", { className: "bg-slate-50 text-left text-xs uppercase text-slate-400", children: /* @__PURE__ */ jsxs("tr", { children: [
        /* @__PURE__ */ jsx("th", { className: "py-2.5 pl-4", children: "Date" }),
        /* @__PURE__ */ jsx("th", { children: "Item" }),
        /* @__PURE__ */ jsx("th", { children: "Type" }),
        /* @__PURE__ */ jsx("th", { children: "Qty" }),
        /* @__PURE__ */ jsx("th", { children: "From" }),
        /* @__PURE__ */ jsx("th", { children: "To" }),
        /* @__PURE__ */ jsx("th", { className: "pr-4", children: "Remarks" })
      ] }) }),
      /* @__PURE__ */ jsx("tbody", { children: filtered.map((tx) => {
        const meta = TX_TYPES.find((t) => t.id === tx.type);
        const Icon = meta?.icon || RefreshCcw;
        return /* @__PURE__ */ jsxs("tr", { className: "border-t border-slate-100", children: [
          /* @__PURE__ */ jsx("td", { className: "py-2.5 pl-4 text-slate-500", children: fmtDate(tx.date) }),
          /* @__PURE__ */ jsx("td", { className: "font-medium text-slate-700", children: tx.itemName }),
          /* @__PURE__ */ jsx("td", { children: /* @__PURE__ */ jsxs("span", { className: "inline-flex items-center gap-1.5 text-xs font-medium", style: { color: meta?.color }, children: [
            /* @__PURE__ */ jsx(Icon, { size: 14 }),
            " ",
            meta?.label
          ] }) }),
          /* @__PURE__ */ jsx("td", { className: "text-slate-700", children: tx.qty }),
          /* @__PURE__ */ jsx("td", { className: "text-slate-500", children: tx.fromHospitalId ? hospitalName(tx.fromHospitalId) : "-" }),
          /* @__PURE__ */ jsx("td", { className: "text-slate-500", children: tx.toHospitalId ? hospitalName(tx.toHospitalId) : "-" }),
          /* @__PURE__ */ jsx("td", { className: "pr-4 text-slate-400", children: tx.remarks || "-" })
        ] }, tx.id);
      }) })
    ] }) })
  ] });
}
var FIELD_TYPES = [
  { id: "text", label: "Text" },
  { id: "phone", label: "Phone number" },
  { id: "number", label: "Number" },
  { id: "date", label: "Date" },
  { id: "textarea", label: "Long text" },
  { id: "select", label: "Dropdown list" }
];
var OPTION_SOURCES = {
  designations: "Designations list",
  departments: "Departments list",
  hospitals: "Hospitals & warehouses",
  warehouseTypes: "Hospital / warehouse types",
  custom: "Custom list (type your own options)"
};
function fieldOptions(field, data) {
  if (field.source === "hospitals") return data.hospitals.map((h) => ({ value: h.id, label: h.name }));
  if (field.source === "custom") return (field.options || []).map((o) => ({ value: o, label: o }));
  return (data[field.source] || []).map((o) => ({ value: o, label: o }));
}
function fieldDisplay(field, record, data) {
  const v = record[field.key];
  if (v === void 0 || v === null || v === "") return "-";
  if (field.type === "select" && field.source === "hospitals") return data.hospitals.find((h) => h.id === v)?.name || "-";
  return String(v);
}
function initialRecord(fields, data, base) {
  const rec = { ...base };
  fields.forEach((f) => {
    if (rec[f.key] === void 0) rec[f.key] = f.type === "select" && f.required ? fieldOptions(f, data)[0]?.value ?? "" : "";
  });
  return rec;
}
var missingRequired = (fields, form) => fields.some((f) => f.required && String(form[f.key] ?? "").trim() === "");
function DynamicFields({ fields, form, setForm, data, errors = {} }) {
  return /* @__PURE__ */ jsx("div", { className: "grid grid-cols-1 gap-3 sm:grid-cols-2", children: fields.map((f) => {
    const val = form[f.key] ?? "";
    const on = (e) => setForm((prev) => ({ ...prev, [f.key]: e.target.value }));
    return /* @__PURE__ */ jsxs(Field, { label: f.label, required: f.required, className: f.type === "textarea" ? "sm:col-span-2" : "", children: [
      f.type === "select" ? /* @__PURE__ */ jsxs(Select, { value: val, onChange: on, children: [
        /* @__PURE__ */ jsx("option", { value: "", children: "Select..." }),
        fieldOptions(f, data).map((o) => /* @__PURE__ */ jsx("option", { value: o.value, children: o.label }, o.value))
      ] }) : f.type === "textarea" ? /* @__PURE__ */ jsx(TextArea, { rows: 2, value: val, onChange: on }) : /* @__PURE__ */ jsx(
        TextInput,
        {
          type: f.type === "phone" ? "tel" : f.type === "number" ? "number" : f.type === "date" ? "date" : "text",
          inputMode: f.type === "phone" ? "tel" : void 0,
          placeholder: f.type === "phone" ? "03XX-XXXXXXX" : "",
          value: val,
          onChange: on
        }
      ),
      errors[f.key] && /* @__PURE__ */ jsx("p", { className: "text-xs font-medium text-red-600", children: errors[f.key] })
    ] }, f.id);
  }) });
}
function FieldBuilder({ title, description, fields, onChange, sources }) {
  const [confirmId, setConfirmId] = useState(null);
  const set = (id, patch) => onChange(fields.map((f) => f.id === id ? { ...f, ...patch } : f));
  const move = (i, d) => {
    const j = i + d;
    if (j < 0 || j >= fields.length) return;
    const a = [...fields];
    [a[i], a[j]] = [a[j], a[i]];
    onChange(a);
  };
  const add = () => onChange([...fields, { id: uid("fld"), key: `cf_${Date.now().toString(36)}`, label: "New field", type: "text", required: false, showInTable: false }]);
  return /* @__PURE__ */ jsxs("div", { className: "rounded-lg border border-slate-200 bg-white p-4", children: [
    /* @__PURE__ */ jsxs("div", { className: "mb-3 flex flex-wrap items-start justify-between gap-2", children: [
      /* @__PURE__ */ jsxs("div", { children: [
        /* @__PURE__ */ jsxs("h4", { className: "text-sm font-semibold text-slate-800", children: [
          title,
          " ",
          /* @__PURE__ */ jsxs("span", { className: "font-normal text-slate-400", children: [
            "(",
            fields.length,
            ")"
          ] })
        ] }),
        /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: description })
      ] }),
      /* @__PURE__ */ jsxs(Btn, { type: "button", variant: "primary", onClick: add, children: [
        /* @__PURE__ */ jsx(Plus, { size: 15 }),
        " Add field"
      ] })
    ] }),
    /* @__PURE__ */ jsx("div", { className: "flex flex-col gap-2", children: fields.map((f, i) => /* @__PURE__ */ jsxs("div", { className: "rounded-md border border-slate-200 bg-slate-50 p-3", children: [
      /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 gap-2 sm:grid-cols-[2fr_1fr]", children: [
        /* @__PURE__ */ jsx(Field, { label: "Field label", children: /* @__PURE__ */ jsx(TextInput, { value: f.label, onChange: (e) => set(f.id, { label: e.target.value }) }) }),
        /* @__PURE__ */ jsx(Field, { label: "Field type", children: /* @__PURE__ */ jsx(Select, { value: f.type, disabled: f.locked && f.type === "select", onChange: (e) => set(f.id, { type: e.target.value, source: e.target.value === "select" ? f.source || sources[0] : void 0 }), children: FIELD_TYPES.filter((ft) => !f.locked || ft.id === f.type).map((ft) => /* @__PURE__ */ jsx("option", { value: ft.id, children: ft.label }, ft.id)) }) })
      ] }),
      f.type === "select" && !f.locked && /* @__PURE__ */ jsxs("div", { className: "mt-2 grid grid-cols-1 gap-2 sm:grid-cols-2", children: [
        /* @__PURE__ */ jsx(Field, { label: "Dropdown options come from", children: /* @__PURE__ */ jsx(Select, { value: f.source || sources[0], onChange: (e) => set(f.id, { source: e.target.value }), children: sources.map((s) => /* @__PURE__ */ jsx("option", { value: s, children: OPTION_SOURCES[s] }, s)) }) }),
        f.source === "custom" && /* @__PURE__ */ jsx(Field, { label: "Options (comma separated)", children: /* @__PURE__ */ jsx(TextInput, { value: (f.options || []).join(", "), onChange: (e) => set(f.id, { options: e.target.value.split(",").map((x) => x.trim()).filter(Boolean) }) }) })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "mt-2 flex flex-wrap items-center justify-between gap-2", children: [
        /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap items-center gap-4 text-sm text-slate-700", children: [
          /* @__PURE__ */ jsxs("label", { className: "flex items-center gap-1.5", children: [
            /* @__PURE__ */ jsx("input", { type: "checkbox", className: "h-4 w-4", checked: !!f.required, disabled: f.locked, onChange: (e) => set(f.id, { required: e.target.checked }) }),
            " Required"
          ] }),
          /* @__PURE__ */ jsxs("label", { className: "flex items-center gap-1.5", children: [
            /* @__PURE__ */ jsx("input", { type: "checkbox", className: "h-4 w-4", checked: !!f.showInTable, onChange: (e) => set(f.id, { showInTable: e.target.checked }) }),
            " Show in list"
          ] }),
          /* @__PURE__ */ jsxs("label", { className: "flex items-center gap-1.5", children: [
            /* @__PURE__ */ jsx("input", { type: "checkbox", className: "h-4 w-4", checked: fieldIsUnique(f), onChange: (e) => set(f.id, { unique: e.target.checked }) }),
            " No duplicates"
          ] }),
          f.locked && /* @__PURE__ */ jsx("span", { className: "text-[11px] text-slate-400", children: "Core field - can be renamed but not removed" })
        ] }),
        /* @__PURE__ */ jsxs("div", { className: "flex gap-1", children: [
          /* @__PURE__ */ jsx("button", { type: "button", disabled: i === 0, onClick: () => move(i, -1), className: "rounded p-1.5 text-slate-500 hover:bg-slate-200 disabled:opacity-30", "aria-label": "Move up", children: /* @__PURE__ */ jsx(ChevronDown, { size: 15, className: "rotate-180" }) }),
          /* @__PURE__ */ jsx("button", { type: "button", disabled: i === fields.length - 1, onClick: () => move(i, 1), className: "rounded p-1.5 text-slate-500 hover:bg-slate-200 disabled:opacity-30", "aria-label": "Move down", children: /* @__PURE__ */ jsx(ChevronDown, { size: 15 }) }),
          /* @__PURE__ */ jsx("button", { type: "button", disabled: f.locked, onClick: () => setConfirmId(f.id), className: "rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600 disabled:opacity-30", "aria-label": "Delete field", children: /* @__PURE__ */ jsx(Trash2, { size: 15 }) })
        ] })
      ] })
    ] }, f.id)) }),
    confirmId && /* @__PURE__ */ jsx(
      ConfirmDialog,
      {
        message: "Remove this field from the form? Values already saved stay in the database but will no longer be shown.",
        confirmLabel: "Remove field",
        onCancel: () => setConfirmId(null),
        onConfirm: () => {
          onChange(fields.filter((f) => f.id !== confirmId));
          setConfirmId(null);
        }
      }
    )
  ] });
}
var DEFAULT_UNIQUE_IDS = /* @__PURE__ */ new Set(["sf-phone", "hf-name"]);
var fieldIsUnique = (f) => f.unique !== void 0 ? !!f.unique : DEFAULT_UNIQUE_IDS.has(f.id);
function dupErrors(fields, form, records, kind) {
  const errs = {};
  const others = records.filter((r) => r.id !== form.id);
  fields.forEach((f) => {
    if (!fieldIsUnique(f)) return;
    const key = (r) => f.type === "phone" ? String(r[f.key] ?? "").replace(/\D/g, "") : normText(r[f.key]);
    const mine = key(form);
    if (!mine) return;
    const hit = others.find((r) => key(r) === mine);
    if (hit) errs[f.key] = `${f.label} "${form[f.key]}" already exists${hit.name && f.key !== "name" ? ` (${hit.name})` : ""}. Duplicates are not allowed.`;
  });
  if (kind === "staff" && !errs.name && form.name && form.hospitalId && others.some((r) => normText(r.name) === normText(form.name) && r.hospitalId === form.hospitalId)) {
    errs.name = "A staff member with this name already exists in this hospital.";
  }
  return errs;
}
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
      return { ...prev, hospitals: exists ? prev.hospitals.map((h) => h.id === w.id ? w : h) : [...prev.hospitals, w] };
    });
    setShowForm(false);
    setEditing(null);
  }
  function remove(id) {
    update((prev) => ({ ...prev, hospitals: prev.hospitals.filter((h) => h.id !== id) }));
  }
  return /* @__PURE__ */ jsxs("div", { children: [
    /* @__PURE__ */ jsx(Toolbar, { title: "Hospitals & warehouses", subtitle: "Configure locations. Form fields and location types can be changed from Admin Settings.", children: /* @__PURE__ */ jsxs(Btn, { variant: "primary", onClick: () => {
      setEditing(null);
      setShowForm(true);
    }, children: [
      /* @__PURE__ */ jsx(Plus, { size: 15 }),
      " Add location"
    ] }) }),
    data.hospitals.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: Building2, title: "No warehouses or hospitals configured" }) : /* @__PURE__ */ jsx("div", { className: "grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3", children: data.hospitals.map((w) => {
      const ti = types.indexOf(w.type);
      return /* @__PURE__ */ jsxs("div", { className: "rounded-lg border border-slate-200 bg-white p-4", children: [
        /* @__PURE__ */ jsxs("div", { className: "mb-2 flex items-start justify-between", children: [
          /* @__PURE__ */ jsx(Badge, { tone: typeTones[(ti < 0 ? 3 : ti) % typeTones.length], children: w.type || "-" }),
          /* @__PURE__ */ jsxs("div", { className: "flex gap-1", children: [
            /* @__PURE__ */ jsx("button", { title: "Edit", className: "rounded p-1.5 text-slate-400 hover:bg-slate-200 hover:text-slate-700", onClick: () => {
              setEditing(w);
              setShowForm(true);
            }, children: /* @__PURE__ */ jsx(Pencil, { size: 14 }) }),
            /* @__PURE__ */ jsx("button", { title: "Delete", className: "rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600", onClick: () => setConfirmDeleteId(w.id), children: /* @__PURE__ */ jsx(Trash2, { size: 14 }) })
          ] })
        ] }),
        /* @__PURE__ */ jsx("p", { className: "font-medium text-slate-800", children: w.name }),
        /* @__PURE__ */ jsx("dl", { className: "mt-1 grid grid-cols-[auto_1fr] gap-x-2 gap-y-0.5 text-xs", children: extraFields.filter((f) => w[f.key]).map((f) => /* @__PURE__ */ jsxs(Fragment, { children: [
          /* @__PURE__ */ jsx("dt", { className: "text-slate-400", children: f.label }),
          /* @__PURE__ */ jsx("dd", { className: "text-slate-600", children: fieldDisplay(f, w, data) })
        ] }, f.id)) })
      ] }, w.id);
    }) }),
    showForm && /* @__PURE__ */ jsx(WarehouseFormModal, { warehouse: editing, data, onSave: save, onClose: () => {
      setShowForm(false);
      setEditing(null);
    } }),
    confirmDeleteId && /* @__PURE__ */ jsx(
      ConfirmDialog,
      {
        message: "Delete this warehouse / hospital? This cannot be undone.",
        onCancel: () => setConfirmDeleteId(null),
        onConfirm: () => {
          remove(confirmDeleteId);
          setConfirmDeleteId(null);
        }
      }
    )
  ] });
}
function WarehouseFormModal({ warehouse, data, onSave, onClose }) {
  const fields = data.hospitalFields || [];
  const [form, setForm] = useState(() => initialRecord(fields, data, warehouse || { id: uid("wh") }));
  const errors = dupErrors(fields, form, data.hospitals, "hospital");
  return /* @__PURE__ */ jsxs(Modal, { title: warehouse ? "Edit location" : "Add warehouse / hospital", onClose, children: [
    /* @__PURE__ */ jsx(DynamicFields, { fields, form, setForm, data, errors }),
    /* @__PURE__ */ jsxs("div", { className: "mt-5 flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
      /* @__PURE__ */ jsx(Btn, { variant: "primary", disabled: missingRequired(fields, form) || Object.keys(errors).length > 0, onClick: () => onSave(form), children: "Save" })
    ] })
  ] });
}
var CUSTODY_TYPES = {
  TAKEOVER_SOURCE: { label: "Takeover (from source)", icon: Inbox, color: "#0F6E56", tone: "green" },
  HANDOVER: { label: "Handover (to hospital)", icon: Send, color: "#185FA5", tone: "blue" },
  TAKEOVER_HOSPITAL: { label: "Takeover (from hospital)", icon: ClipboardCheck, color: "#854F0B", tone: "amber" },
  REPLACED_OUT: { label: "Replaced - removed from hospital", icon: RefreshCcw, color: "#A32D2D", tone: "red" },
  REPLACED_IN: { label: "Replaced - issued to hospital", icon: RefreshCcw, color: "#0F6E56", tone: "green" },
  ADDED: { label: "Record created", icon: Plus, color: "#5F5E5A", tone: "slate" },
  EDITED: { label: "Details edited", icon: Pencil, color: "#5F5E5A", tone: "slate" },
  IMEI_UPDATED: { label: "IMEI updated", icon: Pencil, color: "#5F5E5A", tone: "slate" }
};
function custodyMeta(type) {
  return CUSTODY_TYPES[type] || { label: type || "Event", icon: History, color: "#5F5E5A", tone: "slate" };
}
function TabletsTab({ data, update }) {
  const [view, setView] = useState("devices");
  const [search, setSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState(null);
  const [takeoverSourceTablet, setTakeoverSourceTablet] = useState(null);
  const [handoverTablet, setHandoverTablet] = useState(null);
  const [takeoverHospitalTablet, setTakeoverHospitalTablet] = useState(null);
  const [showLetterModal, setShowLetterModal] = useState(false);
  const [showReplacementModal, setShowReplacementModal] = useState(false);
  const [expanded, setExpanded] = useState(null);
  const [importSummary, setImportSummary] = useState(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);
  const [selectedForHandover, setSelectedForHandover] = useState(/* @__PURE__ */ new Set());
  const [showImeiModal, setShowImeiModal] = useState(false);
  const [statusFilter, setStatusFilter] = useState("");
  const [locationFilter, setLocationFilter] = useState("");
  const [tagFilter, setTagFilter] = useState("");
  const [nadraFilter, setNadraFilter] = useState("");
  const [sortBy, setSortBy] = useState("newest");
  const [notice, setNotice] = useState(null);
  const [flashId, setFlashId] = useState(null);
  const [commentAuthor, setCommentAuthor] = useState("");
  const [confirmDeleteComment, setConfirmDeleteComment] = useState(null);
  const [viewLetter, setViewLetter] = useState(null);
  const [confirmDeleteLetter, setConfirmDeleteLetter] = useState(null);
  const [lettersMode, setLettersMode] = useState("register");
  const fileInputRef = useRef(null);
  useEffect(() => {
    if (!flashId) return;
    const tm = setTimeout(() => setFlashId(null), 6e3);
    return () => clearTimeout(tm);
  }, [flashId]);
  useEffect(() => {
    if (!notice) return;
    const tm = setTimeout(() => setNotice(null), 9e3);
    return () => clearTimeout(tm);
  }, [notice]);
  const toggleSelectForHandover = (id) => setSelectedForHandover((prev) => {
    const next = new Set(prev);
    if (next.has(id)) next.delete(id);
    else next.add(id);
    return next;
  });
  const hospitalName = (id) => data.hospitals.find((h) => h.id === id)?.name || "-";
  const staffName = (id) => data.staff.find((s) => s.id === id)?.name || "-";
  const hasActiveFilters = !!(search || statusFilter || locationFilter || tagFilter || nadraFilter);
  const resetFilters = () => {
    setSearch("");
    setStatusFilter("");
    setLocationFilter("");
    setTagFilter("");
    setNadraFilter("");
  };
  const announceAdded = (id, serial, wasExisting = false) => {
    resetFilters();
    setSortBy(wasExisting ? "updated" : "newest");
    setView("devices");
    setFlashId(id);
    setNotice({ tone: "ok", text: wasExisting ? `Device ${serial} updated - shown at the top of the list.` : `Device ${serial} added - shown at the top of the list with a "New" tag.` });
  };
  const statusCounts = useMemo(() => {
    const c = {};
    data.tablets.forEach((t) => {
      c[t.status] = (c[t.status] || 0) + 1;
    });
    return c;
  }, [data.tablets]);
  const usedTags = useMemo(() => {
    let all = [];
    data.tablets.forEach((t) => {
      all = mergeTags(all, t.tags || []);
    });
    return all.sort((a, b) => a.localeCompare(b));
  }, [data.tablets]);
  const locationOptions = useMemo(() => {
    const counts = {};
    data.tablets.forEach((t) => {
      if (t.currentHospitalId) counts[t.currentHospitalId] = (counts[t.currentHospitalId] || 0) + 1;
    });
    return data.hospitals.filter((h) => counts[h.id]).map((h) => ({ id: h.id, name: h.name, count: counts[h.id] }));
  }, [data.tablets, data.hospitals]);
  const filtered = useMemo(() => {
    let list = data.tablets.map((t, idx) => ({ t, idx }));
    if (statusFilter) list = list.filter(({ t }) => t.status === statusFilter);
    if (locationFilter) list = list.filter(({ t }) => t.currentHospitalId === locationFilter);
    if (tagFilter) list = list.filter(({ t }) => (t.tags || []).some((x) => sameTag(x, tagFilter)));
    if (nadraFilter) list = list.filter(({ t }) => nadraFilter === "yes" ? !!t.nadraInstalled : !t.nadraInstalled);
    const q = search.trim();
    if (q) {
      const byEnd = isDigitQuery(q) ? list.filter(({ t }) => endsWithDigits(t, q)) : [];
      list = byEnd.length ? byEnd : list.filter(({ t }) => matchesQuery(deviceHaystack(t, data.hospitals, data.staff), q));
    }
    const created = (t) => t.createdAt ? new Date(t.createdAt).getTime() : 0;
    const lastActivity = (t) => {
      const h = t.history && t.history[0];
      const v = h && (h.ts || h.date) || t.createdAt;
      return v ? new Date(v).getTime() : 0;
    };
    list.sort((a, b) => {
      if (sortBy === "oldest") return created(a.t) - created(b.t) || a.idx - b.idx;
      if (sortBy === "updated") return lastActivity(b.t) - lastActivity(a.t) || b.idx - a.idx;
      if (sortBy === "serial") return String(a.t.serialNumber).localeCompare(String(b.t.serialNumber), void 0, { numeric: true });
      return created(b.t) - created(a.t) || b.idx - a.idx;
    });
    return list.map(({ t }) => t);
  }, [data.tablets, data.hospitals, data.staff, search, statusFilter, locationFilter, tagFilter, nadraFilter, sortBy]);
  const addTagToDevice = (id, tag) => update((prev) => ({
    ...prev,
    tablets: prev.tablets.map((t) => t.id === id ? { ...t, tags: mergeTags(t.tags || [], [tag.trim().replace(/^#/, "")]) } : t)
  }));
  const removeTagFromDevice = (id, tag) => update((prev) => ({
    ...prev,
    tablets: prev.tablets.map((t) => t.id === id ? { ...t, tags: (t.tags || []).filter((x) => !sameTag(x, tag)) } : t)
  }));
  const addCommentToDevice = (id, { text, author, tags }) => update((prev) => ({
    ...prev,
    tablets: prev.tablets.map((t) => t.id !== id ? t : {
      ...t,
      tags: mergeTags(t.tags || [], tags),
      comments: [{ id: uid("cmt"), text: text.trim(), author: (author || "").trim(), tags, ts: nowISO() }, ...t.comments || []]
    })
  }));
  const deleteCommentFromDevice = (id, commentId) => update((prev) => ({
    ...prev,
    tablets: prev.tablets.map((t) => t.id !== id ? t : { ...t, comments: (t.comments || []).filter((c) => c.id !== commentId) })
  }));
  const tagSuggestions = mergeTags(usedTags, TAG_PRESETS).concat((data.handoverOfficers || []).map((o) => `@${o.name}`));
  const authorSuggestions = (data.handoverOfficers || []).map((o) => o.name);
  const letters = data.letters || [];
  const reconstructCandidates = useMemo(
    () => reconstructLettersFromHistory(data),
    [data.tablets, data.barcodeRolls, data.transactions, data.letters, data.dismissedLetterKeys, data.hospitals, data.staff]
  );
  const addReconstructedLetters = () => {
    const n = reconstructCandidates.length;
    update((prev) => ({ ...prev, letters: [...prev.letters || [], ...reconstructLettersFromHistory(prev)] }));
    setNotice({ tone: "ok", text: `${n} earlier letter${n === 1 ? "" : "s"} added to the register (marked "From history").` });
  };
  const deleteLetter = (id) => update((prev) => {
    const rec = (prev.letters || []).find((l) => l.id === id);
    return {
      ...prev,
      letters: (prev.letters || []).filter((l) => l.id !== id),
      dismissedLetterKeys: rec && rec.sourceKey ? [...prev.dismissedLetterKeys || [], rec.sourceKey] : prev.dismissedLetterKeys || []
    };
  });
  function processImportRows(rows) {
    const warnings = [];
    let created = 0, updated = 0;
    const importStart = Date.now();
    const KNOWN_FIELD_ALIASES = {
      imei: ["imei", "imei no", "imei number", "imei/serial no", "serial number", "serial no", "serial", "device serial"],
      appInstalled: ["app installed", "nadra app", "nadra app installed", "app"],
      status: ["status", "device status", "condition"],
      hospitalName: ["hospital name", "hospital", "facility", "facility name"],
      handedTo: ["handed over to person", "handed over to", "handed to", "assigned staff", "assigned to", "taken over by", "person"]
    };
    update((prev) => {
      let tablets = [...prev.tablets];
      const seenInFile = /* @__PURE__ */ new Set();
      rows.forEach((row, idx) => {
        const rowKeys = Object.keys(row);
        const consumedKeys = /* @__PURE__ */ new Set();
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
          return val === void 0 || val === null ? "" : String(val).trim();
        };
        const imei = get("imei");
        if (!imei) {
          warnings.push(`Row ${idx + 2}: missing IMEI/Serial column value - skipped.`);
          return;
        }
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
          if (matchedStaff) assignedStaffId = matchedStaff.id;
          else assignedStaffName = handedToRaw;
        }
        const validStatus = TABLET_STATUSES.find((s) => s.toLowerCase() === statusRaw.toLowerCase());
        const status = validStatus || (handedToRaw ? "Assigned" : "In Stock");
        const customFields = {};
        rowKeys.forEach((k) => {
          if (consumedKeys.has(k)) return;
          const val = row[k];
          if (val !== void 0 && val !== null && String(val).trim() !== "") customFields[k.trim()] = String(val).trim();
        });
        const imeiKey = normSerial(imei);
        if (seenInFile.has(imeiKey)) warnings.push(`Row ${idx + 2}: IMEI ${imei} appears more than once in this file - merged into one device (no duplicate created).`);
        seenInFile.add(imeiKey);
        const existingIdx = tablets.findIndex((t) => normSerial(t.serialNumber) === imeiKey);
        const extraNote = Object.keys(customFields).length ? ` Extra columns: ${Object.entries(customFields).map(([k, v]) => `${k}=${v}`).join(", ")}.` : "";
        const historyEntry = {
          date: todayISO(),
          ts: nowISO(),
          type: existingIdx >= 0 ? "EDITED" : "ADDED",
          detail: `Imported from Excel.${hospital ? ` Hospital: ${hospital.name}.` : ""}${handedToRaw ? ` Handed to: ${handedToRaw}.` : ""} Status: ${status}.${extraNote}`
        };
        if (existingIdx >= 0) {
          tablets[existingIdx] = {
            ...tablets[existingIdx],
            nadraInstalled,
            status,
            currentHospitalId: hospital?.id || tablets[existingIdx].currentHospitalId,
            assignedStaffId,
            assignedStaffName,
            customFields: { ...tablets[existingIdx].customFields || {}, ...customFields },
            history: [historyEntry, ...tablets[existingIdx].history || []]
          };
          updated++;
        } else {
          tablets.push({
            id: uid("tab"),
            serialNumber: imei,
            model: "IVAS Tablet",
            createdAt: new Date(importStart - idx).toISOString(),
            tags: [],
            comments: [],
            currentHospitalId: hospital?.id || "",
            assignedStaffId,
            assignedStaffName,
            nadraInstalled,
            batteryHealth: 100,
            status,
            remarks: "",
            customFields,
            history: [historyEntry]
          });
          created++;
        }
      });
      return { ...prev, tablets };
    });
    setImportSummary({ created, updated, warnings });
    resetFilters();
    setSortBy("newest");
    setView("devices");
  }
  async function handleImportFile(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
      if (rows.length === 0) {
        setImportSummary({ created: 0, updated: 0, warnings: ["The file has no data rows."] });
        return;
      }
      processImportRows(rows);
    } catch (err) {
      setImportSummary({ created: 0, updated: 0, warnings: ["Could not read this file. Please upload a valid .xlsx, .xls, or .csv file."] });
    } finally {
      e.target.value = "";
    }
  }
  function save(t) {
    const isNewDevice = !data.tablets.some((x) => x.id === t.id);
    if (!isNewDevice) {
      const clash = findTabletDup(data.tablets, t.serialNumber, t.id);
      if (clash) {
        setNotice({ tone: "warn", text: `IMEI/serial ${clash.serialNumber} already belongs to another device. Changes were NOT saved - duplicates are not allowed.` });
        return;
      }
    }
    if (isNewDevice) {
      const dup = findTabletDup(data.tablets, t.serialNumber, t.id);
      if (dup) {
        setShowForm(false);
        setEditing(null);
        resetFilters();
        setSearch(dup.serialNumber);
        setView("devices");
        setFlashId(dup.id);
        setExpanded(dup.id);
        setNotice({ tone: "warn", text: `A device with IMEI/serial ${dup.serialNumber} already exists - it is shown below. No duplicate was created.` });
        return;
      }
    }
    update((prev) => {
      const exists = prev.tablets.some((x) => x.id === t.id);
      if (findTabletDup(prev.tablets, t.serialNumber, t.id)) return prev;
      const history = exists ? [{ date: todayISO(), ts: nowISO(), type: "EDITED", detail: "Device details updated" }, ...t.history || []] : [{ date: todayISO(), ts: nowISO(), type: "ADDED", detail: "Device record created" }];
      return {
        ...prev,
        tablets: exists ? prev.tablets.map((x) => x.id === t.id ? { ...t, history } : x) : [...prev.tablets, { ...t, createdAt: nowISO(), comments: [], history }]
      };
    });
    setShowForm(false);
    setEditing(null);
    if (isNewDevice) announceAdded(t.id, t.serialNumber);
  }
  function remove(id) {
    update((prev) => ({ ...prev, tablets: prev.tablets.filter((x) => x.id !== id) }));
  }
  function takeoverFromSource(payload) {
    const newId = uid("tab");
    update((prev) => {
      const conditionOk = payload.overallCondition !== "Damaged";
      const historyEntry = {
        date: payload.date,
        ts: nowISO(),
        type: "TAKEOVER_SOURCE",
        detail: `Received from ${payload.source}${payload.receivedBy ? ` by ${payload.receivedBy}` : ""} into ${hospitalName(payload.warehouseId)}. Condition: ${payload.overallCondition}. Checklist passed: ${payload.checklist.filter(Boolean).length}/${payload.checklistLabels.length}.${payload.remarks ? " Remarks: " + payload.remarks : ""}`
      };
      const existing = prev.tablets.find((t) => t.id === payload.tabletId) || findTabletDup(prev.tablets, payload.serialNumber);
      if (existing) {
        return {
          ...prev,
          tablets: prev.tablets.map((t) => t.id !== existing.id ? t : {
            ...t,
            currentHospitalId: payload.warehouseId,
            assignedStaffId: null,
            status: conditionOk ? "In Stock" : "Damaged",
            history: [historyEntry, ...t.history || []]
          })
        };
      }
      const newTablet = {
        id: newId,
        serialNumber: payload.serialNumber,
        model: payload.model,
        createdAt: nowISO(),
        tags: [],
        comments: [],
        currentHospitalId: payload.warehouseId,
        assignedStaffId: null,
        nadraInstalled: false,
        batteryHealth: payload.batteryHealth || 100,
        status: conditionOk ? "In Stock" : "Damaged",
        remarks: payload.remarks,
        history: [historyEntry]
      };
      return { ...prev, tablets: [...prev.tablets, newTablet] };
    });
    setTakeoverSourceTablet(null);
    announceAdded(payload.tabletId || newId, payload.serialNumber, !!payload.tabletId);
  }
  function handover(tablet, payload) {
    update((prev) => ({
      ...prev,
      tablets: prev.tablets.map((t) => t.id !== tablet.id ? t : {
        ...t,
        currentHospitalId: payload.hospitalId,
        assignedStaffId: payload.staffId,
        status: "Assigned",
        history: [{
          date: payload.date,
          ts: nowISO(),
          type: "HANDOVER",
          detail: `Handed over to ${hospitalName(payload.hospitalId)} / ${staffName(payload.staffId)}${payload.handedOverBy ? ` by ${payload.handedOverBy}` : ""}. Condition: ${payload.condition}. Accessories given: ${payload.accessories.join(", ") || "None"}.${payload.remarks ? " Remarks: " + payload.remarks : ""}`
        }, ...t.history || []]
      })
    }));
    setHandoverTablet(null);
  }
  function takeoverFromHospital(tablet, payload) {
    update((prev) => ({
      ...prev,
      tablets: prev.tablets.map((t) => t.id !== tablet.id ? t : {
        ...t,
        assignedStaffId: null,
        status: payload.condition === "Damaged" ? "Damaged" : "In Stock",
        remarks: payload.remarks,
        history: [{
          date: payload.date,
          ts: nowISO(),
          type: "TAKEOVER_HOSPITAL",
          detail: `Taken over from ${hospitalName(t.currentHospitalId)}${payload.receivedBy ? ` by ${payload.receivedBy}` : ""}. Condition: ${payload.condition}. Accessories returned: ${payload.accessories.join(", ") || "None"}.${payload.inspectionNotes ? " Inspection: " + payload.inspectionNotes : ""}${payload.remarks ? " Remarks: " + payload.remarks : ""}`
        }, ...t.history || []]
      })
    }));
    setTakeoverHospitalTablet(null);
  }
  function handoverViaLetter(letter) {
    update((prev) => {
      const letterId = uid("ltr");
      const hospital = prev.hospitals.find((h) => h.id === letter.hospitalId);
      const tablets = prev.tablets.map((t) => {
        const row = letter.rows.find((r) => r.tabletId === t.id);
        if (!row) return t;
        return {
          ...t,
          currentHospitalId: letter.hospitalId,
          assignedStaffId: letter.takenOverStaffId || null,
          assignedStaffName: letter.takenOverStaffId ? null : letter.takenOverName,
          status: "Assigned",
          history: [{
            date: row.date,
            ts: nowISO(),
            type: "HANDOVER",
            letterId,
            detail: `Handed over to ${hospitalName(letter.hospitalId)} / ${letter.takenOverName}${letter.takenOverDesignation ? ` (${letter.takenOverDesignation})` : ""} by ${letter.handingOverName}${letter.handingOverDesignation ? ` (${letter.handingOverDesignation})` : ""}. Counter: ${row.counter || "-"}. Status: ${row.status || "-"}.${letter.refNo ? ` Ref: ${letter.refNo}.` : ""}`
          }, ...t.history || []]
        };
      });
      let barcodeRolls = [...prev.barcodeRolls || []];
      (letter.barcodeRows || []).forEach((row) => {
        const serial = (row.serialNumber || "").trim();
        if (!serial) return;
        const idx = barcodeRolls.findIndex((b) => b.serialNumber.trim().toLowerCase() === serial.toLowerCase());
        const historyEntry = {
          date: row.date,
          ts: nowISO(),
          type: "HANDOVER",
          letterId,
          detail: `Handed over to ${hospitalName(letter.hospitalId)} / ${letter.takenOverName} by ${letter.handingOverName}. Counter: ${row.counter || "-"}. Status: ${row.status || "-"}.${letter.refNo ? ` Ref: ${letter.refNo}.` : ""}`
        };
        if (idx >= 0) {
          barcodeRolls[idx] = {
            ...barcodeRolls[idx],
            currentHospitalId: letter.hospitalId,
            status: "Assigned",
            assignedStaffId: letter.takenOverStaffId || null,
            assignedStaffName: letter.takenOverStaffId ? null : letter.takenOverName,
            history: [historyEntry, ...barcodeRolls[idx].history || []]
          };
        } else {
          barcodeRolls.push({
            id: uid("bcr"),
            serialNumber: serial,
            status: "Assigned",
            currentHospitalId: letter.hospitalId,
            assignedStaffId: letter.takenOverStaffId || null,
            assignedStaffName: letter.takenOverStaffId ? null : letter.takenOverName,
            history: [historyEntry]
          });
        }
      });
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
          id: uid("txn"),
          itemId: row.itemId,
          itemName: item?.name || "RDT Kits",
          type: "TRANSFER",
          letterId,
          qty,
          fromHospitalId: letter.issuingWarehouseId || null,
          toHospitalId: letter.hospitalId,
          date: row.date,
          remarks: `Handed over via handover letter${letter.refNo ? ` (Ref: ${letter.refNo})` : ""} to ${letter.takenOverName}.`
        }, ...transactions];
      });
      const letterItems = [
        ...letter.rows.map((r) => {
          const t = prev.tablets.find((x) => x.id === r.tabletId);
          return { kind: "tablet", tabletId: r.tabletId, serial: t?.serialNumber || "", description: "IVAS Tablet", counter: r.counter || "", date: r.date, status: r.status || "" };
        }),
        ...(letter.barcodeRows || []).filter((r) => (r.serialNumber || "").trim()).map((r) => ({
          kind: "barcode",
          serial: r.serialNumber.trim(),
          description: "Barcode Roll",
          counter: r.counter || "",
          date: r.date,
          status: r.status || ""
        })),
        ...(letter.kitRows || []).filter((r) => r.itemId && Number(r.boxes) > 0).map((r) => {
          const item = prev.items.find((i) => i.id === r.itemId);
          return { kind: "kit", itemId: r.itemId, itemName: item?.name || "RDT Kits", boxes: Number(r.boxes), description: `${item?.name || "RDT Kits"} (Box)`, counter: r.counter || "", date: r.date, status: r.status || "" };
        })
      ];
      const record = {
        id: letterId,
        type: "HANDOVER",
        refNo: letter.refNo || "",
        letterDate: letter.letterDate,
        createdAt: nowISO(),
        hospitalId: letter.hospitalId,
        hospitalName: hospital?.name || "",
        hospitalLocation: hospital?.location || "",
        handingOverName: letter.handingOverName,
        handingOverDesignation: letter.handingOverDesignation || "",
        takenOverStaffId: letter.takenOverStaffId || null,
        takenOverName: letter.takenOverName,
        takenOverDesignation: letter.takenOverDesignation || "",
        takenOverContact: letter.takenOverContact || "",
        focalPerson: letter.focalPerson || "",
        issuingWarehouseId: letter.issuingWarehouseId || null,
        items: letterItems
      };
      return { ...prev, tablets, barcodeRolls, stockLevels, transactions, letters: [record, ...prev.letters || []] };
    });
    setNotice({ tone: "ok", text: 'Handover letter saved to the register - find it any time under the "Letters & custody" tab.' });
  }
  function applyImeiChanges(changes) {
    if (!changes.length) return;
    update((prev) => {
      const bySerial = new Map(changes.map((c) => [c.old, c.next]));
      const byId = new Map(changes.map((c) => [c.id, c]));
      const rewrite = (txt) => typeof txt === "string" ? txt.replace(/IMEI ([A-Za-z0-9-]+)/g, (m, ser) => bySerial.has(ser) ? `IMEI ${bySerial.get(ser)}` : m) : txt;
      const tablets = prev.tablets.map((t) => {
        const c = byId.get(t.id);
        const oldHist = t.history || [];
        const hist = oldHist.map((h) => {
          if (h.type === "IMEI_UPDATED") return h;
          const d = rewrite(h.detail);
          return d === h.detail ? h : { ...h, detail: d };
        });
        const histChanged = hist.some((h, i) => h !== oldHist[i]);
        if (!c && !histChanged) return t;
        if (!c) return { ...t, history: hist };
        return {
          ...t,
          serialNumber: c.next,
          history: [{ date: todayISO(), ts: nowISO(), type: "IMEI_UPDATED", detail: `IMEI changed from ${c.old} to ${c.next}.` }, ...hist]
        };
      });
      const pick = (id, serial) => id && byId.has(id) ? byId.get(id).next : bySerial.get((serial || "").trim());
      const letters2 = (prev.letters || []).map((l) => {
        let touched = false;
        const items = (l.items || []).map((it) => {
          if (it.kind === "tablet") {
            const n = pick(it.tabletId, it.serial);
            if (n !== void 0 && n !== it.serial) {
              touched = true;
              return { ...it, serial: n };
            }
          } else if (it.kind === "replacement") {
            const o = pick(it.oldTabletId, it.oldSerial);
            const n = pick(it.newTabletId, it.newSerial);
            if (o !== void 0 && o !== it.oldSerial || n !== void 0 && n !== it.newSerial) {
              touched = true;
              return { ...it, oldSerial: o !== void 0 ? o : it.oldSerial, newSerial: n !== void 0 ? n : it.newSerial };
            }
          }
          return it;
        });
        return touched ? { ...l, items } : l;
      });
      return { ...prev, tablets, letters: letters2 };
    });
    setNotice({ tone: "ok", text: `IMEI updated on ${changes.length} device${changes.length === 1 ? "" : "s"}. Each device's history shows the old and new IMEI.` });
  }
  function replaceViaLetter(letter) {
    update((prev) => {
      const letterId = uid("ltr");
      const hospital = prev.hospitals.find((h) => h.id === letter.hospitalId);
      const serialOf = (id) => prev.tablets.find((x) => x.id === id)?.serialNumber || "-";
      const tablets = prev.tablets.map((t) => {
        const asOld = letter.rows.find((r) => r.oldTabletId === t.id);
        const asNew = letter.rows.find((r) => r.newTabletId === t.id);
        if (asOld) {
          return {
            ...t,
            status: asOld.oldStatus || "Damaged",
            assignedStaffId: null,
            assignedStaffName: null,
            history: [{
              date: asOld.date,
              ts: nowISO(),
              type: "REPLACED_OUT",
              letterId,
              detail: `Replaced with new device IMEI ${serialOf(asOld.newTabletId)} at ${hospitalName(letter.hospitalId)}. Reason: ${asOld.reason || "-"}. Processed by ${letter.handingOverName}.${letter.refNo ? ` Ref: ${letter.refNo}.` : ""}`
            }, ...t.history || []]
          };
        }
        if (asNew) {
          return {
            ...t,
            currentHospitalId: letter.hospitalId,
            assignedStaffId: letter.takenOverStaffId || null,
            assignedStaffName: letter.takenOverStaffId ? null : letter.takenOverName,
            status: "Assigned",
            history: [{
              date: asNew.date,
              ts: nowISO(),
              type: "REPLACED_IN",
              letterId,
              detail: `Issued to ${hospitalName(letter.hospitalId)} / ${letter.takenOverName} replacing old device IMEI ${serialOf(asNew.oldTabletId)}. Reason: ${asNew.reason || "-"}. Counter: ${asNew.counter || "-"}.${letter.refNo ? ` Ref: ${letter.refNo}.` : ""}`
            }, ...t.history || []]
          };
        }
        return t;
      });
      const record = {
        id: letterId,
        type: "REPLACEMENT",
        refNo: letter.refNo || "",
        letterDate: letter.letterDate,
        createdAt: nowISO(),
        hospitalId: letter.hospitalId,
        hospitalName: hospital?.name || "",
        hospitalLocation: hospital?.location || "",
        handingOverName: letter.handingOverName,
        handingOverDesignation: letter.handingOverDesignation || "",
        takenOverStaffId: letter.takenOverStaffId || null,
        takenOverName: letter.takenOverName,
        takenOverDesignation: letter.takenOverDesignation || "",
        takenOverContact: letter.takenOverContact || "",
        focalPerson: "",
        items: letter.rows.map((r) => ({
          kind: "replacement",
          oldTabletId: r.oldTabletId,
          oldSerial: serialOf(r.oldTabletId),
          newTabletId: r.newTabletId,
          newSerial: serialOf(r.newTabletId),
          reason: r.reason || "",
          counter: r.counter || "",
          date: r.date,
          status: r.status || "",
          oldStatus: r.oldStatus || ""
        }))
      };
      return { ...prev, tablets, letters: [record, ...prev.letters || []] };
    });
    setNotice({ tone: "ok", text: 'Replacement letter saved to the register - find it any time under the "Letters & custody" tab.' });
  }
  const staffLabel = (t) => t.assignedStaffId ? staffName(t.assignedStaffId) : t.assignedStaffName || "-";
  const allLogEntries = useMemo(() => {
    const rows = [];
    data.tablets.forEach((t) => (t.history || []).forEach((h) => rows.push({ ...h, tablet: t })));
    return rows.sort((a, b) => String(b.ts || b.date).localeCompare(String(a.ts || a.date)));
  }, [data.tablets]);
  const renderExpanded = (t) => /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 gap-5 lg:grid-cols-2", children: [
    /* @__PURE__ */ jsx(
      DeviceNotesPanel,
      {
        tablet: t,
        tagSuggestions,
        authorSuggestions,
        author: commentAuthor,
        setAuthor: setCommentAuthor,
        onAddTag: addTagToDevice,
        onRemoveTag: removeTagFromDevice,
        onAddComment: addCommentToDevice,
        onAskDeleteComment: (tabletId, commentId) => setConfirmDeleteComment({ tabletId, commentId }),
        onTagClick: (tg) => setTagFilter(tg)
      }
    ),
    /* @__PURE__ */ jsxs("div", { children: [
      /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Device details" }),
      /* @__PURE__ */ jsxs("dl", { className: "mb-3 grid grid-cols-[auto_1fr] gap-x-3 gap-y-1 text-xs", children: [
        /* @__PURE__ */ jsx("dt", { className: "text-slate-400", children: "Added to system" }),
        /* @__PURE__ */ jsx("dd", { className: "text-slate-700", children: t.createdAt ? fmtDateTime(t.createdAt) : "Before time tracking started" }),
        /* @__PURE__ */ jsx("dt", { className: "text-slate-400", children: "Last activity" }),
        /* @__PURE__ */ jsx("dd", { className: "text-slate-700", children: t.history && t.history[0] ? t.history[0].ts ? fmtDateTime(t.history[0].ts) : fmtDate(t.history[0].date) : "-" }),
        t.remarks && /* @__PURE__ */ jsxs(Fragment2, { children: [
          /* @__PURE__ */ jsx("dt", { className: "text-slate-400", children: "Remarks" }),
          /* @__PURE__ */ jsx("dd", { className: "text-slate-700", children: t.remarks })
        ] })
      ] }),
      t.customFields && Object.keys(t.customFields).length > 0 && /* @__PURE__ */ jsxs("div", { className: "mb-3", children: [
        /* @__PURE__ */ jsx("p", { className: "mb-1.5 text-xs font-semibold uppercase text-slate-400", children: "Additional imported fields" }),
        /* @__PURE__ */ jsx("div", { className: "flex flex-wrap gap-1.5", children: Object.entries(t.customFields).map(([k, v]) => /* @__PURE__ */ jsxs(Badge, { tone: "slate", children: [
          k,
          ": ",
          v
        ] }, k)) })
      ] }),
      /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Custody history" }),
      !t.history || t.history.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: "No custody events recorded yet." }) : /* @__PURE__ */ jsx("ol", { className: "flex flex-col gap-2.5", children: t.history.map((h, i) => {
        const meta = custodyMeta(h.type);
        const Icon = meta.icon;
        return /* @__PURE__ */ jsxs("li", { className: "flex gap-2.5 text-xs", children: [
          /* @__PURE__ */ jsx("span", { className: "mt-0.5 shrink-0", style: { color: meta.color }, children: /* @__PURE__ */ jsx(Icon, { size: 14 }) }),
          /* @__PURE__ */ jsxs("div", { children: [
            /* @__PURE__ */ jsxs("p", { children: [
              /* @__PURE__ */ jsx("span", { className: "font-medium text-slate-700", children: meta.label }),
              " ",
              /* @__PURE__ */ jsxs("span", { className: "text-slate-400", title: h.ts ? `Recorded ${fmtDateTime(h.ts)}` : void 0, children: [
                "- ",
                fmtDate(h.date),
                h.ts ? `, ${fmtTime(h.ts)}` : ""
              ] })
            ] }),
            /* @__PURE__ */ jsx("p", { className: "text-slate-500", children: h.detail })
          ] })
        ] }, i);
      }) })
    ] })
  ] });
  const filteredLog = allLogEntries.filter((e) => matchesQuery(`${e.tablet.serialNumber} ${e.detail} ${custodyMeta(e.type).label}`.toLowerCase(), search));
  return /* @__PURE__ */ jsxs("div", { children: [
    /* @__PURE__ */ jsxs(
      Toolbar,
      {
        title: "Tablet assets - handover / takeover",
        subtitle: "Full chain of custody: receive from source, inspect, hand over to hospitals, and take back.",
        children: [
          /* @__PURE__ */ jsxs(Btn, { variant: "primary", onClick: () => setTakeoverSourceTablet({}), children: [
            /* @__PURE__ */ jsx(Inbox, { size: 15 }),
            " Takeover device"
          ] }),
          /* @__PURE__ */ jsxs(Btn, { onClick: () => setShowLetterModal(true), children: [
            /* @__PURE__ */ jsx(FileText, { size: 15 }),
            " Handover letter"
          ] }),
          /* @__PURE__ */ jsxs(Btn, { onClick: () => setShowReplacementModal(true), children: [
            /* @__PURE__ */ jsx(RefreshCcw, { size: 15 }),
            " Replacement letter"
          ] }),
          /* @__PURE__ */ jsxs(Btn, { onClick: () => fileInputRef.current?.click(), children: [
            /* @__PURE__ */ jsx(Upload, { size: 15 }),
            " Import from Excel"
          ] }),
          /* @__PURE__ */ jsx("input", { ref: fileInputRef, type: "file", accept: ".xlsx,.xls,.csv", className: "hidden", onChange: handleImportFile }),
          /* @__PURE__ */ jsxs(Btn, { onClick: () => {
            setEditing(null);
            setShowForm(true);
          }, children: [
            /* @__PURE__ */ jsx(Plus, { size: 15 }),
            " Add manually"
          ] })
        ]
      }
    ),
    /* @__PURE__ */ jsxs("p", { className: "mb-3 text-xs text-slate-400", children: [
      "Recognized columns: ",
      /* @__PURE__ */ jsx("span", { className: "font-medium text-slate-500", children: "IMEI, App Installed, Status, Hospital Name, Handed Over To Person" }),
      " (column names are matched flexibly, so slight variations are fine). Existing devices are matched and updated by IMEI; new IMEIs create new device records. Any extra columns in your file are kept too and shown under each device's custody history."
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "mb-4 flex gap-1 rounded-md bg-slate-100 p-1 w-fit", children: [
      /* @__PURE__ */ jsx("button", { onClick: () => setView("devices"), className: cx("rounded px-3 py-1.5 text-sm font-medium", view === "devices" ? "bg-white shadow-sm text-slate-900" : "text-slate-500"), children: "Devices" }),
      /* @__PURE__ */ jsxs("button", { onClick: () => setView("letters"), className: cx("rounded px-3 py-1.5 text-sm font-medium", view === "letters" ? "bg-white shadow-sm text-slate-900" : "text-slate-500"), children: [
        "Letters & custody",
        letters.length > 0 && /* @__PURE__ */ jsx("span", { className: "ml-1.5 rounded-full bg-slate-200 px-1.5 text-[11px] text-slate-600", children: letters.length })
      ] }),
      /* @__PURE__ */ jsx("button", { onClick: () => setView("log"), className: cx("rounded px-3 py-1.5 text-sm font-medium", view === "log" ? "bg-white shadow-sm text-slate-900" : "text-slate-500"), children: "Handover / takeover log" })
    ] }),
    notice && /* @__PURE__ */ jsxs("div", { className: cx("mb-4 flex items-start justify-between gap-2 rounded-md border px-3 py-2.5 text-sm", notice.tone === "warn" ? "border-amber-200 bg-amber-50 text-amber-800" : "border-emerald-200 bg-emerald-50 text-emerald-800"), children: [
      /* @__PURE__ */ jsx("p", { className: "font-medium", children: notice.text }),
      /* @__PURE__ */ jsx("button", { type: "button", onClick: () => setNotice(null), className: "shrink-0 opacity-60 hover:opacity-100", children: /* @__PURE__ */ jsx(X, { size: 14 }) })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "mb-4 rounded-lg border border-slate-200 bg-white p-3", children: [
      /* @__PURE__ */ jsxs("div", { className: "relative", children: [
        /* @__PURE__ */ jsx(Search, { size: 16, className: "absolute left-3 top-3 text-slate-400" }),
        /* @__PURE__ */ jsx(
          TextInput,
          {
            value: search,
            onChange: (e) => setSearch(e.target.value),
            placeholder: view === "letters" ? "Search letters: ref no., hospital, person, IMEI / serial..." : "Search last 3-4 digits of IMEI, hospital, staff, tag, comment...",
            className: "py-2.5 pl-9 pr-9"
          }
        ),
        search && /* @__PURE__ */ jsx("button", { type: "button", onClick: () => setSearch(""), title: "Clear search", className: "absolute right-2.5 top-2.5 rounded p-0.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700", children: /* @__PURE__ */ jsx(X, { size: 16 }) })
      ] }),
      /* @__PURE__ */ jsx("p", { className: "mt-1 text-[11px] text-slate-400", children: isDigitQuery(search) && filtered.length > 0 && filtered.every((x) => endsWithDigits(x, search)) ? `Showing devices whose IMEI ends with ${search.trim()}` : 'Tip: type the last 3-4 digits of the IMEI (e.g. 4821). Multiple words narrow results, e.g. "faulty 4821".' }),
      view === "devices" && /* @__PURE__ */ jsxs(Fragment2, { children: [
        /* @__PURE__ */ jsx("div", { className: "mt-2.5 flex flex-wrap gap-1.5", children: [["", "All", data.tablets.length], ...TABLET_STATUSES.filter((st) => statusCounts[st]).map((st) => [st, st, statusCounts[st]])].map(([val, label, count]) => /* @__PURE__ */ jsxs(
          "button",
          {
            type: "button",
            onClick: () => setStatusFilter(val && statusFilter === val ? "" : val),
            className: cx("rounded-full border px-2.5 py-1 text-xs font-medium transition-colors", statusFilter === val ? "border-slate-900 bg-slate-900 text-white" : "border-slate-200 text-slate-600 hover:bg-slate-50"),
            children: [
              label,
              " ",
              /* @__PURE__ */ jsx("span", { className: statusFilter === val ? "text-slate-300" : "text-slate-400", children: count })
            ]
          },
          val || "all"
        )) }),
        /* @__PURE__ */ jsxs("div", { className: "mt-2.5 grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-4", children: [
          /* @__PURE__ */ jsxs(Select, { value: locationFilter, onChange: (e) => setLocationFilter(e.target.value), children: [
            /* @__PURE__ */ jsx("option", { value: "", children: "All locations" }),
            locationOptions.map((l) => /* @__PURE__ */ jsxs("option", { value: l.id, children: [
              l.name,
              " (",
              l.count,
              ")"
            ] }, l.id))
          ] }),
          /* @__PURE__ */ jsxs(Select, { value: tagFilter, onChange: (e) => setTagFilter(e.target.value), children: [
            /* @__PURE__ */ jsx("option", { value: "", children: "All tags" }),
            usedTags.map((tg) => /* @__PURE__ */ jsx("option", { value: tg, children: tg.startsWith("@") ? tg : `#${tg}` }, tg))
          ] }),
          /* @__PURE__ */ jsxs(Select, { value: nadraFilter, onChange: (e) => setNadraFilter(e.target.value), children: [
            /* @__PURE__ */ jsx("option", { value: "", children: "NADRA app: any" }),
            /* @__PURE__ */ jsx("option", { value: "yes", children: "NADRA app installed" }),
            /* @__PURE__ */ jsx("option", { value: "no", children: "NADRA app not installed" })
          ] }),
          /* @__PURE__ */ jsxs(Select, { value: sortBy, onChange: (e) => setSortBy(e.target.value), children: [
            /* @__PURE__ */ jsx("option", { value: "newest", children: "Sort: Newest added first" }),
            /* @__PURE__ */ jsx("option", { value: "updated", children: "Sort: Recently updated" }),
            /* @__PURE__ */ jsx("option", { value: "oldest", children: "Sort: Oldest first" }),
            /* @__PURE__ */ jsx("option", { value: "serial", children: "Sort: IMEI / serial" })
          ] })
        ] })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "mt-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500", children: [
        /* @__PURE__ */ jsx("span", { children: view === "devices" ? `Showing ${filtered.length} of ${data.tablets.length} device${data.tablets.length === 1 ? "" : "s"}` : view === "letters" ? `${letters.length} letter${letters.length === 1 ? "" : "s"} on record` : `Showing ${filteredLog.length} of ${allLogEntries.length} event${allLogEntries.length === 1 ? "" : "s"}` }),
        hasActiveFilters && /* @__PURE__ */ jsx("button", { type: "button", onClick: resetFilters, className: "font-medium text-slate-700 underline hover:text-slate-900", children: "Clear search & filters" })
      ] })
    ] }),
    importSummary && /* @__PURE__ */ jsxs("div", { className: "mb-4 rounded-md border border-blue-200 bg-blue-50 p-3 text-sm text-blue-800", children: [
      /* @__PURE__ */ jsxs("div", { className: "flex items-start justify-between gap-2", children: [
        /* @__PURE__ */ jsxs("p", { className: "font-medium", children: [
          "Import complete: ",
          importSummary.created,
          " device",
          importSummary.created === 1 ? "" : "s",
          " created, ",
          importSummary.updated,
          " updated."
        ] }),
        /* @__PURE__ */ jsx("button", { onClick: () => setImportSummary(null), className: "shrink-0 text-blue-400 hover:text-blue-700", children: /* @__PURE__ */ jsx(X, { size: 14 }) })
      ] }),
      importSummary.warnings.length > 0 && /* @__PURE__ */ jsx("ul", { className: "mt-1.5 list-disc pl-5 text-xs text-amber-700", children: importSummary.warnings.map((w, i) => /* @__PURE__ */ jsx("li", { children: w }, i)) })
    ] }),
    view === "devices" && selectedForHandover.size > 0 && (() => {
      const selectedCount = selectedForHandover.size;
      const inStockSelected = data.tablets.filter((t) => selectedForHandover.has(t.id) && t.status === "In Stock").length;
      return /* @__PURE__ */ jsxs("div", { className: "mb-4 flex flex-wrap items-center justify-between gap-2 rounded-md border border-slate-900 bg-slate-50 px-3 py-2.5", children: [
        /* @__PURE__ */ jsxs("p", { className: "text-sm font-medium text-slate-800", children: [
          selectedCount,
          " device",
          selectedCount === 1 ? "" : "s",
          " selected",
          inStockSelected !== selectedCount && /* @__PURE__ */ jsxs("span", { className: "font-normal text-slate-500", children: [
            " (",
            inStockSelected,
            " in stock - only those can be handed over)"
          ] })
        ] }),
        /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap gap-2", children: [
          /* @__PURE__ */ jsx(Btn, { className: "py-1.5 px-2.5 text-xs", onClick: () => {
            const inStockIds = filtered.filter((t) => t.status === "In Stock").map((t) => t.id);
            setSelectedForHandover(new Set(inStockIds));
          }, children: "Select all in stock" }),
          /* @__PURE__ */ jsx(Btn, { className: "py-1.5 px-2.5 text-xs", onClick: () => setSelectedForHandover(new Set(filtered.map((t) => t.id))), children: "Select all shown" }),
          /* @__PURE__ */ jsx(Btn, { className: "py-1.5 px-2.5 text-xs", onClick: () => setSelectedForHandover(/* @__PURE__ */ new Set()), children: "Clear selection" }),
          /* @__PURE__ */ jsxs(Btn, { className: "py-1.5 px-2.5 text-xs", onClick: () => setShowImeiModal(true), children: [
            /* @__PURE__ */ jsx(Pencil, { size: 13 }),
            " Update IMEI"
          ] }),
          /* @__PURE__ */ jsxs(Btn, { variant: "primary", className: "py-1.5 px-2.5 text-xs", disabled: inStockSelected === 0, title: inStockSelected === 0 ? "Select at least one In Stock device" : void 0, onClick: () => setShowLetterModal(true), children: [
            /* @__PURE__ */ jsx(FileText, { size: 13 }),
            " Generate handover letter"
          ] })
        ] })
      ] });
    })(),
    view === "letters" ? /* @__PURE__ */ jsx(
      LettersView,
      {
        data,
        letters,
        search,
        mode: lettersMode,
        setMode: setLettersMode,
        candidates: reconstructCandidates,
        onBackfill: addReconstructedLetters,
        onViewLetter: setViewLetter,
        onAskDeleteLetter: setConfirmDeleteLetter
      }
    ) : view === "devices" ? data.tablets.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: TabletIcon, title: "No devices registered", subtitle: "Use 'Takeover device' to record a device received from DHO office or another source." }) : filtered.length === 0 ? /* @__PURE__ */ jsxs("div", { className: "rounded-lg border border-slate-200 bg-white pb-6", children: [
      /* @__PURE__ */ jsx(EmptyState, { icon: Search, title: "No devices match your search or filters", subtitle: "Try fewer words, or clear the filters." }),
      /* @__PURE__ */ jsx("div", { className: "text-center", children: /* @__PURE__ */ jsx(Btn, { onClick: resetFilters, children: "Clear search & filters" }) })
    ] }) : /* @__PURE__ */ jsxs(Fragment2, { children: [
      /* @__PURE__ */ jsx("div", { className: "hidden md:block overflow-x-auto rounded-lg border border-slate-200 bg-white", children: /* @__PURE__ */ jsxs("table", { className: "w-full min-w-[720px] text-sm", children: [
        /* @__PURE__ */ jsx("thead", { className: "bg-slate-50 text-left text-xs uppercase text-slate-400", children: /* @__PURE__ */ jsxs("tr", { children: [
          /* @__PURE__ */ jsx("th", { className: "w-6 py-2.5 pl-4" }),
          /* @__PURE__ */ jsx("th", { className: "w-6" }),
          /* @__PURE__ */ jsx("th", { children: "Serial number" }),
          /* @__PURE__ */ jsx("th", { children: "Status" }),
          /* @__PURE__ */ jsx("th", { children: "Current location" }),
          /* @__PURE__ */ jsx("th", { children: "Assigned staff" }),
          /* @__PURE__ */ jsx("th", { children: "NADRA app" }),
          /* @__PURE__ */ jsx("th", { children: "Battery" }),
          /* @__PURE__ */ jsx("th", { className: "text-right pr-4", children: "Actions" })
        ] }) }),
        /* @__PURE__ */ jsx("tbody", { children: filtered.map((t) => {
          const isOpen = expanded === t.id;
          const eligibleForHandover = t.status === "In Stock";
          return /* @__PURE__ */ jsxs(Fragment, { children: [
            /* @__PURE__ */ jsxs("tr", { className: cx("border-t border-slate-100 hover:bg-slate-50 transition-colors", flashId === t.id && "bg-emerald-50"), children: [
              /* @__PURE__ */ jsx("td", { className: "pl-4", children: /* @__PURE__ */ jsx(
                "input",
                {
                  type: "checkbox",
                  checked: selectedForHandover.has(t.id),
                  onChange: () => toggleSelectForHandover(t.id),
                  title: eligibleForHandover ? "Select (handover / IMEI update)" : "Select (IMEI update only - not In Stock)"
                }
              ) }),
              /* @__PURE__ */ jsx("td", { children: /* @__PURE__ */ jsx("button", { onClick: () => setExpanded(isOpen ? null : t.id), className: "text-slate-400 hover:text-slate-700", children: /* @__PURE__ */ jsx(ChevronDown, { size: 15, className: cx("transition-transform", isOpen && "rotate-180") }) }) }),
              /* @__PURE__ */ jsxs("td", { className: "py-2.5 pr-2 font-medium text-slate-700", children: [
                /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap items-center gap-1.5", children: [
                  /* @__PURE__ */ jsx("span", { className: "font-mono", children: /* @__PURE__ */ jsx(SerialText, { value: t.serialNumber, query: search }) }),
                  isRecent(t.createdAt) && /* @__PURE__ */ jsx("span", { className: "rounded bg-emerald-100 px-1.5 py-0.5 text-[10px] font-semibold uppercase text-emerald-700", children: "New" })
                ] }),
                /* @__PURE__ */ jsx("p", { className: "text-xs font-normal text-slate-400", children: /* @__PURE__ */ jsx(Highlight, { text: t.model, query: search }) }),
                t.createdAt && /* @__PURE__ */ jsxs("p", { className: "text-[11px] font-normal text-slate-400", children: [
                  "Added ",
                  fmtDateTime(t.createdAt)
                ] }),
                ((t.tags || []).length > 0 || (t.comments || []).length > 0) && /* @__PURE__ */ jsxs("div", { className: "mt-1 flex flex-wrap items-center gap-1", children: [
                  (t.tags || []).slice(0, 3).map((tg) => /* @__PURE__ */ jsx("button", { type: "button", onClick: () => setTagFilter(tg), title: "Show all devices with this tag", className: "rounded-full bg-blue-50 px-1.5 py-0.5 text-[11px] font-medium text-blue-700 hover:bg-blue-100", children: tg.startsWith("@") ? tg : `#${tg}` }, tg)),
                  (t.tags || []).length > 3 && /* @__PURE__ */ jsxs("span", { className: "text-[11px] font-normal text-slate-400", children: [
                    "+",
                    (t.tags || []).length - 3
                  ] }),
                  (t.comments || []).length > 0 && /* @__PURE__ */ jsxs("button", { type: "button", onClick: () => setExpanded(t.id), title: "Open comments", className: "inline-flex items-center gap-0.5 text-[11px] font-normal text-slate-500 hover:text-slate-800", children: [
                    /* @__PURE__ */ jsx(MessageSquare, { size: 11 }),
                    " ",
                    (t.comments || []).length
                  ] })
                ] })
              ] }),
              /* @__PURE__ */ jsx("td", { children: /* @__PURE__ */ jsx(Badge, { tone: t.status === "Assigned" ? "blue" : t.status === "In Stock" ? "green" : t.status === "Damaged" || t.status === "Lost" ? "red" : "amber", children: t.status }) }),
              /* @__PURE__ */ jsx("td", { className: "text-slate-600", children: t.currentHospitalId ? hospitalName(t.currentHospitalId) : "-" }),
              /* @__PURE__ */ jsx("td", { className: "text-slate-600", children: staffLabel(t) }),
              /* @__PURE__ */ jsx("td", { children: t.nadraInstalled ? /* @__PURE__ */ jsx(Badge, { tone: "green", children: "Installed" }) : /* @__PURE__ */ jsx(Badge, { children: "Not installed" }) }),
              /* @__PURE__ */ jsx("td", { className: "text-slate-600", children: t.batteryHealth ? `${t.batteryHealth}%` : "-" }),
              /* @__PURE__ */ jsx("td", { className: "pr-4", children: /* @__PURE__ */ jsxs("div", { className: "flex justify-end gap-1", children: [
                t.status === "Assigned" ? /* @__PURE__ */ jsxs(Btn, { className: "py-1 px-2 text-xs", onClick: () => setTakeoverHospitalTablet(t), children: [
                  /* @__PURE__ */ jsx(ClipboardCheck, { size: 13 }),
                  " Takeover"
                ] }) : /* @__PURE__ */ jsxs(Btn, { className: "py-1 px-2 text-xs", onClick: () => setHandoverTablet(t), children: [
                  /* @__PURE__ */ jsx(Send, { size: 13 }),
                  " Handover"
                ] }),
                /* @__PURE__ */ jsx("button", { className: "rounded p-1.5 text-slate-400 hover:bg-slate-200 hover:text-slate-700", onClick: () => {
                  setEditing(t);
                  setShowForm(true);
                }, children: /* @__PURE__ */ jsx(Pencil, { size: 14 }) }),
                /* @__PURE__ */ jsx("button", { title: "Delete device", className: "rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600", onClick: () => setConfirmDeleteId(t.id), children: /* @__PURE__ */ jsx(Trash2, { size: 14 }) })
              ] }) })
            ] }),
            isOpen && /* @__PURE__ */ jsx("tr", { className: "bg-slate-50/70 border-t border-slate-100", children: /* @__PURE__ */ jsx("td", { colSpan: 9, className: "px-4 py-3", children: renderExpanded(t) }) })
          ] }, t.id);
        }) })
      ] }) }),
      /* @__PURE__ */ jsx("div", { className: "flex flex-col gap-3 md:hidden", children: filtered.map((t) => {
        const isOpen = expanded === t.id;
        return /* @__PURE__ */ jsxs("div", { className: cx("rounded-lg border p-3 transition-colors", flashId === t.id ? "border-emerald-300 bg-emerald-50" : "border-slate-200 bg-white"), children: [
          /* @__PURE__ */ jsxs("div", { className: "flex items-start justify-between gap-2", children: [
            /* @__PURE__ */ jsxs("div", { className: "min-w-0", children: [
              /* @__PURE__ */ jsx("p", { className: "break-all font-mono text-base text-slate-800", children: /* @__PURE__ */ jsx(SerialText, { value: t.serialNumber, query: search }) }),
              /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: t.model }),
              t.createdAt && /* @__PURE__ */ jsxs("p", { className: "text-[11px] text-slate-400", children: [
                "Added ",
                fmtDateTime(t.createdAt)
              ] })
            ] }),
            /* @__PURE__ */ jsxs("div", { className: "flex shrink-0 flex-col items-end gap-1", children: [
              /* @__PURE__ */ jsx(Badge, { tone: statusTone(t.status), children: t.status }),
              isRecent(t.createdAt) && /* @__PURE__ */ jsx("span", { className: "rounded bg-emerald-100 px-1.5 py-0.5 text-[10px] font-semibold uppercase text-emerald-700", children: "New" })
            ] })
          ] }),
          /* @__PURE__ */ jsxs("dl", { className: "mt-2 grid grid-cols-[auto_1fr] gap-x-3 gap-y-0.5 text-xs", children: [
            /* @__PURE__ */ jsx("dt", { className: "text-slate-400", children: "Location" }),
            /* @__PURE__ */ jsx("dd", { className: "text-slate-700", children: t.currentHospitalId ? hospitalName(t.currentHospitalId) : "-" }),
            /* @__PURE__ */ jsx("dt", { className: "text-slate-400", children: "Staff" }),
            /* @__PURE__ */ jsx("dd", { className: "text-slate-700", children: staffLabel(t) }),
            /* @__PURE__ */ jsx("dt", { className: "text-slate-400", children: "NADRA app" }),
            /* @__PURE__ */ jsx("dd", { className: "text-slate-700", children: t.nadraInstalled ? "Installed" : "Not installed" }),
            /* @__PURE__ */ jsx("dt", { className: "text-slate-400", children: "Battery" }),
            /* @__PURE__ */ jsx("dd", { className: "text-slate-700", children: t.batteryHealth ? `${t.batteryHealth}%` : "-" })
          ] }),
          ((t.tags || []).length > 0 || (t.comments || []).length > 0) && /* @__PURE__ */ jsxs("div", { className: "mt-2 flex flex-wrap items-center gap-1", children: [
            (t.tags || []).map((tg) => /* @__PURE__ */ jsx("button", { type: "button", onClick: () => setTagFilter(tg), className: "rounded-full bg-blue-50 px-2 py-0.5 text-[11px] font-medium text-blue-700", children: tg.startsWith("@") ? tg : `#${tg}` }, tg)),
            (t.comments || []).length > 0 && /* @__PURE__ */ jsxs("span", { className: "inline-flex items-center gap-0.5 text-[11px] text-slate-500", children: [
              /* @__PURE__ */ jsx(MessageSquare, { size: 11 }),
              " ",
              (t.comments || []).length
            ] })
          ] }),
          /* @__PURE__ */ jsxs("div", { className: "mt-3 flex flex-wrap items-center gap-2", children: [
            t.status === "In Stock" && /* @__PURE__ */ jsxs("label", { className: "flex items-center gap-1.5 rounded-md border border-slate-200 px-2 py-1.5 text-xs text-slate-600", children: [
              /* @__PURE__ */ jsx("input", { type: "checkbox", className: "h-4 w-4", checked: selectedForHandover.has(t.id), onChange: () => toggleSelectForHandover(t.id) }),
              " Select"
            ] }),
            t.status === "Assigned" ? /* @__PURE__ */ jsxs(Btn, { className: "py-2 px-3 text-xs", onClick: () => setTakeoverHospitalTablet(t), children: [
              /* @__PURE__ */ jsx(ClipboardCheck, { size: 14 }),
              " Takeover"
            ] }) : /* @__PURE__ */ jsxs(Btn, { className: "py-2 px-3 text-xs", onClick: () => setHandoverTablet(t), children: [
              /* @__PURE__ */ jsx(Send, { size: 14 }),
              " Handover"
            ] }),
            /* @__PURE__ */ jsxs(Btn, { className: "py-2 px-3 text-xs", onClick: () => setExpanded(isOpen ? null : t.id), children: [
              /* @__PURE__ */ jsx(MessageSquare, { size: 14 }),
              " ",
              isOpen ? "Hide" : "Details"
            ] }),
            /* @__PURE__ */ jsx("button", { className: "rounded p-2 text-slate-400 hover:bg-slate-200", "aria-label": "Edit", onClick: () => {
              setEditing(t);
              setShowForm(true);
            }, children: /* @__PURE__ */ jsx(Pencil, { size: 16 }) }),
            /* @__PURE__ */ jsx("button", { className: "rounded p-2 text-slate-400 hover:bg-red-100 hover:text-red-600", "aria-label": "Delete", onClick: () => setConfirmDeleteId(t.id), children: /* @__PURE__ */ jsx(Trash2, { size: 16 }) })
          ] }),
          isOpen && /* @__PURE__ */ jsx("div", { className: "mt-3 border-t border-slate-200 pt-3", children: renderExpanded(t) })
        ] }, t.id);
      }) })
    ] }) : filteredLog.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: History, title: allLogEntries.length > 0 ? "No events match your search" : "No handover / takeover events yet", subtitle: allLogEntries.length > 0 ? "Try fewer words or clear the search." : "Events appear here as devices are taken over, handed over, or returned." }) : /* @__PURE__ */ jsx("div", { className: "overflow-x-auto rounded-lg border border-slate-200 bg-white", children: /* @__PURE__ */ jsxs("table", { className: "w-full min-w-[720px] text-sm", children: [
      /* @__PURE__ */ jsx("thead", { className: "bg-slate-50 text-left text-xs uppercase text-slate-400", children: /* @__PURE__ */ jsxs("tr", { children: [
        /* @__PURE__ */ jsx("th", { className: "py-2.5 pl-4", children: "Date" }),
        /* @__PURE__ */ jsx("th", { children: "Device" }),
        /* @__PURE__ */ jsx("th", { children: "Event" }),
        /* @__PURE__ */ jsx("th", { className: "pr-4", children: "Details" })
      ] }) }),
      /* @__PURE__ */ jsx("tbody", { children: filteredLog.map((e, i) => {
        const meta = custodyMeta(e.type);
        const Icon = meta.icon;
        return /* @__PURE__ */ jsxs("tr", { className: "border-t border-slate-100", children: [
          /* @__PURE__ */ jsxs("td", { className: "py-2.5 pl-4 text-slate-500 whitespace-nowrap", children: [
            fmtDate(e.date),
            e.ts && /* @__PURE__ */ jsx("p", { className: "text-[11px] text-slate-400", children: fmtTime(e.ts) })
          ] }),
          /* @__PURE__ */ jsx("td", { className: "font-medium text-slate-700 whitespace-nowrap", children: /* @__PURE__ */ jsx(Highlight, { text: e.tablet.serialNumber, query: search }) }),
          /* @__PURE__ */ jsx("td", { children: /* @__PURE__ */ jsxs("span", { className: "inline-flex items-center gap-1.5 text-xs font-medium whitespace-nowrap", style: { color: meta.color }, children: [
            /* @__PURE__ */ jsx(Icon, { size: 14 }),
            " ",
            meta.label
          ] }) }),
          /* @__PURE__ */ jsx("td", { className: "pr-4 text-slate-500", children: e.detail })
        ] }, i);
      }) })
    ] }) }),
    showForm && /* @__PURE__ */ jsx(TabletFormModal, { tablet: editing, tablets: data.tablets, hospitals: data.hospitals, staff: data.staff, onSave: save, onClose: () => {
      setShowForm(false);
      setEditing(null);
    } }),
    takeoverSourceTablet && /* @__PURE__ */ jsx(
      TakeoverSourceModal,
      {
        hospitals: data.hospitals,
        sources: data.sources,
        existingTablets: data.tablets,
        onSave: takeoverFromSource,
        onClose: () => setTakeoverSourceTablet(null)
      }
    ),
    handoverTablet && /* @__PURE__ */ jsx(HandoverModal, { tablet: handoverTablet, hospitals: data.hospitals, staff: data.staff, onSave: handover, onClose: () => setHandoverTablet(null) }),
    takeoverHospitalTablet && /* @__PURE__ */ jsx(TakeoverHospitalModal, { tablet: takeoverHospitalTablet, onSave: takeoverFromHospital, onClose: () => setTakeoverHospitalTablet(null) }),
    showImeiModal && /* @__PURE__ */ jsx(BulkImeiModal, { tablets: data.tablets, selectedIds: selectedForHandover, onApply: applyImeiChanges, onClose: () => setShowImeiModal(false) }),
    showLetterModal && /* @__PURE__ */ jsx(
      HandoverLetterModal,
      {
        tablets: data.tablets,
        hospitals: data.hospitals,
        staff: data.staff,
        handoverOfficers: data.handoverOfficers,
        items: data.items,
        stockLevels: data.stockLevels,
        barcodeRolls: data.barcodeRolls,
        initialDeviceIds: Array.from(selectedForHandover),
        onConfirm: (letter) => {
          handoverViaLetter(letter);
          setSelectedForHandover(/* @__PURE__ */ new Set());
        },
        onClose: () => setShowLetterModal(false)
      }
    ),
    showReplacementModal && /* @__PURE__ */ jsx(
      ReplacementLetterModal,
      {
        tablets: data.tablets,
        hospitals: data.hospitals,
        staff: data.staff,
        handoverOfficers: data.handoverOfficers,
        onConfirm: replaceViaLetter,
        onClose: () => setShowReplacementModal(false)
      }
    ),
    viewLetter && /* @__PURE__ */ jsx(LetterViewerModal, { record: viewLetter, onClose: () => setViewLetter(null) }),
    confirmDeleteLetter && /* @__PURE__ */ jsx(
      ConfirmDialog,
      {
        title: "Remove letter from register",
        message: "Remove this letter from the register? Only the record is removed - device assignments and stock stay exactly as they are.",
        confirmLabel: "Remove",
        onCancel: () => setConfirmDeleteLetter(null),
        onConfirm: () => {
          deleteLetter(confirmDeleteLetter);
          setConfirmDeleteLetter(null);
        }
      }
    ),
    confirmDeleteComment && /* @__PURE__ */ jsx(
      ConfirmDialog,
      {
        title: "Delete comment",
        message: "Delete this comment? This cannot be undone.",
        onCancel: () => setConfirmDeleteComment(null),
        onConfirm: () => {
          deleteCommentFromDevice(confirmDeleteComment.tabletId, confirmDeleteComment.commentId);
          setConfirmDeleteComment(null);
        }
      }
    ),
    confirmDeleteId && /* @__PURE__ */ jsx(
      ConfirmDialog,
      {
        message: "Delete this device record? Its custody history will also be removed. This cannot be undone.",
        onCancel: () => setConfirmDeleteId(null),
        onConfirm: () => {
          remove(confirmDeleteId);
          setConfirmDeleteId(null);
        }
      }
    )
  ] });
}
var summarizeLetterItems = (items = []) => {
  const tablets = items.filter((i) => i.kind === "tablet").length;
  const rolls = items.filter((i) => i.kind === "barcode").length;
  const boxes = items.filter((i) => i.kind === "kit").reduce((n, i) => n + (Number(i.boxes) || 0), 0);
  const swaps = items.filter((i) => i.kind === "replacement").length;
  const parts = [];
  if (tablets) parts.push(`${tablets} tablet${tablets === 1 ? "" : "s"}`);
  if (rolls) parts.push(`${rolls} barcode roll${rolls === 1 ? "" : "s"}`);
  if (boxes) parts.push(`${boxes} RDT box${boxes === 1 ? "" : "es"}`);
  if (swaps) parts.push(`${swaps} replacement${swaps === 1 ? "" : "s"}`);
  return parts.join(", ") || "-";
};
var letterSortKey = (l) => String(l.createdAt || l.letterDate || "");
function recordToLetterHTML(rec) {
  const common = {
    refNo: rec.refNo,
    letterDate: rec.letterDate,
    hospitalName: rec.hospitalName,
    hospitalLocation: rec.hospitalLocation,
    handingOverName: rec.handingOverName,
    handingOverDesignation: rec.handingOverDesignation,
    takenOverName: rec.takenOverName,
    takenOverDesignation: rec.takenOverDesignation,
    takenOverContact: rec.takenOverContact
  };
  const items = rec.items || [];
  if (rec.type === "REPLACEMENT") {
    const tablets = [];
    const rows = items.map((i, n) => {
      tablets.push({ id: `old${n}`, serialNumber: i.oldSerial }, { id: `new${n}`, serialNumber: i.newSerial });
      return { oldTabletId: `old${n}`, newTabletId: `new${n}`, reason: i.reason, counter: i.counter, date: i.date, status: i.status };
    });
    return buildReplacementLetterHTML({ ...common, rows, tablets });
  }
  const tabletItems = items.filter((i) => i.kind === "tablet");
  const kitItems = items.filter((i) => i.kind === "kit");
  return buildLetterHTML({
    ...common,
    focalPerson: rec.focalPerson,
    tablets: tabletItems.map((i, n) => ({ id: `t${n}`, serialNumber: i.serial })),
    rows: tabletItems.map((i, n) => ({ tabletId: `t${n}`, counter: i.counter, date: i.date, status: i.status })),
    barcodeRows: items.filter((i) => i.kind === "barcode").map((i) => ({ serialNumber: i.serial, counter: i.counter, date: i.date, status: i.status })),
    items: kitItems.map((i, n) => ({ id: `k${n}`, name: i.itemName })),
    kitRows: kitItems.map((i, n) => ({ itemId: `k${n}`, boxes: i.boxes, counter: i.counter, date: i.date, status: i.status }))
  });
}
function reconstructLettersFromHistory(data) {
  const existingKeys = new Set([...data.letters || [], ...(data.dismissedLetterKeys || []).map((k) => ({ sourceKey: k }))].map((l) => l.sourceKey).filter(Boolean));
  const hospitals = [...data.hospitals || []].sort((a, b) => b.name.length - a.name.length);
  const splitHospital = (rest) => {
    const h = hospitals.find((x) => rest.startsWith(`${x.name} / `));
    if (h) return { hospital: h, name: h.name, tail: rest.slice(h.name.length + 3) };
    const i = rest.indexOf(" / ");
    if (i < 0) return null;
    const name = rest.slice(0, i);
    return { hospital: hospitals.find((x) => x.name === name) || null, name, tail: rest.slice(i + 3) };
  };
  const minuteKey = (h) => h.ts ? String(h.ts).slice(0, 16) : String(h.date || "");
  const groups = /* @__PURE__ */ new Map();
  const getGroup = (key, init) => {
    if (!groups.has(key)) groups.set(key, { ...init, items: [] });
    return groups.get(key);
  };
  const dash = (v) => v === "-" ? "" : v;
  const HAND_RE = /^(.+?)(?: \(([^)]*)\))? by (.+?)(?: \(([^)]*)\))?\. Counter: (.*?)\. Status: (.*?)\.(?: Ref: (.*?)\.)?$/;
  const scan = (list, kind, description) => (list || []).forEach((dev) => (dev.history || []).forEach((h) => {
    if (h.type !== "HANDOVER" || h.letterId || !h.detail || !h.detail.startsWith("Handed over to ")) return;
    const sp = splitHospital(h.detail.slice("Handed over to ".length));
    if (!sp) return;
    const m = HAND_RE.exec(sp.tail);
    if (!m) return;
    const [, person, personDes, officer, officerDes, counter, status, ref] = m;
    const g = getGroup(["H", sp.name, person, officer, ref || "", minuteKey(h)].join("|"), {
      type: "HANDOVER",
      refNo: ref || "",
      hospital: sp.hospital,
      hospitalName: sp.name,
      takenOverName: person,
      takenOverDesignation: personDes || "",
      handingOverName: officer,
      handingOverDesignation: officerDes || "",
      ts: h.ts || null
    });
    g.items.push({ kind, tabletId: dev.id, serial: dev.serialNumber, description, counter: dash(counter), date: h.date, status: dash(status) });
  }));
  scan(data.tablets, "tablet", "IVAS Tablet");
  scan(data.barcodeRolls, "barcode", "Barcode Roll");
  (data.transactions || []).forEach((tx) => {
    if (tx.type !== "TRANSFER" || tx.letterId || !tx.remarks) return;
    const m = /^Handed over via handover letter(?: \(Ref: (.*?)\))? to (.+)\.$/.exec(tx.remarks);
    if (!m) return;
    const [, ref, person] = m;
    const hosp = (data.hospitals || []).find((h) => h.id === tx.toHospitalId);
    const hospName = hosp ? hosp.name : "";
    const cands = [...groups.values()].filter((g2) => g2.type === "HANDOVER" && g2.hospitalName === hospName && g2.takenOverName === person && (g2.refNo || "") === (ref || ""));
    let g = cands.find((c) => c.items.some((i) => i.date === tx.date)) || (cands.length === 1 ? cands[0] : null);
    if (!g) {
      g = getGroup(["K", hospName, person, ref || "", tx.date].join("|"), {
        type: "HANDOVER",
        refNo: ref || "",
        hospital: hosp || null,
        hospitalName: hospName,
        takenOverName: person,
        takenOverDesignation: "",
        handingOverName: "-",
        handingOverDesignation: "",
        ts: null
      });
    }
    g.items.push({ kind: "kit", itemId: tx.itemId, itemName: tx.itemName, boxes: tx.qty, description: `${tx.itemName} (Box)`, counter: "", date: tx.date, status: "" });
  });
  (data.tablets || []).forEach((t) => (t.history || []).forEach((h) => {
    if (h.type !== "REPLACED_IN" || h.letterId || !h.detail || !h.detail.startsWith("Issued to ")) return;
    const sp = splitHospital(h.detail.slice("Issued to ".length));
    if (!sp) return;
    const m = /^(.+?) replacing old device IMEI (.+?)\. Reason: (.*?)\. Counter: (.*?)\.(?: Ref: (.*?)\.)?$/.exec(sp.tail);
    if (!m) return;
    const [, person, oldSerial, reason, counter, ref] = m;
    const oldDev = (data.tablets || []).find((x) => x.serialNumber === oldSerial);
    const outEntry = oldDev && (oldDev.history || []).find((e) => e.type === "REPLACED_OUT" && e.detail && e.detail.includes(`new device IMEI ${t.serialNumber} at `));
    const om = outEntry ? /Processed by (.+?)\.(?: Ref: .*)?$/.exec(outEntry.detail) : null;
    const g = getGroup(["R", sp.name, person, ref || "", minuteKey(h)].join("|"), {
      type: "REPLACEMENT",
      refNo: ref || "",
      hospital: sp.hospital,
      hospitalName: sp.name,
      takenOverName: person,
      takenOverDesignation: "",
      handingOverName: om ? om[1] : "-",
      handingOverDesignation: "",
      ts: h.ts || null
    });
    g.items.push({ kind: "replacement", oldTabletId: oldDev ? oldDev.id : null, oldSerial, newTabletId: t.id, newSerial: t.serialNumber, reason: dash(reason), counter: dash(counter), date: h.date, status: "", oldStatus: "" });
  }));
  const out = [];
  groups.forEach((g, key) => {
    if (existingKeys.has(key)) return;
    const dates = g.items.map((i) => i.date).filter(Boolean).sort();
    const staffMatch = (data.staff || []).find((x) => x.name === g.takenOverName && g.hospital && x.hospitalId === g.hospital.id);
    out.push({
      id: uid("ltr"),
      type: g.type,
      refNo: g.refNo,
      letterDate: dates[0] || todayISO(),
      createdAt: g.ts || null,
      hospitalId: g.hospital ? g.hospital.id : null,
      hospitalName: g.hospitalName,
      hospitalLocation: g.hospital ? g.hospital.location || "" : "",
      handingOverName: g.handingOverName,
      handingOverDesignation: g.handingOverDesignation,
      takenOverStaffId: staffMatch ? staffMatch.id : null,
      takenOverName: g.takenOverName,
      takenOverDesignation: g.takenOverDesignation,
      takenOverContact: "",
      focalPerson: "",
      items: g.items,
      reconstructed: true,
      sourceKey: key
    });
  });
  return out;
}
function buildCustody(data, letters) {
  const newestFirst = [...letters].sort((a, b) => letterSortKey(b).localeCompare(letterSortKey(a)));
  const letterFor = (hospName, test) => newestFirst.find((l) => l.hospitalName === hospName && (l.items || []).some(test)) || null;
  const groups = /* @__PURE__ */ new Map();
  const group = (name, location) => {
    if (!groups.has(name)) groups.set(name, { hospitalName: name, location: location || "", rows: [] });
    return groups.get(name);
  };
  const sinceOf = (dev) => {
    const ev = (dev.history || []).find((h) => h.type === "HANDOVER" || h.type === "REPLACED_IN");
    return ev ? ev.date : null;
  };
  const personOf = (dev) => (data.staff.find((x) => x.id === dev.assignedStaffId) || {}).name || dev.assignedStaffName || "Not recorded";
  data.tablets.filter((t) => t.status === "Assigned").forEach((t) => {
    const h = data.hospitals.find((x) => x.id === t.currentHospitalId);
    const name = h ? h.name : "Unknown location";
    const letter = letterFor(name, (i) => i.kind === "tablet" && (i.tabletId === t.id || i.serial === t.serialNumber) || i.kind === "replacement" && (i.newTabletId === t.id || i.newSerial === t.serialNumber));
    group(name, h && h.location).rows.push({ person: personOf(t), item: "Tablet", serial: t.serialNumber, since: sinceOf(t), letter });
  });
  (data.barcodeRolls || []).filter((b) => b.status === "Assigned").forEach((b) => {
    const h = data.hospitals.find((x) => x.id === b.currentHospitalId);
    const name = h ? h.name : "Unknown location";
    const letter = letterFor(name, (i) => i.kind === "barcode" && i.serial === b.serialNumber);
    group(name, h && h.location).rows.push({ person: personOf(b), item: "Barcode roll", serial: b.serialNumber, since: sinceOf(b), letter });
  });
  letters.filter((l) => l.type === "HANDOVER").forEach((l) => {
    (l.items || []).filter((i) => i.kind === "kit").forEach((i) => {
      const boxes = Number(i.boxes) || 0;
      const h = data.hospitals.find((x) => x.id === l.hospitalId) || data.hospitals.find((x) => x.name === l.hospitalName);
      group(l.hospitalName || "Unknown location", h && h.location).rows.push({
        person: l.takenOverName || "Not recorded",
        item: i.itemName || "RDT kits",
        serial: `${boxes} box${boxes === 1 ? "" : "es"} (${boxes * 30} kits)`,
        since: i.date || l.letterDate,
        letter: l,
        kit: true,
        boxes
      });
    });
  });
  const list = Array.from(groups.values()).map((g) => ({
    ...g,
    rows: g.rows.sort((a, b) => a.person.localeCompare(b.person) || a.item.localeCompare(b.item) || String(a.serial).localeCompare(String(b.serial), void 0, { numeric: true }))
  }));
  list.sort((a, b) => b.rows.length - a.rows.length || a.hospitalName.localeCompare(b.hospitalName));
  return list;
}
function exportCustodyExcel(custodyGroups, letterList) {
  const rows = [];
  custodyGroups.forEach((g) => g.rows.forEach((r) => rows.push({
    "Hospital": g.hospitalName,
    "Location": g.location,
    "With (person)": r.person,
    "Item": r.item,
    "IMEI / Serial / Quantity": r.serial,
    "Handed over on": r.since ? fmtDate(r.since) : "",
    "Letter ref no.": r.letter ? r.letter.refNo || "(no ref)" : "",
    "Letter date": r.letter ? fmtDate(r.letter.letterDate) : "No letter on record"
  })));
  const reg = letterList.map((l) => ({
    "Letter date": fmtDate(l.letterDate),
    "Ref no.": l.refNo || "",
    "Type": l.type === "REPLACEMENT" ? "Replacement" : "Handover",
    "Hospital": l.hospitalName,
    "Taken over by": l.takenOverName,
    "Designation": l.takenOverDesignation || "",
    "Handed over by": l.handingOverName,
    "Items": summarizeLetterItems(l.items),
    "IMEI / Serial numbers": (l.items || []).map((i) => i.kind === "replacement" ? `${i.oldSerial} -> ${i.newSerial}` : i.serial || `${i.itemName} x${i.boxes}`).join(", "),
    "Recorded": l.createdAt ? fmtDateTime(l.createdAt) : "From device history"
  }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Who has what");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(reg), "Letters register");
  XLSX.writeFile(wb, `Custody-and-letters-${todayISO()}.xlsx`);
}
function LetterViewerModal({ record, onClose }) {
  const iframeRef = useRef(null);
  const html = useMemo(() => recordToLetterHTML(record), [record]);
  const base = `${record.type === "REPLACEMENT" ? "Replacement" : "Handover"}-Letter-${String(record.refNo || record.letterDate || todayISO()).replace(/[^\w-]+/g, "_")}`;
  const print = () => {
    const w = iframeRef.current && iframeRef.current.contentWindow;
    if (w) {
      w.focus();
      w.print();
    }
  };
  return /* @__PURE__ */ jsxs(Modal, { title: `${record.type === "REPLACEMENT" ? "Replacement" : "Handover"} letter - ${record.hospitalName || ""}`, onClose, width: "max-w-4xl", children: [
    /* @__PURE__ */ jsx("iframe", { ref: iframeRef, title: "Letter", srcDoc: html, className: "h-[60vh] w-full rounded-md border border-slate-300 bg-white" }),
    /* @__PURE__ */ jsxs("div", { className: "mt-3 flex flex-wrap justify-end gap-2", children: [
      /* @__PURE__ */ jsxs(Btn, { onClick: print, children: [
        /* @__PURE__ */ jsx(Printer, { size: 15 }),
        " Print"
      ] }),
      /* @__PURE__ */ jsxs(Btn, { onClick: () => downloadLetterWord(html, `${base}.doc`), children: [
        /* @__PURE__ */ jsx(FileText, { size: 15 }),
        " Export Word"
      ] }),
      /* @__PURE__ */ jsxs(Btn, { onClick: () => downloadLetterHTML(html, `${base}.html`), children: [
        /* @__PURE__ */ jsx(Download, { size: 15 }),
        " Export PDF"
      ] }),
      /* @__PURE__ */ jsx(Btn, { variant: "primary", onClick: onClose, children: "Close" })
    ] }),
    /* @__PURE__ */ jsx("p", { className: "mt-2 text-xs text-slate-400", children: 'Re-generated from the saved record. "Export PDF" downloads a print-ready file - open it and choose "Save as PDF".' })
  ] });
}
function LettersView({ data, letters, search, mode, setMode, candidates, onBackfill, onViewLetter, onAskDeleteLetter }) {
  const [typeFilter, setTypeFilter] = useState("");
  const [hospitalFilter, setHospitalFilter] = useState("");
  const [openId, setOpenId] = useState(null);
  const sorted = useMemo(() => [...letters].sort((a, b) => letterSortKey(b).localeCompare(letterSortKey(a))), [letters]);
  const hospitalNames = useMemo(() => Array.from(new Set(letters.map((l) => l.hospitalName).filter(Boolean))).sort(), [letters]);
  const haystack = (l) => [
    l.refNo,
    l.hospitalName,
    l.handingOverName,
    l.takenOverName,
    l.focalPerson,
    l.type === "REPLACEMENT" ? "replacement" : "handover",
    ...(l.items || []).flatMap((i) => [i.serial, i.oldSerial, i.newSerial, i.itemName, i.counter, i.reason])
  ].join(" ").toLowerCase();
  const shown = sorted.filter((l) => (!typeFilter || l.type === typeFilter) && (!hospitalFilter || l.hospitalName === hospitalFilter) && matchesQuery(haystack(l), search));
  const custody = useMemo(() => buildCustody(data, letters), [data, letters]);
  const custodyShown = custody.filter((g) => !hospitalFilter || g.hospitalName === hospitalFilter).map((g) => ({ ...g, rows: g.rows.filter((r) => matchesQuery([g.hospitalName, r.person, r.item, r.serial, r.letter && r.letter.refNo].join(" ").toLowerCase(), search)) })).filter((g) => g.rows.length > 0);
  const allRows = custodyShown.flatMap((g) => g.rows);
  const tabletCount = allRows.filter((r) => r.item === "Tablet").length;
  const rollCount = allRows.filter((r) => r.item === "Barcode roll").length;
  const boxCount = allRows.filter((r) => r.kit).reduce((n, r) => n + r.boxes, 0);
  const noLetter = allRows.filter((r) => !r.kit && !r.letter).length;
  const hospitalOptions = mode === "custody" ? custody.map((g) => g.hospitalName) : hospitalNames;
  return /* @__PURE__ */ jsxs("div", { children: [
    /* @__PURE__ */ jsxs("div", { className: "mb-3 flex flex-wrap items-center justify-between gap-2", children: [
      /* @__PURE__ */ jsxs("div", { className: "flex gap-1 rounded-md bg-slate-100 p-1", children: [
        /* @__PURE__ */ jsx("button", { type: "button", onClick: () => setMode("register"), className: cx("rounded px-3 py-1.5 text-sm font-medium", mode === "register" ? "bg-white text-slate-900 shadow-sm" : "text-slate-500"), children: "Letters register" }),
        /* @__PURE__ */ jsx("button", { type: "button", onClick: () => setMode("custody"), className: cx("rounded px-3 py-1.5 text-sm font-medium", mode === "custody" ? "bg-white text-slate-900 shadow-sm" : "text-slate-500"), children: "Who has what" })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap items-center gap-2", children: [
        /* @__PURE__ */ jsxs(Select, { value: hospitalFilter, onChange: (e) => setHospitalFilter(e.target.value), className: "w-full sm:w-56", children: [
          /* @__PURE__ */ jsx("option", { value: "", children: "All hospitals" }),
          hospitalOptions.map((n) => /* @__PURE__ */ jsx("option", { value: n, children: n }, n))
        ] }),
        /* @__PURE__ */ jsxs(Btn, { onClick: () => exportCustodyExcel(custodyShown, shown), children: [
          /* @__PURE__ */ jsx(Download, { size: 15 }),
          " Download Excel"
        ] })
      ] })
    ] }),
    candidates.length > 0 && /* @__PURE__ */ jsxs("div", { className: "mb-4 flex flex-wrap items-center justify-between gap-2 rounded-md border border-amber-200 bg-amber-50 px-3 py-2.5 text-sm text-amber-800", children: [
      /* @__PURE__ */ jsxs("p", { children: [
        candidates.length,
        " earlier letter",
        candidates.length === 1 ? "" : "s",
        " found in the device history that ",
        candidates.length === 1 ? "is" : "are",
        " not in the register yet."
      ] }),
      /* @__PURE__ */ jsxs(Btn, { onClick: onBackfill, children: [
        /* @__PURE__ */ jsx(Plus, { size: 14 }),
        " Add ",
        candidates.length === 1 ? "it" : "them",
        " to the register"
      ] })
    ] }),
    mode === "register" ? /* @__PURE__ */ jsxs(Fragment2, { children: [
      /* @__PURE__ */ jsx("div", { className: "mb-3 flex flex-wrap gap-1.5", children: [["", "All"], ["HANDOVER", "Handover"], ["REPLACEMENT", "Replacement"]].map(([val, label]) => /* @__PURE__ */ jsxs("button", { type: "button", onClick: () => setTypeFilter(val), className: cx("rounded-full border px-2.5 py-1 text-xs font-medium", typeFilter === val ? "border-slate-900 bg-slate-900 text-white" : "border-slate-200 text-slate-600 hover:bg-slate-50"), children: [
        label,
        " ",
        /* @__PURE__ */ jsx("span", { className: typeFilter === val ? "text-slate-300" : "text-slate-400", children: val ? letters.filter((l) => l.type === val).length : letters.length })
      ] }, val || "all")) }),
      letters.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: FileText, title: "No letters on record yet", subtitle: "Every handover or replacement letter you confirm is saved here automatically." }) : shown.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: Search, title: "No letters match your search or filters", subtitle: "Try fewer words or clear the filters." }) : /* @__PURE__ */ jsx("div", { className: "overflow-x-auto rounded-lg border border-slate-200 bg-white", children: /* @__PURE__ */ jsxs("table", { className: "w-full min-w-[820px] text-sm", children: [
        /* @__PURE__ */ jsx("thead", { className: "bg-slate-50 text-left text-xs uppercase text-slate-400", children: /* @__PURE__ */ jsxs("tr", { children: [
          /* @__PURE__ */ jsx("th", { className: "w-6 py-2.5 pl-4" }),
          /* @__PURE__ */ jsx("th", { children: "Date" }),
          /* @__PURE__ */ jsx("th", { children: "Ref no." }),
          /* @__PURE__ */ jsx("th", { children: "Type" }),
          /* @__PURE__ */ jsx("th", { children: "Hospital" }),
          /* @__PURE__ */ jsx("th", { children: "Taken over by" }),
          /* @__PURE__ */ jsx("th", { children: "Handed over by" }),
          /* @__PURE__ */ jsx("th", { children: "Items" }),
          /* @__PURE__ */ jsx("th", { className: "sticky right-0 bg-slate-50 pr-4 text-right", children: "Actions" })
        ] }) }),
        /* @__PURE__ */ jsx("tbody", { children: shown.map((l) => {
          const open = openId === l.id;
          return /* @__PURE__ */ jsxs(Fragment, { children: [
            /* @__PURE__ */ jsxs("tr", { className: "border-t border-slate-100 align-top hover:bg-slate-50", children: [
              /* @__PURE__ */ jsx("td", { className: "pl-4 pt-3", children: /* @__PURE__ */ jsx("button", { type: "button", onClick: () => setOpenId(open ? null : l.id), className: "text-slate-400 hover:text-slate-700", children: /* @__PURE__ */ jsx(ChevronDown, { size: 15, className: cx("transition-transform", open && "rotate-180") }) }) }),
              /* @__PURE__ */ jsxs("td", { className: "py-2.5 whitespace-nowrap text-slate-700", children: [
                fmtDate(l.letterDate),
                /* @__PURE__ */ jsx("p", { className: "text-[11px] text-slate-400", children: l.createdAt ? `Saved ${fmtTime(l.createdAt)}` : "" })
              ] }),
              /* @__PURE__ */ jsx("td", { className: "text-slate-600", children: /* @__PURE__ */ jsx(Highlight, { text: l.refNo || "-", query: search }) }),
              /* @__PURE__ */ jsxs("td", { children: [
                /* @__PURE__ */ jsx(Badge, { tone: l.type === "REPLACEMENT" ? "amber" : "blue", children: l.type === "REPLACEMENT" ? "Replacement" : "Handover" }),
                l.reconstructed && /* @__PURE__ */ jsx("p", { className: "mt-1", children: /* @__PURE__ */ jsx(Badge, { tone: "slate", children: "From history" }) })
              ] }),
              /* @__PURE__ */ jsx("td", { className: "text-slate-700", children: /* @__PURE__ */ jsx(Highlight, { text: l.hospitalName, query: search }) }),
              /* @__PURE__ */ jsxs("td", { className: "text-slate-700", children: [
                /* @__PURE__ */ jsx(Highlight, { text: l.takenOverName, query: search }),
                l.takenOverDesignation && /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: l.takenOverDesignation })
              ] }),
              /* @__PURE__ */ jsxs("td", { className: "text-slate-600", children: [
                /* @__PURE__ */ jsx(Highlight, { text: l.handingOverName, query: search }),
                l.handingOverDesignation && /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: l.handingOverDesignation })
              ] }),
              /* @__PURE__ */ jsx("td", { className: "text-slate-600", children: summarizeLetterItems(l.items) }),
              /* @__PURE__ */ jsx("td", { className: "sticky right-0 bg-white pr-4", children: /* @__PURE__ */ jsxs("div", { className: "flex justify-end gap-1", children: [
                /* @__PURE__ */ jsxs(Btn, { className: "px-2 py-1 text-xs", "aria-label": "View / reprint", title: "View / reprint", onClick: () => onViewLetter(l), children: [
                  /* @__PURE__ */ jsx(FileText, { size: 13 }),
                  /* @__PURE__ */ jsx("span", { className: "hidden sm:inline", children: " View / reprint" })
                ] }),
                /* @__PURE__ */ jsx("button", { type: "button", title: "Remove from register", className: "rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600", onClick: () => onAskDeleteLetter(l.id), children: /* @__PURE__ */ jsx(Trash2, { size: 14 }) })
              ] }) })
            ] }),
            open && /* @__PURE__ */ jsx("tr", { className: "border-t border-slate-100 bg-slate-50/70", children: /* @__PURE__ */ jsxs("td", { colSpan: 9, className: "px-4 py-3", children: [
              /* @__PURE__ */ jsxs("table", { className: "w-full min-w-[560px] text-xs", children: [
                /* @__PURE__ */ jsx("thead", { className: "text-left uppercase text-slate-400", children: /* @__PURE__ */ jsxs("tr", { children: [
                  /* @__PURE__ */ jsx("th", { className: "py-1", children: "#" }),
                  /* @__PURE__ */ jsx("th", { children: "Item" }),
                  /* @__PURE__ */ jsx("th", { children: "IMEI / serial / quantity" }),
                  /* @__PURE__ */ jsx("th", { children: l.type === "REPLACEMENT" ? "Reason" : "Counter" }),
                  /* @__PURE__ */ jsx("th", { children: "Date" }),
                  /* @__PURE__ */ jsx("th", { children: "Status" })
                ] }) }),
                /* @__PURE__ */ jsx("tbody", { children: (l.items || []).map((i, n) => /* @__PURE__ */ jsxs("tr", { className: "border-t border-slate-200 text-slate-700", children: [
                  /* @__PURE__ */ jsx("td", { className: "py-1.5", children: n + 1 }),
                  /* @__PURE__ */ jsx("td", { children: i.kind === "replacement" ? "IVAS Tablet (replaced)" : i.description }),
                  /* @__PURE__ */ jsx("td", { className: "font-medium", children: i.kind === "replacement" ? /* @__PURE__ */ jsxs(Fragment2, { children: [
                    /* @__PURE__ */ jsx(Highlight, { text: i.oldSerial, query: search }),
                    " ",
                    /* @__PURE__ */ jsx("span", { className: "text-slate-400", children: "->" }),
                    " ",
                    /* @__PURE__ */ jsx(Highlight, { text: i.newSerial, query: search })
                  ] }) : i.kind === "kit" ? `${i.boxes} box${Number(i.boxes) === 1 ? "" : "es"} (${i.boxes * 30} kits)` : /* @__PURE__ */ jsx(Highlight, { text: i.serial, query: search }) }),
                  /* @__PURE__ */ jsx("td", { children: i.kind === "replacement" ? i.reason || "-" : i.counter || "-" }),
                  /* @__PURE__ */ jsx("td", { children: fmtDate(i.date) }),
                  /* @__PURE__ */ jsx("td", { children: i.status || "-" })
                ] }, n)) })
              ] }),
              l.focalPerson && /* @__PURE__ */ jsxs("p", { className: "mt-2 text-xs text-slate-500", children: [
                "Focal person: ",
                l.focalPerson
              ] }),
              l.reconstructed && /* @__PURE__ */ jsx("p", { className: "mt-2 text-xs text-slate-400", children: "Rebuilt from device history, so counter/status for RDT boxes and the exact letter date may be approximate." })
            ] }) })
          ] }, l.id);
        }) })
      ] }) })
    ] }) : /* @__PURE__ */ jsxs(Fragment2, { children: [
      /* @__PURE__ */ jsxs("div", { className: "mb-3 flex flex-wrap gap-2 text-xs", children: [
        /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-blue-50 px-2.5 py-1 font-medium text-blue-700", children: [
          tabletCount,
          " tablet",
          tabletCount === 1 ? "" : "s",
          " out"
        ] }),
        /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-slate-100 px-2.5 py-1 font-medium text-slate-600", children: [
          rollCount,
          " barcode roll",
          rollCount === 1 ? "" : "s"
        ] }),
        /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-emerald-50 px-2.5 py-1 font-medium text-emerald-700", children: [
          boxCount,
          " RDT box",
          boxCount === 1 ? "" : "es"
        ] }),
        /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-slate-100 px-2.5 py-1 font-medium text-slate-600", children: [
          custodyShown.length,
          " hospital",
          custodyShown.length === 1 ? "" : "s"
        ] }),
        noLetter > 0 && /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-amber-50 px-2.5 py-1 font-medium text-amber-700", children: [
          noLetter,
          " assigned without a letter on record"
        ] })
      ] }),
      custodyShown.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: Users, title: "Nothing is currently handed over", subtitle: "Devices, barcode rolls and RDT boxes appear here once they are handed over to a hospital." }) : /* @__PURE__ */ jsx("div", { className: "flex flex-col gap-4", children: custodyShown.map((g) => {
        let lastPerson = null;
        return /* @__PURE__ */ jsxs("div", { className: "overflow-x-auto rounded-lg border border-slate-200 bg-white", children: [
          /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-4 py-2.5", children: [
            /* @__PURE__ */ jsxs("p", { className: "text-sm font-semibold text-slate-800", children: [
              g.hospitalName,
              g.location && /* @__PURE__ */ jsx("span", { className: "ml-2 text-xs font-normal text-slate-400", children: g.location })
            ] }),
            /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-500", children: summarizeCustodyRows(g.rows) })
          ] }),
          /* @__PURE__ */ jsxs("table", { className: "w-full min-w-[620px] text-sm", children: [
            /* @__PURE__ */ jsx("thead", { className: "text-left text-xs uppercase text-slate-400", children: /* @__PURE__ */ jsxs("tr", { children: [
              /* @__PURE__ */ jsx("th", { className: "py-2 pl-4", children: "With" }),
              /* @__PURE__ */ jsx("th", { children: "Item" }),
              /* @__PURE__ */ jsx("th", { children: "IMEI / serial / quantity" }),
              /* @__PURE__ */ jsx("th", { children: "Handed over" }),
              /* @__PURE__ */ jsx("th", { className: "pr-4", children: "Letter" })
            ] }) }),
            /* @__PURE__ */ jsx("tbody", { children: g.rows.map((r, n) => {
              const first = r.person !== lastPerson;
              lastPerson = r.person;
              return /* @__PURE__ */ jsxs("tr", { className: cx("border-t border-slate-100", first && n > 0 && "border-t-slate-300"), children: [
                /* @__PURE__ */ jsx("td", { className: "py-2 pl-4 font-medium text-slate-700", children: first ? /* @__PURE__ */ jsx(Highlight, { text: r.person, query: search }) : "" }),
                /* @__PURE__ */ jsx("td", { className: "text-slate-600", children: r.item }),
                /* @__PURE__ */ jsx("td", { className: "font-medium text-slate-700", children: /* @__PURE__ */ jsx(Highlight, { text: r.serial, query: search }) }),
                /* @__PURE__ */ jsx("td", { className: "text-slate-500", children: r.since ? fmtDate(r.since) : "-" }),
                /* @__PURE__ */ jsx("td", { className: "pr-4", children: r.letter ? /* @__PURE__ */ jsxs("button", { type: "button", onClick: () => onViewLetter(r.letter), className: "text-xs font-medium text-blue-700 hover:underline", children: [
                  r.letter.refNo || "View letter",
                  " - ",
                  fmtDate(r.letter.letterDate)
                ] }) : r.kit ? "-" : /* @__PURE__ */ jsx(Badge, { tone: "amber", children: "No letter on record" }) })
              ] }, n);
            }) })
          ] })
        ] }, g.hospitalName);
      }) })
    ] })
  ] });
}
var summarizeCustodyRows = (rows) => {
  const t = rows.filter((r) => r.item === "Tablet").length;
  const b = rows.filter((r) => r.item === "Barcode roll").length;
  const k = rows.filter((r) => r.kit).reduce((n, r) => n + r.boxes, 0);
  return [t && `${t} tablet${t === 1 ? "" : "s"}`, b && `${b} barcode roll${b === 1 ? "" : "s"}`, k && `${k} RDT box${k === 1 ? "" : "es"}`].filter(Boolean).join(" - ") || "-";
};
var tagLabel = (tg) => tg.startsWith("@") ? tg : `#${tg}`;
function TagChip({ tag, onClick, onRemove }) {
  return /* @__PURE__ */ jsxs("span", { className: "inline-flex items-center gap-1 rounded-full bg-blue-50 px-2 py-0.5 text-xs font-medium text-blue-700", children: [
    onClick ? /* @__PURE__ */ jsx("button", { type: "button", onClick, title: "Show all devices with this tag", className: "hover:underline", children: tagLabel(tag) }) : tagLabel(tag),
    onRemove && /* @__PURE__ */ jsx("button", { type: "button", onClick: onRemove, title: "Remove tag", className: "text-blue-400 hover:text-blue-700", children: /* @__PURE__ */ jsx(X, { size: 11 }) })
  ] });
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
  const toggleQuickTag = (tg) => setTags((prev) => prev.some((x) => sameTag(x, tg)) ? prev.filter((x) => !sameTag(x, tg)) : [...prev, tg]);
  const addDeviceTag = () => {
    const v = clean(deviceTagDraft);
    if (v) onAddTag(tablet.id, v);
    setDeviceTagDraft("");
  };
  const post = () => {
    if (!text.trim()) return;
    const pending = clean(tagDraft);
    onAddComment(tablet.id, { text, author, tags: pending ? mergeTags(tags, [pending]) : tags });
    setText("");
    setTags([]);
    setTagDraft("");
  };
  const enterOrComma = (fn) => (e) => {
    if (e.key === "Enter" || e.key === ",") {
      e.preventDefault();
      fn();
    }
  };
  return /* @__PURE__ */ jsxs("div", { children: [
    /* @__PURE__ */ jsxs("p", { className: "mb-2 flex items-center gap-1.5 text-xs font-semibold uppercase text-slate-400", children: [
      /* @__PURE__ */ jsx(MessageSquare, { size: 13 }),
      " Comments & tags"
    ] }),
    /* @__PURE__ */ jsx("datalist", { id: tagListId, children: tagSuggestions.map((x) => /* @__PURE__ */ jsx("option", { value: x }, x)) }),
    /* @__PURE__ */ jsx("datalist", { id: authorListId, children: authorSuggestions.map((x) => /* @__PURE__ */ jsx("option", { value: x }, x)) }),
    /* @__PURE__ */ jsxs("div", { className: "mb-3 flex flex-wrap items-center gap-1.5", children: [
      /* @__PURE__ */ jsx(Tag, { size: 13, className: "text-slate-400" }),
      deviceTags.length === 0 && /* @__PURE__ */ jsx("span", { className: "text-xs text-slate-400", children: "No tags yet." }),
      deviceTags.map((tg) => /* @__PURE__ */ jsx(TagChip, { tag: tg, onClick: () => onTagClick(tg), onRemove: () => onRemoveTag(tablet.id, tg) }, tg)),
      /* @__PURE__ */ jsx(
        "input",
        {
          list: tagListId,
          value: deviceTagDraft,
          onChange: (e) => setDeviceTagDraft(e.target.value),
          onKeyDown: enterOrComma(addDeviceTag),
          onBlur: addDeviceTag,
          placeholder: "+ add tag",
          className: "w-28 rounded-full border border-dashed border-slate-300 bg-white px-2 py-0.5 text-xs focus:border-slate-500 focus:outline-none"
        }
      )
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "rounded-md border border-slate-200 bg-white p-2.5", children: [
      /* @__PURE__ */ jsx(TextArea, { rows: 2, placeholder: "Write a comment... (e.g. screen cracked, sent for repair, NADRA app updated)", value: text, onChange: (e) => setText(e.target.value) }),
      /* @__PURE__ */ jsxs("div", { className: "mt-2 grid grid-cols-1 gap-2 sm:grid-cols-2", children: [
        /* @__PURE__ */ jsx(TextInput, { list: authorListId, placeholder: "Your name (optional)", value: author, onChange: (e) => setAuthor(e.target.value) }),
        /* @__PURE__ */ jsx(TextInput, { list: tagListId, placeholder: "Tag this comment - press Enter", value: tagDraft, onChange: (e) => setTagDraft(e.target.value), onKeyDown: enterOrComma(addDraftTag) })
      ] }),
      tags.length > 0 && /* @__PURE__ */ jsx("div", { className: "mt-2 flex flex-wrap gap-1.5", children: tags.map((tg) => /* @__PURE__ */ jsx(TagChip, { tag: tg, onRemove: () => setTags((prev) => prev.filter((x) => !sameTag(x, tg))) }, tg)) }),
      /* @__PURE__ */ jsxs("div", { className: "mt-2 flex flex-wrap items-center justify-between gap-2", children: [
        /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap items-center gap-1", children: [
          /* @__PURE__ */ jsx("span", { className: "text-[11px] text-slate-400", children: "Quick tags:" }),
          tagSuggestions.slice(0, 6).map((tg) => /* @__PURE__ */ jsx(
            "button",
            {
              type: "button",
              onClick: () => toggleQuickTag(tg),
              className: cx("rounded-full border px-2 py-0.5 text-[11px]", tags.some((x) => sameTag(x, tg)) ? "border-blue-300 bg-blue-50 text-blue-700" : "border-slate-200 text-slate-500 hover:bg-slate-50"),
              children: tagLabel(tg)
            },
            tg
          ))
        ] }),
        /* @__PURE__ */ jsx(Btn, { variant: "primary", className: "px-3 py-1.5 text-xs", disabled: !text.trim(), onClick: post, children: "Post comment" })
      ] })
    ] }),
    /* @__PURE__ */ jsx("div", { className: "mt-3 flex flex-col gap-2", children: comments.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: "No comments yet." }) : comments.map((c) => /* @__PURE__ */ jsxs("div", { className: "rounded-md border border-slate-200 bg-white p-2.5 text-xs", children: [
      /* @__PURE__ */ jsxs("div", { className: "flex items-start justify-between gap-2", children: [
        /* @__PURE__ */ jsxs("p", { className: "text-slate-500", children: [
          /* @__PURE__ */ jsx("span", { className: "font-medium text-slate-700", children: c.author || "Unknown" }),
          " - ",
          fmtDateTime(c.ts)
        ] }),
        /* @__PURE__ */ jsx("button", { type: "button", title: "Delete comment", onClick: () => onAskDeleteComment(tablet.id, c.id), className: "rounded p-0.5 text-slate-300 hover:bg-red-50 hover:text-red-600", children: /* @__PURE__ */ jsx(Trash2, { size: 12 }) })
      ] }),
      /* @__PURE__ */ jsx("p", { className: "mt-1 whitespace-pre-wrap text-slate-700", children: c.text }),
      (c.tags || []).length > 0 && /* @__PURE__ */ jsx("div", { className: "mt-1.5 flex flex-wrap gap-1.5", children: c.tags.map((tg) => /* @__PURE__ */ jsx(TagChip, { tag: tg, onClick: () => onTagClick(tg) }, tg)) })
    ] }, c.id)) })
  ] });
}
function TabletFormModal({ tablet, tablets = [], hospitals, staff, onSave, onClose }) {
  const [form, setForm] = useState(tablet || {
    id: uid("tab"),
    serialNumber: "",
    model: "",
    currentHospitalId: hospitals[0]?.id || "",
    assignedStaffId: null,
    nadraInstalled: false,
    batteryHealth: 100,
    status: "In Stock",
    remarks: "",
    history: []
  });
  const [tagsText, setTagsText] = useState((tablet && tablet.tags || []).join(", "));
  const eligibleStaff = staff.filter((s) => s.hospitalId === form.currentHospitalId);
  const isAssigned = form.status === "Assigned";
  return /* @__PURE__ */ jsxs(Modal, { title: tablet ? "Edit device" : "Add device manually", onClose, children: [
    /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
      /* @__PURE__ */ jsx("div", { className: "col-span-2", children: /* @__PURE__ */ jsx(ImeiInput, { label: "IMEI / Serial number", value: form.serialNumber, onChange: (v) => setForm((f) => ({ ...f, serialNumber: v })), tablets, exceptId: form.id }) }),
      /* @__PURE__ */ jsx(Field, { label: "Model", children: /* @__PURE__ */ jsx(TextInput, { value: form.model, onChange: (e) => setForm((f) => ({ ...f, model: e.target.value })), placeholder: "e.g. Samsung Galaxy Tab A9" }) }),
      /* @__PURE__ */ jsx(Field, { label: "Status", children: /* @__PURE__ */ jsx(Select, { value: form.status, onChange: (e) => setForm((f) => ({ ...f, status: e.target.value, assignedStaffId: e.target.value === "Assigned" ? f.assignedStaffId : null })), children: TABLET_STATUSES.map((s) => /* @__PURE__ */ jsx("option", { value: s, children: s }, s)) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Current location", children: /* @__PURE__ */ jsx(Select, { value: form.currentHospitalId, onChange: (e) => setForm((f) => ({ ...f, currentHospitalId: e.target.value, assignedStaffId: null })), children: hospitals.map((h) => /* @__PURE__ */ jsx("option", { value: h.id, children: h.name }, h.id)) }) }),
      isAssigned && /* @__PURE__ */ jsx(Field, { label: "Assigned staff", required: true, className: "col-span-2", children: eligibleStaff.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-amber-600", children: "No staff registered at this location. Add staff first, or change the location above." }) : /* @__PURE__ */ jsxs(Select, { value: form.assignedStaffId || "", onChange: (e) => setForm((f) => ({ ...f, assignedStaffId: e.target.value })), children: [
        /* @__PURE__ */ jsx("option", { value: "", disabled: true, children: "Select staff member" }),
        eligibleStaff.map((s) => /* @__PURE__ */ jsxs("option", { value: s.id, children: [
          s.name,
          s.designation ? ` - ${s.designation}` : ""
        ] }, s.id))
      ] }) }),
      /* @__PURE__ */ jsx(Field, { label: "Battery health (%)", children: /* @__PURE__ */ jsx(TextInput, { type: "number", min: 0, max: 100, value: form.batteryHealth, onChange: (e) => setForm((f) => ({ ...f, batteryHealth: Number(e.target.value) })) }) }),
      /* @__PURE__ */ jsxs("label", { className: "col-span-2 flex items-center gap-2 text-sm text-slate-700", children: [
        /* @__PURE__ */ jsx("input", { type: "checkbox", checked: form.nadraInstalled, onChange: (e) => setForm((f) => ({ ...f, nadraInstalled: e.target.checked })) }),
        "NADRA app installed"
      ] }),
      /* @__PURE__ */ jsx(Field, { label: "Tags (optional, comma separated)", className: "col-span-2", children: /* @__PURE__ */ jsx(TextInput, { value: tagsText, onChange: (e) => setTagsText(e.target.value), placeholder: "e.g. new batch, needs NADRA app, Dr Soofan" }) }),
      /* @__PURE__ */ jsx(Field, { label: "Remarks", className: "col-span-2", children: /* @__PURE__ */ jsx(TextArea, { rows: 2, value: form.remarks, onChange: (e) => setForm((f) => ({ ...f, remarks: e.target.value })) }) })
    ] }),
    /* @__PURE__ */ jsx("p", { className: "mt-3 text-xs text-slate-400", children: `This form edits the device's current details directly without logging a custody event. For a proper chain-of-custody record, use "Handover" / "Takeover" instead.` }),
    /* @__PURE__ */ jsxs("div", { className: "mt-3 flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
      /* @__PURE__ */ jsx(Btn, { variant: "primary", disabled: !form.serialNumber.trim() || !!findTabletDup(tablets, form.serialNumber, form.id) || isAssigned && !form.assignedStaffId, onClick: () => onSave({ ...form, serialNumber: form.serialNumber.trim(), tags: parseTagsText(tagsText) }), children: "Save device" })
    ] })
  ] });
}
var TAKEOVER_CHECKLIST = ["Physical condition OK", "Screen intact", "Charger included", "Device powers on", "Functional test passed"];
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
  const toggleCheck = (i) => setChecklist((prev) => prev.map((v, idx) => idx === i ? !v : v));
  const finalSource = source === "__other__" ? customSource : source;
  return /* @__PURE__ */ jsxs(Modal, { title: "Takeover device from source", onClose, width: "max-w-xl", children: [
    /* @__PURE__ */ jsx("p", { className: "mb-3 text-xs text-slate-500", children: "Record a device received from an office (e.g. DHO office), inspect it, and bring it into warehouse stock." }),
    /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
      /* @__PURE__ */ jsxs("div", { className: "col-span-2", children: [
        /* @__PURE__ */ jsx(ImeiInput, { label: "Device IMEI / serial number", value: serialNumber, onChange: setSerialNumber, tablets: existingTablets, allowExisting: true }),
        matchedTablet && /* @__PURE__ */ jsxs("p", { className: "mt-1 text-xs text-blue-600", children: [
          'Matches existing device "',
          matchedTablet.model || matchedTablet.serialNumber,
          '" - this updates it instead of creating a duplicate.'
        ] })
      ] }),
      !matchedTablet && /* @__PURE__ */ jsx(Field, { label: "Model", className: "col-span-2", children: /* @__PURE__ */ jsx(TextInput, { value: model, onChange: (e) => setModel(e.target.value), placeholder: "e.g. Samsung Galaxy Tab A9" }) }),
      /* @__PURE__ */ jsx(Field, { label: "Received from (source)", required: true, children: /* @__PURE__ */ jsxs(Select, { value: source, onChange: (e) => setSource(e.target.value), children: [
        sources.map((s) => /* @__PURE__ */ jsx("option", { value: s, children: s }, s)),
        /* @__PURE__ */ jsx("option", { value: "__other__", children: "Other..." })
      ] }) }),
      source === "__other__" && /* @__PURE__ */ jsx(Field, { label: "Specify source", children: /* @__PURE__ */ jsx(TextInput, { value: customSource, onChange: (e) => setCustomSource(e.target.value), placeholder: "e.g. DHO Office G9" }) }),
      /* @__PURE__ */ jsx(Field, { label: "Received by", children: /* @__PURE__ */ jsx(TextInput, { value: receivedBy, onChange: (e) => setReceivedBy(e.target.value), placeholder: "Name of person receiving" }) }),
      /* @__PURE__ */ jsx(Field, { label: "Date", children: /* @__PURE__ */ jsx(TextInput, { type: "date", value: date, onChange: (e) => setDate(e.target.value) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Bring into warehouse", required: true, className: "col-span-2", children: /* @__PURE__ */ jsx(Select, { value: warehouseId, onChange: (e) => setWarehouseId(e.target.value), children: hospitals.map((h) => /* @__PURE__ */ jsx("option", { value: h.id, children: h.name }, h.id)) }) }),
      /* @__PURE__ */ jsxs("div", { className: "col-span-2 rounded-md border border-slate-200 p-3", children: [
        /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Inspection checklist" }),
        /* @__PURE__ */ jsx("div", { className: "grid grid-cols-2 gap-1.5", children: TAKEOVER_CHECKLIST.map((label, i) => /* @__PURE__ */ jsxs("label", { className: "flex items-center gap-1.5 text-sm text-slate-700", children: [
          /* @__PURE__ */ jsx("input", { type: "checkbox", checked: checklist[i], onChange: () => toggleCheck(i) }),
          " ",
          label
        ] }, label)) })
      ] }),
      /* @__PURE__ */ jsx(Field, { label: "Overall condition", required: true, children: /* @__PURE__ */ jsxs(Select, { value: overallCondition, onChange: (e) => setOverallCondition(e.target.value), children: [
        /* @__PURE__ */ jsx("option", { children: "Good" }),
        /* @__PURE__ */ jsx("option", { children: "Minor issues" }),
        /* @__PURE__ */ jsx("option", { children: "Damaged" })
      ] }) }),
      /* @__PURE__ */ jsx(Field, { label: "Battery health (%)", children: /* @__PURE__ */ jsx(TextInput, { type: "number", min: 0, max: 100, value: batteryHealth, onChange: (e) => setBatteryHealth(Number(e.target.value)) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Remarks", className: "col-span-2", children: /* @__PURE__ */ jsx(TextArea, { rows: 2, value: remarks, onChange: (e) => setRemarks(e.target.value), placeholder: "Any notes about the handover from source" }) })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "mt-5 flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
      /* @__PURE__ */ jsx(
        Btn,
        {
          variant: "primary",
          disabled: !serialNumber.trim() || !finalSource || !warehouseId,
          onClick: () => onSave({
            tabletId: matchedTablet?.id,
            serialNumber: serialNumber.trim(),
            model,
            source: finalSource,
            receivedBy,
            warehouseId,
            date,
            checklist,
            checklistLabels: TAKEOVER_CHECKLIST,
            overallCondition,
            batteryHealth,
            remarks
          }),
          children: "Confirm takeover"
        }
      )
    ] })
  ] });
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
  useEffect(() => {
    setStaffId(eligibleStaff[0]?.id || "");
  }, [hospitalId]);
  return /* @__PURE__ */ jsxs(Modal, { title: `Handover device - ${tablet.serialNumber}`, onClose, children: [
    /* @__PURE__ */ jsxs("div", { className: "flex flex-col gap-3", children: [
      /* @__PURE__ */ jsx(Field, { label: "Hospital", required: true, children: /* @__PURE__ */ jsx(Select, { value: hospitalId, onChange: (e) => setHospitalId(e.target.value), children: hospitals.map((h) => /* @__PURE__ */ jsx("option", { value: h.id, children: h.name }, h.id)) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Staff member", required: true, children: eligibleStaff.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-amber-600", children: "No staff registered at this hospital yet. Add staff first." }) : /* @__PURE__ */ jsx(Select, { value: staffId, onChange: (e) => setStaffId(e.target.value), children: eligibleStaff.map((s) => /* @__PURE__ */ jsxs("option", { value: s.id, children: [
        s.name,
        s.designation ? ` - ${s.designation}` : ""
      ] }, s.id)) }) }),
      /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
        /* @__PURE__ */ jsx(Field, { label: "Handed over by", children: /* @__PURE__ */ jsx(TextInput, { value: handedOverBy, onChange: (e) => setHandedOverBy(e.target.value), placeholder: "Warehouse keeper name" }) }),
        /* @__PURE__ */ jsx(Field, { label: "Date", children: /* @__PURE__ */ jsx(TextInput, { type: "date", value: date, onChange: (e) => setDate(e.target.value) }) })
      ] }),
      /* @__PURE__ */ jsx(Field, { label: "Condition at handover", children: /* @__PURE__ */ jsxs(Select, { value: condition, onChange: (e) => setCondition(e.target.value), children: [
        /* @__PURE__ */ jsx("option", { children: "Good" }),
        /* @__PURE__ */ jsx("option", { children: "Minor wear" }),
        /* @__PURE__ */ jsx("option", { children: "Damaged" })
      ] }) }),
      /* @__PURE__ */ jsx(Field, { label: "Accessories given", children: /* @__PURE__ */ jsx("div", { className: "flex flex-wrap gap-4 text-sm text-slate-700", children: ["Charger", "Cable", "Case", "SIM card"].map((a) => /* @__PURE__ */ jsxs("label", { className: "flex items-center gap-1.5", children: [
        /* @__PURE__ */ jsx("input", { type: "checkbox", checked: accessories.includes(a), onChange: () => toggle(a) }),
        " ",
        a
      ] }, a)) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Remarks", children: /* @__PURE__ */ jsx(TextArea, { rows: 2, value: remarks, onChange: (e) => setRemarks(e.target.value) }) })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "mt-5 flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
      /* @__PURE__ */ jsx(Btn, { variant: "primary", disabled: !hospitalId || !staffId, onClick: () => onSave(tablet, { hospitalId, staffId, handedOverBy, date, condition, accessories, remarks }), children: "Confirm handover" })
    ] })
  ] });
}
function TakeoverHospitalModal({ tablet, onSave, onClose }) {
  const [receivedBy, setReceivedBy] = useState("");
  const [date, setDate] = useState(todayISO());
  const [condition, setCondition] = useState("Good");
  const [accessories, setAccessories] = useState([]);
  const [inspectionNotes, setInspectionNotes] = useState("");
  const [remarks, setRemarks] = useState("");
  const toggle = (a) => setAccessories((prev) => prev.includes(a) ? prev.filter((x) => x !== a) : [...prev, a]);
  return /* @__PURE__ */ jsxs(Modal, { title: `Takeover device from hospital - ${tablet.serialNumber}`, onClose, children: [
    /* @__PURE__ */ jsxs("div", { className: "flex flex-col gap-3", children: [
      /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
        /* @__PURE__ */ jsx(Field, { label: "Received by", children: /* @__PURE__ */ jsx(TextInput, { value: receivedBy, onChange: (e) => setReceivedBy(e.target.value), placeholder: "Warehouse keeper name" }) }),
        /* @__PURE__ */ jsx(Field, { label: "Date", children: /* @__PURE__ */ jsx(TextInput, { type: "date", value: date, onChange: (e) => setDate(e.target.value) }) })
      ] }),
      /* @__PURE__ */ jsx(Field, { label: "Condition on return", required: true, children: /* @__PURE__ */ jsxs(Select, { value: condition, onChange: (e) => setCondition(e.target.value), children: [
        /* @__PURE__ */ jsx("option", { children: "Good" }),
        /* @__PURE__ */ jsx("option", { children: "Minor wear" }),
        /* @__PURE__ */ jsx("option", { children: "Damaged" })
      ] }) }),
      /* @__PURE__ */ jsx(Field, { label: "Accessories returned", children: /* @__PURE__ */ jsx("div", { className: "flex flex-wrap gap-4 text-sm text-slate-700", children: ["Charger", "Cable", "Case", "SIM card"].map((a) => /* @__PURE__ */ jsxs("label", { className: "flex items-center gap-1.5", children: [
        /* @__PURE__ */ jsx("input", { type: "checkbox", checked: accessories.includes(a), onChange: () => toggle(a) }),
        " ",
        a
      ] }, a)) }) }),
      /* @__PURE__ */ jsx(Field, { label: "Inspection notes", children: /* @__PURE__ */ jsx(TextArea, { rows: 2, value: inspectionNotes, onChange: (e) => setInspectionNotes(e.target.value), placeholder: "Physical condition, screen, functionality..." }) }),
      /* @__PURE__ */ jsx(Field, { label: "Remarks", children: /* @__PURE__ */ jsx(TextArea, { rows: 2, value: remarks, onChange: (e) => setRemarks(e.target.value) }) }),
      /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: "Photos of returned condition can be attached once file upload is enabled for this deployment." })
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "mt-5 flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
      /* @__PURE__ */ jsx(Btn, { variant: "primary", onClick: () => onSave(tablet, { receivedBy, date, condition, accessories, inspectionNotes, remarks }), children: "Confirm takeover" })
    ] })
  ] });
}
var NUM_WORDS = ["Zero", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen", "Twenty"];
var numWord = (n) => NUM_WORDS[n] || String(n);
var pad2 = (n) => String(n).padStart(2, "0");
var ordinal = (n) => {
  const s = ["th", "st", "nd", "rd"], v = n % 100;
  return n + (s[(v - 20) % 10] || s[v] || s[0]);
};
var formatLetterDate = (iso) => {
  if (!iso) return "-";
  const d = new Date(iso);
  return `${ordinal(d.getDate())} ${d.toLocaleString(void 0, { month: "long" })}, ${d.getFullYear()}`;
};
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
      counter: r.counter,
      date: r.date,
      status: r.status
    };
  });
  return [...tabletRows, ...bRows, ...kRows];
}
function buildLetterHTML({ refNo, letterDate, hospitalName, hospitalLocation, handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, focalPerson, rows, tablets, barcodeRows = [], kitRows = [], items = [] }) {
  const combined = combineHandoverRows({ rows, tablets, barcodeRows, kitRows, items });
  const includedTypeLabels = [
    rows.length > 0 && "Android Tablet Device(s)",
    barcodeRows.length > 0 && "Barcode Roll(s)",
    kitRows.length > 0 && "RDT Kit Box(es)"
  ].filter(Boolean);
  const typesText = includedTypeLabels.length <= 1 ? includedTypeLabels[0] || "Item(s)" : includedTypeLabels.slice(0, -1).join(", ") + " and " + includedTypeLabels[includedTypeLabels.length - 1];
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
  setTimeout(() => URL.revokeObjectURL(url), 2e3);
}
function downloadLetterHTML(html, filename) {
  downloadFile(html, filename, "text/html");
}
function downloadLetterWord(html, filename) {
  const wordHtml = html.replace("<html>", '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">').replace("<head>", '<head>\n<meta name="ProgId" content="Word.Document">\n<meta name="Generator" content="Microsoft Word">');
  downloadFile(wordHtml, filename, "application/msword");
}
function parseImeiPairs(text) {
  return (text || "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean).map((l) => {
    const p = l.split(/[\s,;\t]+/).filter(Boolean);
    return p.length >= 2 ? { from: p[0], to: p[1] } : null;
  }).filter(Boolean);
}
function planImeiChanges(tablets, selectedIds, mode, p) {
  const sel = tablets.filter((t) => selectedIds.has(t.id));
  const pairMap = /* @__PURE__ */ new Map();
  if (mode === "list") parseImeiPairs(p.text).forEach((x) => {
    if (!pairMap.has(x.from)) pairMap.set(x.from, x.to);
  });
  const rows = sel.map((t) => {
    const old = (t.serialNumber || "").trim();
    let next = old, status = "change", note = "";
    if (mode === "prefix") {
      const v = (p.value || "").trim();
      if (!v) status = "idle";
      else if (old.startsWith(v)) {
        status = "skip";
        note = "Already starts with this - skipped";
      } else next = v + old;
    } else if (mode === "suffix") {
      const v = (p.value || "").trim();
      if (!v) status = "idle";
      else if (old.endsWith(v)) {
        status = "skip";
        note = "Already ends with this - skipped";
      } else next = old + v;
    } else if (mode === "replace") {
      const f = p.find || "";
      if (!f) status = "idle";
      else if (!old.includes(f)) {
        status = "skip";
        note = "Text not found in this IMEI";
      } else next = old.split(f).join((p.with || "").trim());
    } else if (mode === "list") {
      if (pairMap.size === 0) status = "idle";
      else if (!pairMap.has(old)) {
        status = "skip";
        note = "Not in your pasted list";
      } else next = (pairMap.get(old) || "").trim();
    }
    if (status === "change" && next === old) {
      status = "skip";
      note = "No change";
    }
    if (status === "change" && !next) {
      status = "error";
      note = "New IMEI would be empty";
    }
    return { id: t.id, old, next, status, note, warn: false };
  });
  const finalOf = new Map(rows.filter((r) => r.status === "change").map((r) => [r.id, r.next]));
  const counts = /* @__PURE__ */ new Map();
  tablets.forEach((t) => {
    const k = normSerial(finalOf.has(t.id) ? finalOf.get(t.id) : t.serialNumber || "");
    if (k) counts.set(k, (counts.get(k) || 0) + 1);
  });
  rows.forEach((r) => {
    if (r.status !== "change") return;
    if ((counts.get(normSerial(r.next)) || 0) > 1) {
      r.status = "error";
      r.note = "Duplicate - this IMEI already exists on another device";
    } else if (!/^\d{15}$/.test(r.next)) r.warn = true;
  });
  const selSerials = new Set(rows.map((r) => r.old));
  const unmatched = mode === "list" ? [...pairMap.keys()].filter((k) => !selSerials.has(k)).length : 0;
  return { rows, unmatched };
}
function BulkImeiModal({ tablets, selectedIds, onApply, onClose }) {
  const [mode, setMode] = useState("prefix");
  const [value, setValue] = useState("");
  const [findText, setFindText] = useState("");
  const [withText, setWithText] = useState("");
  const [listText, setListText] = useState("");
  const { rows, unmatched } = useMemo(
    () => planImeiChanges(tablets, selectedIds, mode, { value, find: findText, with: withText, text: listText }),
    [tablets, selectedIds, mode, value, findText, withText, listText]
  );
  const changes = rows.filter((r) => r.status === "change");
  const skipped = rows.filter((r) => r.status === "skip").length;
  const errors = rows.filter((r) => r.status === "error").length;
  const warns = changes.filter((r) => r.warn).length;
  const idle = rows.length > 0 && rows.every((r) => r.status === "idle");
  const modes = [
    { id: "prefix", label: "Add to start" },
    { id: "suffix", label: "Add to end" },
    { id: "replace", label: "Find & replace" },
    { id: "list", label: "Paste old \u2192 new list" }
  ];
  return /* @__PURE__ */ jsx(Modal, { title: `Update IMEI - ${rows.length} device${rows.length === 1 ? "" : "s"} selected`, onClose, width: "max-w-3xl", children: /* @__PURE__ */ jsxs("div", { className: "flex flex-col gap-4", children: [
    /* @__PURE__ */ jsx("div", { className: "flex flex-wrap gap-1.5", children: modes.map((m) => /* @__PURE__ */ jsx(
      "button",
      {
        type: "button",
        onClick: () => setMode(m.id),
        className: cx("rounded-md border px-3 py-1.5 text-sm font-medium", mode === m.id ? "border-slate-900 bg-slate-900 text-white" : "border-slate-200 bg-white text-slate-600 hover:bg-slate-50"),
        children: m.label
      },
      m.id
    )) }),
    (mode === "prefix" || mode === "suffix") && /* @__PURE__ */ jsx(Field, { label: mode === "prefix" ? "Text to add at the START of every selected IMEI" : "Text to add at the END of every selected IMEI", children: /* @__PURE__ */ jsx(TextInput, { value, onChange: (e) => setValue(e.target.value), placeholder: mode === "prefix" ? "e.g. 8688130" : "e.g. 7", inputMode: "numeric", autoFocus: true }) }),
    mode === "replace" && /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
      /* @__PURE__ */ jsx(Field, { label: "Find (inside the IMEI)", children: /* @__PURE__ */ jsx(TextInput, { value: findText, onChange: (e) => setFindText(e.target.value), placeholder: "e.g. 8688", autoFocus: true }) }),
      /* @__PURE__ */ jsx(Field, { label: "Replace with (can be empty)", children: /* @__PURE__ */ jsx(TextInput, { value: withText, onChange: (e) => setWithText(e.target.value), placeholder: "e.g. 8699" }) })
    ] }),
    mode === "list" && /* @__PURE__ */ jsx(Field, { label: "One pair per line: current IMEI, then new IMEI (space, comma or tab between - works when pasted from two Excel columns)", children: /* @__PURE__ */ jsx(
      "textarea",
      {
        value: listText,
        onChange: (e) => setListText(e.target.value),
        rows: 5,
        placeholder: "12345678  868813012345678\n23456789  868813023456789",
        className: cx(inputCls, "font-mono text-xs")
      }
    ) }),
    /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap gap-2 text-xs", children: [
      /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-emerald-50 px-2.5 py-1 font-medium text-emerald-700", children: [
        changes.length,
        " will change"
      ] }),
      skipped > 0 && /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-slate-100 px-2.5 py-1 font-medium text-slate-600", children: [
        skipped,
        " skipped"
      ] }),
      errors > 0 && /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-red-50 px-2.5 py-1 font-medium text-red-700", children: [
        errors,
        " blocked"
      ] }),
      warns > 0 && /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-amber-50 px-2.5 py-1 font-medium text-amber-700", children: [
        warns,
        " not 15 digits"
      ] }),
      unmatched > 0 && /* @__PURE__ */ jsxs("span", { className: "rounded-full bg-amber-50 px-2.5 py-1 font-medium text-amber-700", children: [
        unmatched,
        " pasted line",
        unmatched === 1 ? "" : "s",
        " matched no selected device"
      ] })
    ] }),
    /* @__PURE__ */ jsx("div", { className: "max-h-72 overflow-auto rounded-md border border-slate-200", children: idle ? /* @__PURE__ */ jsx("p", { className: "p-4 text-sm text-slate-400", children: "Enter a value above to preview the new IMEIs. Nothing is saved until you press Update." }) : /* @__PURE__ */ jsxs("table", { className: "w-full text-sm", children: [
      /* @__PURE__ */ jsx("thead", { className: "sticky top-0 bg-slate-50 text-left text-xs uppercase text-slate-400", children: /* @__PURE__ */ jsxs("tr", { children: [
        /* @__PURE__ */ jsx("th", { className: "py-2 pl-3 pr-2", children: "Current IMEI" }),
        /* @__PURE__ */ jsx("th", { className: "pr-2", children: "New IMEI" }),
        /* @__PURE__ */ jsx("th", { className: "pr-3", children: "Result" })
      ] }) }),
      /* @__PURE__ */ jsx("tbody", { children: rows.map((r) => /* @__PURE__ */ jsxs("tr", { className: "border-t border-slate-100", children: [
        /* @__PURE__ */ jsx("td", { className: "whitespace-nowrap py-1.5 pl-3 pr-2 font-mono text-xs text-slate-600", children: r.old }),
        /* @__PURE__ */ jsx("td", { className: cx("whitespace-nowrap pr-2 font-mono text-xs", r.status === "change" ? "font-semibold text-slate-900" : "text-slate-300"), children: r.status === "change" ? r.next : "-" }),
        /* @__PURE__ */ jsx("td", { className: cx("pr-3 text-xs", r.status === "error" ? "text-red-600" : r.warn ? "text-amber-600" : r.status === "change" ? "text-emerald-600" : "text-slate-400"), children: r.status === "change" ? r.warn ? "Will change (not 15 digits)" : "Will change" : r.note })
      ] }, r.id)) })
    ] }) }),
    /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: "Duplicates are blocked automatically. Each device's history records the old and new IMEI, and saved letters / replacement notes that quote the old IMEI are updated to match." }),
    /* @__PURE__ */ jsxs("div", { className: "flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
      /* @__PURE__ */ jsxs(Btn, { variant: "primary", disabled: changes.length === 0, onClick: () => {
        onApply(changes);
        onClose();
      }, children: [
        /* @__PURE__ */ jsx(Check, { size: 15 }),
        " Update ",
        changes.length,
        " IMEI",
        changes.length === 1 ? "" : "s"
      ] })
    ] })
  ] }) });
}
function HandoverLetterModal({ tablets, hospitals, staff, handoverOfficers = [], initialDeviceIds = [], items = [], stockLevels = [], barcodeRolls = [], onConfirm, onClose }) {
  const [step, setStep] = useState("form");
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
  const [rows, setRows] = useState(
    () => tablets.filter((t) => initialDeviceIds.includes(t.id) && t.status === "In Stock").map((t) => ({ tabletId: t.id, counter: "", date: todayISO(), status: "Working" }))
  );
  const [deviceSearch, setDeviceSearch] = useState("");
  const [barcodeRows, setBarcodeRows] = useState([]);
  const [kitRows, setKitRows] = useState([]);
  const [issuingWarehouseId, setIssuingWarehouseId] = useState(hospitals[0]?.id || "");
  const availableTablets = tablets.filter((t) => t.status === "In Stock");
  const filteredAvailableTablets = availableTablets.filter((t) => matchesQuery(deviceHaystack(t, hospitals, staff), deviceSearch));
  const eligibleStaff = staff.filter((s) => s.hospitalId === hospitalId);
  const hospital = hospitals.find((h) => h.id === hospitalId);
  const isOfficerManual = handingOverOfficerId === "__manual__";
  const selectedOfficer = handoverOfficers.find((o) => o.id === handingOverOfficerId);
  const handingOverName = isOfficerManual ? manualOfficerName : selectedOfficer?.name || "";
  const handingOverDesignation = isOfficerManual ? manualOfficerDesignation : selectedOfficer?.designation || "";
  const isManual = takenOverStaffId === "__manual__";
  const selectedStaff = eligibleStaff.find((s) => s.id === takenOverStaffId);
  const takenOverName = isManual ? manualName : selectedStaff?.name || "";
  const takenOverDesignation = isManual ? manualDesignation : selectedStaff?.designation || "";
  const takenOverContact = isManual ? manualContact : "";
  const rdtKitItems = items.filter((i) => (i.name || "").toLowerCase().includes("rdt"));
  const kitItemOptions = rdtKitItems.length > 0 ? rdtKitItems : items;
  const stockAt = (itemId, whId) => stockLevels.find((s) => s.itemId === itemId && s.hospitalId === whId)?.quantity || 0;
  const toggleDevice = (t) => setRows(
    (prev) => prev.some((r) => r.tabletId === t.id) ? prev.filter((r) => r.tabletId !== t.id) : [...prev, { tabletId: t.id, counter: "", date: letterDate, status: "Working" }]
  );
  const updateRow = (id, patch) => setRows((prev) => prev.map((r) => r.tabletId === id ? { ...r, ...patch } : r));
  const selectAllFiltered = () => setRows((prev) => {
    const existingIds = new Set(prev.map((r) => r.tabletId));
    const toAdd = filteredAvailableTablets.filter((t) => !existingIds.has(t.id)).map((t) => ({ tabletId: t.id, counter: "", date: letterDate, status: "Working" }));
    return [...prev, ...toAdd];
  });
  const clearAllFiltered = () => setRows((prev) => {
    const filteredIds = new Set(filteredAvailableTablets.map((t) => t.id));
    return prev.filter((r) => !filteredIds.has(r.tabletId));
  });
  const addBarcodeRow = () => setBarcodeRows((prev) => [...prev, { serialNumber: "", counter: "", date: letterDate, status: "Working" }]);
  const updateBarcodeRow = (idx, patch) => setBarcodeRows((prev) => prev.map((r, i) => i === idx ? { ...r, ...patch } : r));
  const removeBarcodeRow = (idx) => setBarcodeRows((prev) => prev.filter((_, i) => i !== idx));
  const addKitRow = () => setKitRows((prev) => [...prev, { itemId: kitItemOptions[0]?.id || "", boxes: 1, counter: "", date: letterDate, status: "Working" }]);
  const updateKitRow = (idx, patch) => setKitRows((prev) => prev.map((r, i) => i === idx ? { ...r, ...patch } : r));
  const removeKitRow = (idx) => setKitRows((prev) => prev.filter((_, i) => i !== idx));
  const totalHandoverCount = rows.length + barcodeRows.filter((r) => r.serialNumber.trim()).length + kitRows.filter((r) => r.itemId && r.boxes > 0).length;
  const canPreviewBase = hospitalId && handingOverName.trim() && takenOverName.trim() && totalHandoverCount > 0;
  const rollKeys = barcodeRows.map((r) => normSerial(r.serialNumber)).filter(Boolean);
  const dupRoll = rollKeys.find((s, i) => rollKeys.indexOf(s) !== i);
  const assignedRoll = barcodeRows.find((r) => normSerial(r.serialNumber) && barcodeRolls.some((b) => normSerial(b.serialNumber) === normSerial(r.serialNumber) && b.status === "Assigned"));
  const kitKeys = kitRows.map((r) => r.itemId).filter(Boolean);
  const dupKit = kitKeys.find((s, i) => kitKeys.indexOf(s) !== i);
  const letterDupError = dupRoll ? `Barcode roll ${dupRoll} is entered more than once.` : assignedRoll ? `Barcode roll ${assignedRoll.serialNumber.trim()} is already handed over to a hospital.` : dupKit ? "The same RDT kit item is added twice - use one line and enter the total boxes." : "";
  const canPreview = canPreviewBase && !letterDupError;
  const includedTypeLabels = [
    rows.length > 0 && "Android Tablet Device(s)",
    barcodeRows.filter((r) => r.serialNumber.trim()).length > 0 && "Barcode Roll(s)",
    kitRows.filter((r) => r.itemId && r.boxes > 0).length > 0 && "RDT Kit Box(es)"
  ].filter(Boolean);
  const typesText = includedTypeLabels.length <= 1 ? includedTypeLabels[0] || "Item(s)" : includedTypeLabels.slice(0, -1).join(", ") + " and " + includedTypeLabels[includedTypeLabels.length - 1];
  const subjectText = `Handing-Over of ${numWord(totalHandoverCount)} (${pad2(totalHandoverCount)}) ${typesText} for Data Entry / Screening under "Prime Minister Programme for the Elimination of Hepatitis C Infection".`;
  const committedRef = useRef(false);
  const [committed, setCommitted] = useState(false);
  function commit() {
    if (committedRef.current) return void 0;
    committedRef.current = true;
    setCommitted(true);
    onConfirm({
      refNo,
      letterDate,
      hospitalId,
      handingOverName,
      handingOverDesignation,
      takenOverStaffId: isManual ? null : takenOverStaffId,
      takenOverName,
      takenOverDesignation,
      takenOverContact,
      focalPerson,
      rows,
      barcodeRows: barcodeRows.filter((r) => r.serialNumber.trim()),
      kitRows: kitRows.filter((r) => r.itemId && Number(r.boxes) > 0),
      issuingWarehouseId
    });
    return void 0;
  }
  function handleConfirm() {
    commit();
    onClose();
  }
  return /* @__PURE__ */ jsxs(Modal, { title: step === "form" ? "Generate handover letter" : "Handover letter preview", onClose, width: "max-w-3xl", children: [
    /* @__PURE__ */ jsx("style", { children: `
        @page { size: A4; margin: 15mm; }
        @media print {
          body * { visibility: hidden; }
          .print-area, .print-area * { visibility: visible; }
          .print-area { position: absolute; top: 0; left: 0; width: 100%; padding: 0; margin: 0; border: none !important; box-shadow: none !important; }
          .no-print { display: none !important; }
        }
      ` }),
    step === "form" && /* @__PURE__ */ jsxs("div", { className: "flex flex-col gap-4", children: [
      /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
        /* @__PURE__ */ jsx(Field, { label: "Reference / F. No", children: /* @__PURE__ */ jsx(TextInput, { value: refNo, onChange: (e) => setRefNo(e.target.value), placeholder: "1-2025/26/Hep-C/Proc/" }) }),
        /* @__PURE__ */ jsx(Field, { label: "Letter date", children: /* @__PURE__ */ jsx(TextInput, { type: "date", value: letterDate, onChange: (e) => setLetterDate(e.target.value) }) }),
        /* @__PURE__ */ jsx(Field, { label: "Hospital", required: true, className: "col-span-2", children: /* @__PURE__ */ jsx(Select, { value: hospitalId, onChange: (e) => {
          setHospitalId(e.target.value);
          setTakenOverStaffId("");
        }, children: hospitals.map((h) => /* @__PURE__ */ jsx("option", { value: h.id, children: h.name }, h.id)) }) })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "rounded-md border border-slate-200 p-3", children: [
        /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Handed over by" }),
        /* @__PURE__ */ jsx(Field, { label: "Officer", required: true, children: /* @__PURE__ */ jsxs(Select, { value: handingOverOfficerId, onChange: (e) => setHandingOverOfficerId(e.target.value), children: [
          /* @__PURE__ */ jsx("option", { value: "", children: "Select handing-over officer..." }),
          handoverOfficers.map((o) => /* @__PURE__ */ jsxs("option", { value: o.id, children: [
            o.name,
            " - ",
            o.designation
          ] }, o.id)),
          /* @__PURE__ */ jsx("option", { value: "__manual__", children: "Enter manually..." })
        ] }) }),
        isOfficerManual && /* @__PURE__ */ jsxs("div", { className: "mt-3 grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
          /* @__PURE__ */ jsx(Field, { label: "Name", required: true, children: /* @__PURE__ */ jsx(TextInput, { value: manualOfficerName, onChange: (e) => setManualOfficerName(e.target.value), placeholder: "e.g. Wajahat Ahmed" }) }),
          /* @__PURE__ */ jsx(Field, { label: "Designation", children: /* @__PURE__ */ jsx(TextInput, { value: manualOfficerDesignation, onChange: (e) => setManualOfficerDesignation(e.target.value), placeholder: "e.g. IT / Data Officer" }) })
        ] })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "rounded-md border border-slate-200 p-3", children: [
        /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Taken over by" }),
        /* @__PURE__ */ jsx(Field, { label: "Person", required: true, children: /* @__PURE__ */ jsxs(Select, { value: takenOverStaffId, onChange: (e) => setTakenOverStaffId(e.target.value), children: [
          /* @__PURE__ */ jsx("option", { value: "", children: "Select hospital staff..." }),
          eligibleStaff.map((s) => /* @__PURE__ */ jsxs("option", { value: s.id, children: [
            s.name,
            s.designation ? ` - ${s.designation}` : ""
          ] }, s.id)),
          /* @__PURE__ */ jsx("option", { value: "__manual__", children: "Enter manually..." })
        ] }) }),
        isManual && /* @__PURE__ */ jsxs("div", { className: "mt-3 grid grid-cols-2 gap-3", children: [
          /* @__PURE__ */ jsx(Field, { label: "Name", required: true, children: /* @__PURE__ */ jsx(TextInput, { value: manualName, onChange: (e) => setManualName(e.target.value) }) }),
          /* @__PURE__ */ jsx(Field, { label: "Designation", children: /* @__PURE__ */ jsx(TextInput, { value: manualDesignation, onChange: (e) => setManualDesignation(e.target.value) }) }),
          /* @__PURE__ */ jsx(Field, { label: "Contact No.", className: "col-span-2", children: /* @__PURE__ */ jsx(TextInput, { value: manualContact, onChange: (e) => setManualContact(e.target.value) }) })
        ] })
      ] }),
      /* @__PURE__ */ jsx(Field, { label: "Focal person supervising usage (optional)", children: /* @__PURE__ */ jsx(TextInput, { value: focalPerson, onChange: (e) => setFocalPerson(e.target.value), placeholder: "e.g. Mr. Ihtisham Afzal Khan" }) }),
      /* @__PURE__ */ jsxs("div", { children: [
        /* @__PURE__ */ jsxs("div", { className: "mb-2 flex flex-wrap items-center justify-between gap-2", children: [
          /* @__PURE__ */ jsxs("p", { className: "text-xs font-semibold uppercase text-slate-400", children: [
            "Devices (",
            rows.length,
            ' selected) - only devices currently "In Stock" are shown'
          ] }),
          availableTablets.length > 0 && /* @__PURE__ */ jsxs("div", { className: "flex gap-2", children: [
            /* @__PURE__ */ jsxs("button", { type: "button", onClick: selectAllFiltered, className: "text-xs font-medium text-slate-600 hover:text-slate-900 hover:underline", children: [
              "Select all",
              deviceSearch ? " filtered" : ""
            ] }),
            /* @__PURE__ */ jsx("span", { className: "text-xs text-slate-300", children: "|" }),
            /* @__PURE__ */ jsxs("button", { type: "button", onClick: clearAllFiltered, className: "text-xs font-medium text-slate-600 hover:text-slate-900 hover:underline", children: [
              "Clear",
              deviceSearch ? " filtered" : ""
            ] })
          ] })
        ] }),
        availableTablets.length === 0 ? /* @__PURE__ */ jsx("p", { className: "rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-700", children: 'No devices with status "In Stock". Use "Takeover device" first to bring devices into a warehouse.' }) : /* @__PURE__ */ jsxs(Fragment2, { children: [
          /* @__PURE__ */ jsxs("div", { className: "relative mb-2", children: [
            /* @__PURE__ */ jsx(Search, { size: 14, className: "absolute left-2.5 top-2.5 text-slate-400" }),
            /* @__PURE__ */ jsx(TextInput, { placeholder: "Search by IMEI, hospital, tag, comment...", value: deviceSearch, onChange: (e) => setDeviceSearch(e.target.value), className: "pl-8" })
          ] }),
          filteredAvailableTablets.length === 0 ? /* @__PURE__ */ jsxs("p", { className: "rounded-md bg-slate-50 px-3 py-2 text-xs text-slate-400", children: [
            'No devices match "',
            deviceSearch,
            '".'
          ] }) : /* @__PURE__ */ jsx("div", { className: "flex flex-col gap-2 max-h-72 overflow-y-auto pr-1", children: filteredAvailableTablets.map((t) => {
            const row = rows.find((r) => r.tabletId === t.id);
            const checked = !!row;
            return /* @__PURE__ */ jsxs("div", { className: cx("rounded-md border p-2.5", checked ? "border-slate-900 bg-slate-50" : "border-slate-200"), children: [
              /* @__PURE__ */ jsxs("label", { className: "flex items-center gap-2 text-sm", children: [
                /* @__PURE__ */ jsx("input", { type: "checkbox", checked, onChange: () => toggleDevice(t) }),
                /* @__PURE__ */ jsx("span", { className: "font-medium text-slate-800", children: t.serialNumber }),
                /* @__PURE__ */ jsx("span", { className: "text-xs text-slate-400", children: "IVAS Tablet" })
              ] }),
              checked && /* @__PURE__ */ jsxs("div", { className: "mt-2 grid grid-cols-3 gap-2 pl-6", children: [
                /* @__PURE__ */ jsx(TextInput, { placeholder: "Counter (e.g. OPD Counter - Ground Floor)", value: row.counter, onChange: (e) => updateRow(t.id, { counter: e.target.value }), className: "col-span-3 sm:col-span-1" }),
                /* @__PURE__ */ jsx(TextInput, { type: "date", value: row.date, onChange: (e) => updateRow(t.id, { date: e.target.value }) }),
                /* @__PURE__ */ jsx(TextInput, { placeholder: "Status (e.g. Working)", value: row.status, onChange: (e) => updateRow(t.id, { status: e.target.value }) })
              ] })
            ] }, t.id);
          }) })
        ] })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "rounded-md border border-slate-200 p-3", children: [
        /* @__PURE__ */ jsxs("div", { className: "mb-2 flex items-center justify-between", children: [
          /* @__PURE__ */ jsx("p", { className: "text-xs font-semibold uppercase text-slate-400", children: "Barcode rolls (optional)" }),
          /* @__PURE__ */ jsxs(Btn, { type: "button", className: "py-1 px-2 text-xs", onClick: addBarcodeRow, children: [
            /* @__PURE__ */ jsx(Plus, { size: 13 }),
            " Add roll"
          ] })
        ] }),
        barcodeRows.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: "No barcode rolls added. Only the serial/series number is recorded for these." }) : /* @__PURE__ */ jsx("div", { className: "flex flex-col gap-2", children: barcodeRows.map((row, idx) => /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-[2fr_1fr_1fr_1fr_auto] gap-2 items-center", children: [
          /* @__PURE__ */ jsx(TextInput, { placeholder: "Serial / series number", value: row.serialNumber, onChange: (e) => updateBarcodeRow(idx, { serialNumber: e.target.value }) }),
          /* @__PURE__ */ jsx(TextInput, { placeholder: "Counter", value: row.counter, onChange: (e) => updateBarcodeRow(idx, { counter: e.target.value }) }),
          /* @__PURE__ */ jsx(TextInput, { type: "date", value: row.date, onChange: (e) => updateBarcodeRow(idx, { date: e.target.value }) }),
          /* @__PURE__ */ jsx(TextInput, { placeholder: "Status", value: row.status, onChange: (e) => updateBarcodeRow(idx, { status: e.target.value }) }),
          /* @__PURE__ */ jsx("button", { type: "button", onClick: () => removeBarcodeRow(idx), className: "justify-self-start rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600", children: /* @__PURE__ */ jsx(Trash2, { size: 14 }) })
        ] }, idx)) })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "rounded-md border border-slate-200 p-3", children: [
        /* @__PURE__ */ jsxs("div", { className: "mb-2 flex items-center justify-between", children: [
          /* @__PURE__ */ jsx("p", { className: "text-xs font-semibold uppercase text-slate-400", children: "RDT kit boxes (optional, 30 kits per box)" }),
          /* @__PURE__ */ jsxs(Btn, { type: "button", className: "py-1 px-2 text-xs", disabled: kitItemOptions.length === 0, onClick: addKitRow, children: [
            /* @__PURE__ */ jsx(Plus, { size: 13 }),
            " Add box line"
          ] })
        ] }),
        kitItemOptions.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-amber-600", children: 'No RDT Kit item exists yet in Inventory Items. Add one there first (category "RDT Kits") to hand out boxes here.' }) : /* @__PURE__ */ jsxs(Fragment2, { children: [
          /* @__PURE__ */ jsx(Field, { label: "Issuing warehouse", className: "mb-2", children: /* @__PURE__ */ jsx(Select, { value: issuingWarehouseId, onChange: (e) => setIssuingWarehouseId(e.target.value), children: hospitals.map((h) => /* @__PURE__ */ jsx("option", { value: h.id, children: h.name }, h.id)) }) }),
          kitRows.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: "No RDT kit boxes added yet." }) : /* @__PURE__ */ jsx("div", { className: "flex flex-col gap-2", children: kitRows.map((row, idx) => {
            const stock = stockAt(row.itemId, issuingWarehouseId);
            return /* @__PURE__ */ jsxs("div", { className: "rounded-md bg-slate-50 p-2.5", children: [
              /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-[2fr_1fr_auto] gap-2 items-center", children: [
                /* @__PURE__ */ jsx(Select, { value: row.itemId, onChange: (e) => updateKitRow(idx, { itemId: e.target.value }), children: kitItemOptions.map((it) => /* @__PURE__ */ jsx("option", { value: it.id, children: it.name }, it.id)) }),
                /* @__PURE__ */ jsx(TextInput, { type: "number", min: 1, placeholder: "Boxes", value: row.boxes, onChange: (e) => updateKitRow(idx, { boxes: Number(e.target.value) }) }),
                /* @__PURE__ */ jsx("button", { type: "button", onClick: () => removeKitRow(idx), className: "justify-self-start rounded p-1.5 text-slate-400 hover:bg-red-100 hover:text-red-600", children: /* @__PURE__ */ jsx(Trash2, { size: 14 }) })
              ] }),
              /* @__PURE__ */ jsxs("p", { className: "mt-1 text-xs text-slate-400", children: [
                "Available at issuing warehouse: ",
                stock,
                " box",
                stock === 1 ? "" : "es",
                Number(row.boxes) > stock ? " - not enough stock" : ""
              ] }),
              /* @__PURE__ */ jsxs("div", { className: "mt-2 grid grid-cols-3 gap-2", children: [
                /* @__PURE__ */ jsx(TextInput, { placeholder: "Counter", value: row.counter, onChange: (e) => updateKitRow(idx, { counter: e.target.value }) }),
                /* @__PURE__ */ jsx(TextInput, { type: "date", value: row.date, onChange: (e) => updateKitRow(idx, { date: e.target.value }) }),
                /* @__PURE__ */ jsx(TextInput, { placeholder: "Status", value: row.status, onChange: (e) => updateKitRow(idx, { status: e.target.value }) })
              ] })
            ] }, idx);
          }) })
        ] })
      ] }),
      letterDupError && /* @__PURE__ */ jsx("p", { className: "rounded-md bg-red-50 px-3 py-2 text-xs font-medium text-red-700", children: letterDupError }),
      /* @__PURE__ */ jsxs("div", { className: "flex justify-end gap-2", children: [
        /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
        /* @__PURE__ */ jsxs(Btn, { variant: "primary", disabled: !canPreview, onClick: () => setStep("preview"), children: [
          /* @__PURE__ */ jsx(FileText, { size: 15 }),
          " Preview letter"
        ] })
      ] })
    ] }),
    step === "preview" && /* @__PURE__ */ jsxs("div", { children: [
      /* @__PURE__ */ jsxs("div", { className: "print-area rounded-md border border-slate-300 bg-white p-6 text-[13px] leading-relaxed text-slate-900", style: { fontFamily: "Georgia, 'Times New Roman', serif" }, children: [
        /* @__PURE__ */ jsxs("div", { className: "text-center", children: [
          /* @__PURE__ */ jsx("p", { className: "font-bold", children: "GOVERNMENT OF PAKISTAN" }),
          /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "Ministry of National Health Services, Regulations & Coordination," }),
          /* @__PURE__ */ jsx("p", { children: "3rd Floor Kohsar Block, New Pak Secretariat, Islamabad" }),
          /* @__PURE__ */ jsx("p", { className: "tracking-widest", children: "**********" })
        ] }),
        /* @__PURE__ */ jsxs("div", { className: "mt-4 flex justify-between text-sm", children: [
          /* @__PURE__ */ jsxs("p", { children: [
            "F. No: ",
            refNo || "_______________"
          ] }),
          /* @__PURE__ */ jsxs("p", { children: [
            "Islamabad, the ",
            formatLetterDate(letterDate)
          ] })
        ] }),
        /* @__PURE__ */ jsxs("p", { className: "mt-4", children: [
          /* @__PURE__ */ jsx("span", { className: "font-semibold underline", children: "Subject:" }),
          " ",
          /* @__PURE__ */ jsx("span", { className: "font-semibold underline", children: subjectText })
        ] }),
        /* @__PURE__ */ jsxs("p", { className: "mt-3", children: [
          "I, ",
          /* @__PURE__ */ jsx("b", { children: handingOverName }),
          handingOverDesignation && /* @__PURE__ */ jsxs(Fragment2, { children: [
            ", Designation ",
            /* @__PURE__ */ jsx("b", { children: handingOverDesignation })
          ] }),
          " (Hep-C Elimination Program) is hereby handing over ",
          numWord(totalHandoverCount),
          " (",
          pad2(totalHandoverCount),
          ") ",
          typesText,
          " to ",
          /* @__PURE__ */ jsx("b", { children: takenOverName }),
          " with following details: -"
        ] }),
        /* @__PURE__ */ jsxs("table", { className: "mt-3 w-full border-collapse text-xs", children: [
          /* @__PURE__ */ jsx("thead", { children: /* @__PURE__ */ jsxs("tr", { className: "bg-slate-50", children: [
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "S.#" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Item Description" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Serial No./IMEI No." }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Counter" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Handing over Date" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Status" })
          ] }) }),
          /* @__PURE__ */ jsx("tbody", { children: combineHandoverRows({
            rows,
            tablets,
            barcodeRows: barcodeRows.filter((r) => r.serialNumber.trim()),
            kitRows: kitRows.filter((r) => r.itemId && Number(r.boxes) > 0),
            items
          }).map((r, i) => /* @__PURE__ */ jsxs("tr", { children: [
            /* @__PURE__ */ jsxs("td", { className: "border border-slate-800 p-1.5 text-center", children: [
              i + 1,
              "."
            ] }),
            /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5", children: r.description }),
            /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5", children: r.serial }),
            /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5", children: r.counter }),
            /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5 text-center", children: fmtDate(r.date) }),
            /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5", children: r.status })
          ] }, i)) })
        ] }),
        /* @__PURE__ */ jsxs("p", { className: "mt-3", children: [
          "The above item(s) shall be utilized exclusively for data entry, screening and related activities under the Hepatitis C Elimination Program",
          focalPerson ? /* @__PURE__ */ jsxs(Fragment2, { children: [
            " under the supervision of focal person ",
            /* @__PURE__ */ jsx("b", { children: focalPerson })
          ] }) : "",
          " from ",
          hospital?.name,
          "."
        ] }),
        /* @__PURE__ */ jsxs("div", { className: "mt-10 grid grid-cols-2 gap-6 text-sm", children: [
          /* @__PURE__ */ jsxs("div", { children: [
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "HANDED OVER BY" }),
            /* @__PURE__ */ jsx("div", { className: "mt-11" }),
            /* @__PURE__ */ jsxs("p", { className: "mt-1", children: [
              "Name: ",
              handingOverName
            ] }),
            /* @__PURE__ */ jsxs("p", { children: [
              "Designation: ",
              handingOverDesignation || "-"
            ] }),
            /* @__PURE__ */ jsx("p", { className: "mt-4", children: "On behalf of." }),
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "PM's Hepatitis C Elimination Program" }),
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "Ministry of NHSR&C" })
          ] }),
          /* @__PURE__ */ jsxs("div", { children: [
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "TAKEN OVER BY" }),
            /* @__PURE__ */ jsx("div", { className: "mt-11" }),
            /* @__PURE__ */ jsxs("p", { className: "mt-1", children: [
              "Name: ",
              takenOverName
            ] }),
            /* @__PURE__ */ jsxs("p", { children: [
              "Designation: ",
              takenOverDesignation || "-"
            ] }),
            /* @__PURE__ */ jsxs("p", { children: [
              "Contact No.: ",
              takenOverContact || "-"
            ] }),
            /* @__PURE__ */ jsx("p", { className: "mt-4", children: "On behalf of." }),
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: hospital?.name }),
            hospital?.location && /* @__PURE__ */ jsx("p", { children: hospital.location })
          ] })
        ] })
      ] }),
      committed && /* @__PURE__ */ jsxs("div", { className: "no-print mt-3 rounded-md border border-emerald-200 bg-emerald-50 px-3 py-2 text-sm text-emerald-800", children: [
        "Handover recorded - the devices are now marked Assigned to ",
        hospital?.name || "the hospital",
        " and the letter is saved in the register."
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "no-print mt-4 flex justify-between gap-2", children: [
        /* @__PURE__ */ jsxs(Btn, { disabled: committed, title: committed ? "Handover already recorded - cannot edit" : void 0, onClick: () => setStep("form"), children: [
          /* @__PURE__ */ jsx(ArrowLeft, { size: 15 }),
          " Back to form"
        ] }),
        /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap justify-end gap-2", children: [
          /* @__PURE__ */ jsxs(Btn, { onClick: () => {
            commit();
            window.print();
          }, children: [
            /* @__PURE__ */ jsx(Printer, { size: 15 }),
            " Print"
          ] }),
          /* @__PURE__ */ jsxs(
            Btn,
            {
              onClick: () => commit() || downloadLetterWord(
                buildLetterHTML({ refNo, letterDate, hospitalName: hospital?.name || "", hospitalLocation: hospital?.location || "", handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, focalPerson, rows, tablets, barcodeRows: barcodeRows.filter((r) => r.serialNumber.trim()), kitRows: kitRows.filter((r) => r.itemId && Number(r.boxes) > 0), items }),
                `Handover-Letter-${(refNo || todayISO()).replace(/[^\w-]+/g, "_")}.doc`
              ),
              children: [
                /* @__PURE__ */ jsx(FileText, { size: 15 }),
                " Export Word"
              ]
            }
          ),
          /* @__PURE__ */ jsxs(
            Btn,
            {
              onClick: () => commit() || downloadLetterHTML(
                buildLetterHTML({ refNo, letterDate, hospitalName: hospital?.name || "", hospitalLocation: hospital?.location || "", handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, focalPerson, rows, tablets, barcodeRows: barcodeRows.filter((r) => r.serialNumber.trim()), kitRows: kitRows.filter((r) => r.itemId && Number(r.boxes) > 0), items }),
                `Handover-Letter-${(refNo || todayISO()).replace(/[^\w-]+/g, "_")}.html`
              ),
              children: [
                /* @__PURE__ */ jsx(Download, { size: 15 }),
                " Export PDF"
              ]
            }
          ),
          /* @__PURE__ */ jsxs(Btn, { variant: "primary", onClick: handleConfirm, children: [
            /* @__PURE__ */ jsx(Send, { size: 15 }),
            " ",
            committed ? "Done" : "Confirm handover"
          ] })
        ] })
      ] }),
      /* @__PURE__ */ jsx("p", { className: "no-print mt-2 text-xs text-slate-400", children: `"Print" opens your browser's print dialog directly. If it doesn't respond (some browsers block printing from embedded previews), use "Export PDF" - it downloads a print-ready file; open it and choose "Save as PDF" from its print dialog. "Export Word" downloads an editable .doc file that opens directly in Microsoft Word.` })
    ] })
  ] });
}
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
  const [step, setStep] = useState("form");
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
  const [rows, setRows] = useState([]);
  const [deviceSearch, setDeviceSearch] = useState("");
  const assignedAtHospital = tablets.filter((t) => t.status === "Assigned" && t.currentHospitalId === hospitalId);
  const filteredAssignedAtHospital = assignedAtHospital.filter((t) => matchesQuery(deviceHaystack(t, hospitals, staff), deviceSearch));
  const availableTablets = tablets.filter((t) => t.status === "In Stock");
  const eligibleStaff = staff.filter((s) => s.hospitalId === hospitalId);
  const hospital = hospitals.find((h) => h.id === hospitalId);
  const isOfficerManual = handingOverOfficerId === "__manual__";
  const selectedOfficer = handoverOfficers.find((o) => o.id === handingOverOfficerId);
  const handingOverName = isOfficerManual ? manualOfficerName : selectedOfficer?.name || "";
  const handingOverDesignation = isOfficerManual ? manualOfficerDesignation : selectedOfficer?.designation || "";
  const isManual = takenOverStaffId === "__manual__";
  const selectedStaff = eligibleStaff.find((s) => s.id === takenOverStaffId);
  const takenOverName = isManual ? manualName : selectedStaff?.name || "";
  const takenOverDesignation = isManual ? manualDesignation : selectedStaff?.designation || "";
  const takenOverContact = isManual ? manualContact : "";
  const usedNewIds = rows.map((r) => r.newTabletId).filter(Boolean);
  const toggleOld = (t) => setRows(
    (prev) => prev.some((r) => r.oldTabletId === t.id) ? prev.filter((r) => r.oldTabletId !== t.id) : [...prev, { oldTabletId: t.id, newTabletId: "", reason: "", counter: "", date: letterDate, status: "Working", oldStatus: "Damaged" }]
  );
  const updateRow = (oldId, patch) => setRows((prev) => prev.map((r) => r.oldTabletId === oldId ? { ...r, ...patch } : r));
  const canPreview = hospitalId && handingOverName.trim() && takenOverName.trim() && rows.length > 0 && rows.every((r) => r.newTabletId);
  const subjectText = `Replacement of ${numWord(rows.length)} (${pad2(rows.length)}) Android Tablet Device${rows.length > 1 ? "s" : ""} under "Prime Minister Programme for the Elimination of Hepatitis C Infection".`;
  function handleConfirm() {
    onConfirm({
      refNo,
      letterDate,
      hospitalId,
      handingOverName,
      handingOverDesignation,
      takenOverStaffId: isManual ? null : takenOverStaffId,
      takenOverName,
      takenOverDesignation,
      takenOverContact,
      rows
    });
    onClose();
  }
  return /* @__PURE__ */ jsxs(Modal, { title: step === "form" ? "Generate replacement letter" : "Replacement letter preview", onClose, width: "max-w-3xl", children: [
    /* @__PURE__ */ jsx("style", { children: `
        @page { size: A4; margin: 15mm; }
        @media print {
          body * { visibility: hidden; }
          .print-area, .print-area * { visibility: visible; }
          .print-area { position: absolute; top: 0; left: 0; width: 100%; padding: 0; margin: 0; border: none !important; box-shadow: none !important; }
          .no-print { display: none !important; }
        }
      ` }),
    step === "form" && /* @__PURE__ */ jsxs("div", { className: "flex flex-col gap-4", children: [
      /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
        /* @__PURE__ */ jsx(Field, { label: "Reference / F. No", children: /* @__PURE__ */ jsx(TextInput, { value: refNo, onChange: (e) => setRefNo(e.target.value) }) }),
        /* @__PURE__ */ jsx(Field, { label: "Letter date", children: /* @__PURE__ */ jsx(TextInput, { type: "date", value: letterDate, onChange: (e) => setLetterDate(e.target.value) }) }),
        /* @__PURE__ */ jsx(Field, { label: "Hospital", required: true, className: "col-span-2", children: /* @__PURE__ */ jsx(Select, { value: hospitalId, onChange: (e) => {
          setHospitalId(e.target.value);
          setTakenOverStaffId("");
          setRows([]);
          setDeviceSearch("");
        }, children: hospitals.map((h) => /* @__PURE__ */ jsx("option", { value: h.id, children: h.name }, h.id)) }) })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "rounded-md border border-slate-200 p-3", children: [
        /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Handed over by" }),
        /* @__PURE__ */ jsx(Field, { label: "Officer", required: true, children: /* @__PURE__ */ jsxs(Select, { value: handingOverOfficerId, onChange: (e) => setHandingOverOfficerId(e.target.value), children: [
          /* @__PURE__ */ jsx("option", { value: "", children: "Select handing-over officer..." }),
          handoverOfficers.map((o) => /* @__PURE__ */ jsxs("option", { value: o.id, children: [
            o.name,
            " - ",
            o.designation
          ] }, o.id)),
          /* @__PURE__ */ jsx("option", { value: "__manual__", children: "Enter manually..." })
        ] }) }),
        isOfficerManual && /* @__PURE__ */ jsxs("div", { className: "mt-3 grid grid-cols-1 sm:grid-cols-2 gap-3", children: [
          /* @__PURE__ */ jsx(Field, { label: "Name", required: true, children: /* @__PURE__ */ jsx(TextInput, { value: manualOfficerName, onChange: (e) => setManualOfficerName(e.target.value), placeholder: "e.g. Wajahat Ahmed" }) }),
          /* @__PURE__ */ jsx(Field, { label: "Designation", children: /* @__PURE__ */ jsx(TextInput, { value: manualOfficerDesignation, onChange: (e) => setManualOfficerDesignation(e.target.value), placeholder: "e.g. IT / Data Officer" }) })
        ] })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "rounded-md border border-slate-200 p-3", children: [
        /* @__PURE__ */ jsx("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: "Taken over by (receiving replacement)" }),
        /* @__PURE__ */ jsx(Field, { label: "Person", required: true, children: /* @__PURE__ */ jsxs(Select, { value: takenOverStaffId, onChange: (e) => setTakenOverStaffId(e.target.value), children: [
          /* @__PURE__ */ jsx("option", { value: "", children: "Select hospital staff..." }),
          eligibleStaff.map((s) => /* @__PURE__ */ jsxs("option", { value: s.id, children: [
            s.name,
            s.designation ? ` - ${s.designation}` : ""
          ] }, s.id)),
          /* @__PURE__ */ jsx("option", { value: "__manual__", children: "Enter manually..." })
        ] }) }),
        isManual && /* @__PURE__ */ jsxs("div", { className: "mt-3 grid grid-cols-2 gap-3", children: [
          /* @__PURE__ */ jsx(Field, { label: "Name", required: true, children: /* @__PURE__ */ jsx(TextInput, { value: manualName, onChange: (e) => setManualName(e.target.value) }) }),
          /* @__PURE__ */ jsx(Field, { label: "Designation", children: /* @__PURE__ */ jsx(TextInput, { value: manualDesignation, onChange: (e) => setManualDesignation(e.target.value) }) }),
          /* @__PURE__ */ jsx(Field, { label: "Contact No.", className: "col-span-2", children: /* @__PURE__ */ jsx(TextInput, { value: manualContact, onChange: (e) => setManualContact(e.target.value) }) })
        ] })
      ] }),
      /* @__PURE__ */ jsxs("div", { children: [
        /* @__PURE__ */ jsxs("p", { className: "mb-2 text-xs font-semibold uppercase text-slate-400", children: [
          "Devices to replace (",
          rows.length,
          " selected) - devices currently Assigned at this hospital"
        ] }),
        !hospitalId ? /* @__PURE__ */ jsx("p", { className: "text-xs text-slate-400", children: "Select a hospital first." }) : assignedAtHospital.length === 0 ? /* @__PURE__ */ jsx("p", { className: "rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-700", children: "No devices are currently Assigned at this hospital." }) : /* @__PURE__ */ jsxs(Fragment2, { children: [
          /* @__PURE__ */ jsxs("div", { className: "relative mb-2", children: [
            /* @__PURE__ */ jsx(Search, { size: 14, className: "absolute left-2.5 top-2.5 text-slate-400" }),
            /* @__PURE__ */ jsx(TextInput, { placeholder: "Search by IMEI, hospital, tag, comment...", value: deviceSearch, onChange: (e) => setDeviceSearch(e.target.value), className: "pl-8" })
          ] }),
          filteredAssignedAtHospital.length === 0 ? /* @__PURE__ */ jsxs("p", { className: "rounded-md bg-slate-50 px-3 py-2 text-xs text-slate-400", children: [
            'No devices match "',
            deviceSearch,
            '".'
          ] }) : /* @__PURE__ */ jsx("div", { className: "flex flex-col gap-2 max-h-80 overflow-y-auto pr-1", children: filteredAssignedAtHospital.map((t) => {
            const row = rows.find((r) => r.oldTabletId === t.id);
            const checked = !!row;
            const newOptions = availableTablets.filter((nt) => nt.id === row?.newTabletId || !usedNewIds.includes(nt.id));
            return /* @__PURE__ */ jsxs("div", { className: cx("rounded-md border p-2.5", checked ? "border-slate-900 bg-slate-50" : "border-slate-200"), children: [
              /* @__PURE__ */ jsxs("label", { className: "flex items-center gap-2 text-sm", children: [
                /* @__PURE__ */ jsx("input", { type: "checkbox", checked, onChange: () => toggleOld(t) }),
                /* @__PURE__ */ jsx("span", { className: "font-medium text-slate-800", children: t.serialNumber }),
                /* @__PURE__ */ jsx("span", { className: "text-xs text-slate-400", children: "IVAS Tablet (old device)" })
              ] }),
              checked && /* @__PURE__ */ jsxs("div", { className: "mt-2 flex flex-col gap-2 pl-6", children: [
                /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 sm:grid-cols-2 gap-2", children: [
                  /* @__PURE__ */ jsx(Field, { label: "Replacement device", required: true, children: newOptions.length === 0 ? /* @__PURE__ */ jsx("p", { className: "text-xs text-amber-600", children: 'No available "In Stock" devices left. Takeover a device first.' }) : /* @__PURE__ */ jsxs(Select, { value: row.newTabletId, onChange: (e) => updateRow(t.id, { newTabletId: e.target.value }), children: [
                    /* @__PURE__ */ jsx("option", { value: "", children: "Select new device..." }),
                    newOptions.map((nt) => /* @__PURE__ */ jsx("option", { value: nt.id, children: nt.serialNumber }, nt.id))
                  ] }) }),
                  /* @__PURE__ */ jsx(Field, { label: "Old device becomes", children: /* @__PURE__ */ jsx(Select, { value: row.oldStatus, onChange: (e) => updateRow(t.id, { oldStatus: e.target.value }), children: TABLET_STATUSES.filter((s) => s !== "Assigned").map((s) => /* @__PURE__ */ jsx("option", { value: s, children: s }, s)) }) })
                ] }),
                /* @__PURE__ */ jsx(TextInput, { placeholder: "Reason for replacement (e.g. screen damage, malfunction)", value: row.reason, onChange: (e) => updateRow(t.id, { reason: e.target.value }) }),
                /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-3 gap-2", children: [
                  /* @__PURE__ */ jsx(TextInput, { placeholder: "Counter", value: row.counter, onChange: (e) => updateRow(t.id, { counter: e.target.value }), className: "col-span-1" }),
                  /* @__PURE__ */ jsx(TextInput, { type: "date", value: row.date, onChange: (e) => updateRow(t.id, { date: e.target.value }) }),
                  /* @__PURE__ */ jsx(TextInput, { placeholder: "Status", value: row.status, onChange: (e) => updateRow(t.id, { status: e.target.value }) })
                ] })
              ] })
            ] }, t.id);
          }) })
        ] })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "flex justify-end gap-2", children: [
        /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
        /* @__PURE__ */ jsxs(Btn, { variant: "primary", disabled: !canPreview, onClick: () => setStep("preview"), children: [
          /* @__PURE__ */ jsx(FileText, { size: 15 }),
          " Preview letter"
        ] })
      ] })
    ] }),
    step === "preview" && /* @__PURE__ */ jsxs("div", { children: [
      /* @__PURE__ */ jsxs("div", { className: "print-area rounded-md border border-slate-300 bg-white p-6 text-[13px] leading-relaxed text-slate-900", style: { fontFamily: "Georgia, 'Times New Roman', serif" }, children: [
        /* @__PURE__ */ jsxs("div", { className: "text-center", children: [
          /* @__PURE__ */ jsx("p", { className: "font-bold", children: "GOVERNMENT OF PAKISTAN" }),
          /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "Ministry of National Health Services, Regulations & Coordination," }),
          /* @__PURE__ */ jsx("p", { children: "3rd Floor Kohsar Block, New Pak Secretariat, Islamabad" }),
          /* @__PURE__ */ jsx("p", { className: "tracking-widest", children: "**********" })
        ] }),
        /* @__PURE__ */ jsxs("div", { className: "mt-4 flex justify-between text-sm", children: [
          /* @__PURE__ */ jsxs("p", { children: [
            "F. No: ",
            refNo || "_______________"
          ] }),
          /* @__PURE__ */ jsxs("p", { children: [
            "Islamabad, the ",
            formatLetterDate(letterDate)
          ] })
        ] }),
        /* @__PURE__ */ jsxs("p", { className: "mt-4", children: [
          /* @__PURE__ */ jsx("span", { className: "font-semibold underline", children: "Subject:" }),
          " ",
          /* @__PURE__ */ jsx("span", { className: "font-semibold underline", children: subjectText })
        ] }),
        /* @__PURE__ */ jsxs("p", { className: "mt-3", children: [
          "I, ",
          /* @__PURE__ */ jsx("b", { children: handingOverName }),
          handingOverDesignation && /* @__PURE__ */ jsxs(Fragment2, { children: [
            ", Designation ",
            /* @__PURE__ */ jsx("b", { children: handingOverDesignation })
          ] }),
          " (Hep-C Elimination Program) am hereby replacing the following faulty/damaged device(s) at ",
          /* @__PURE__ */ jsx("b", { children: hospital?.name }),
          " and handing over the replacement device(s) to ",
          /* @__PURE__ */ jsx("b", { children: takenOverName }),
          " with following details: -"
        ] }),
        /* @__PURE__ */ jsxs("table", { className: "mt-3 w-full border-collapse text-xs", children: [
          /* @__PURE__ */ jsx("thead", { children: /* @__PURE__ */ jsxs("tr", { className: "bg-slate-50", children: [
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "S.#" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Old Device IMEI (Returned)" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "New Device IMEI (Issued)" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Reason for Replacement" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Counter" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Replacement Date" }),
            /* @__PURE__ */ jsx("th", { className: "border border-slate-800 p-1.5", children: "Status" })
          ] }) }),
          /* @__PURE__ */ jsx("tbody", { children: rows.map((r, i) => {
            const oldT = tablets.find((x) => x.id === r.oldTabletId);
            const newT = tablets.find((x) => x.id === r.newTabletId);
            return /* @__PURE__ */ jsxs("tr", { children: [
              /* @__PURE__ */ jsxs("td", { className: "border border-slate-800 p-1.5 text-center", children: [
                i + 1,
                "."
              ] }),
              /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5", children: oldT?.serialNumber }),
              /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5", children: newT?.serialNumber }),
              /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5", children: r.reason }),
              /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5", children: r.counter }),
              /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5 text-center", children: fmtDate(r.date) }),
              /* @__PURE__ */ jsx("td", { className: "border border-slate-800 p-1.5", children: r.status })
            ] }, r.oldTabletId);
          }) })
        ] }),
        /* @__PURE__ */ jsxs("p", { className: "mt-3", children: [
          "The replacement device(s) shall be utilized exclusively for data entry of citizens/individuals related to Hepatitis C screening, testing, and treatment at ",
          hospital?.name,
          ". The returned/faulty device(s) shall be taken back into program custody for inspection and repair."
        ] }),
        /* @__PURE__ */ jsxs("div", { className: "mt-10 grid grid-cols-2 gap-6 text-sm", children: [
          /* @__PURE__ */ jsxs("div", { children: [
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "HANDED OVER BY" }),
            /* @__PURE__ */ jsx("div", { className: "mt-11" }),
            /* @__PURE__ */ jsxs("p", { className: "mt-1", children: [
              "Name: ",
              handingOverName
            ] }),
            /* @__PURE__ */ jsxs("p", { children: [
              "Designation: ",
              handingOverDesignation || "-"
            ] }),
            /* @__PURE__ */ jsx("p", { className: "mt-4", children: "On behalf of." }),
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "PM's Hepatitis C Elimination Program" }),
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "Ministry of NHSR&C" })
          ] }),
          /* @__PURE__ */ jsxs("div", { children: [
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: "TAKEN OVER BY" }),
            /* @__PURE__ */ jsx("div", { className: "mt-11" }),
            /* @__PURE__ */ jsxs("p", { className: "mt-1", children: [
              "Name: ",
              takenOverName
            ] }),
            /* @__PURE__ */ jsxs("p", { children: [
              "Designation: ",
              takenOverDesignation || "-"
            ] }),
            /* @__PURE__ */ jsxs("p", { children: [
              "Contact No.: ",
              takenOverContact || "-"
            ] }),
            /* @__PURE__ */ jsx("p", { className: "mt-4", children: "On behalf of." }),
            /* @__PURE__ */ jsx("p", { className: "font-semibold", children: hospital?.name }),
            hospital?.location && /* @__PURE__ */ jsx("p", { children: hospital.location })
          ] })
        ] })
      ] }),
      /* @__PURE__ */ jsxs("div", { className: "no-print mt-4 flex justify-between gap-2", children: [
        /* @__PURE__ */ jsxs(Btn, { onClick: () => setStep("form"), children: [
          /* @__PURE__ */ jsx(ArrowLeft, { size: 15 }),
          " Back to form"
        ] }),
        /* @__PURE__ */ jsxs("div", { className: "flex flex-wrap justify-end gap-2", children: [
          /* @__PURE__ */ jsxs(Btn, { onClick: () => window.print(), children: [
            /* @__PURE__ */ jsx(Printer, { size: 15 }),
            " Print"
          ] }),
          /* @__PURE__ */ jsxs(
            Btn,
            {
              onClick: () => downloadLetterWord(
                buildReplacementLetterHTML({ refNo, letterDate, hospitalName: hospital?.name || "", hospitalLocation: hospital?.location || "", handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, rows, tablets }),
                `Replacement-Letter-${(refNo || todayISO()).replace(/[^\w-]+/g, "_")}.doc`
              ),
              children: [
                /* @__PURE__ */ jsx(FileText, { size: 15 }),
                " Export Word"
              ]
            }
          ),
          /* @__PURE__ */ jsxs(
            Btn,
            {
              onClick: () => downloadLetterHTML(
                buildReplacementLetterHTML({ refNo, letterDate, hospitalName: hospital?.name || "", hospitalLocation: hospital?.location || "", handingOverName, handingOverDesignation, takenOverName, takenOverDesignation, takenOverContact, rows, tablets }),
                `Replacement-Letter-${(refNo || todayISO()).replace(/[^\w-]+/g, "_")}.html`
              ),
              children: [
                /* @__PURE__ */ jsx(Download, { size: 15 }),
                " Export PDF"
              ]
            }
          ),
          /* @__PURE__ */ jsxs(Btn, { variant: "primary", onClick: handleConfirm, children: [
            /* @__PURE__ */ jsx(Send, { size: 15 }),
            " Confirm replacement"
          ] })
        ] })
      ] }),
      /* @__PURE__ */ jsx("p", { className: "no-print mt-2 text-xs text-slate-400", children: `"Print" opens your browser's print dialog directly. If it doesn't respond, use "Export PDF" - it downloads a print-ready file; open it and choose "Save as PDF". "Export Word" downloads an editable .doc file that opens directly in Microsoft Word.` })
    ] })
  ] });
}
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
      return { ...prev, staff: exists ? prev.staff.map((x) => x.id === s.id ? s : x) : [...prev.staff, s] };
    });
    setShowForm(false);
    setEditing(null);
  }
  function remove(id) {
    update((prev) => ({ ...prev, staff: prev.staff.filter((x) => x.id !== id) }));
  }
  const actions = (s) => /* @__PURE__ */ jsxs("div", { className: "flex justify-end gap-1", children: [
    /* @__PURE__ */ jsx("button", { title: "Edit", className: "rounded p-2 text-slate-400 hover:bg-slate-200 hover:text-slate-700", onClick: () => {
      setEditing(s);
      setShowForm(true);
    }, children: /* @__PURE__ */ jsx(Pencil, { size: 15 }) }),
    /* @__PURE__ */ jsx("button", { title: "Delete", className: "rounded p-2 text-slate-400 hover:bg-red-100 hover:text-red-600", onClick: () => setConfirmDeleteId(s.id), children: /* @__PURE__ */ jsx(Trash2, { size: 15 }) })
  ] });
  return /* @__PURE__ */ jsxs("div", { children: [
    /* @__PURE__ */ jsx(Toolbar, { title: "Hospital staff", subtitle: "Directory of staff eligible for tablet and asset assignment. Form fields are configurable in Admin Settings.", search, setSearch, children: /* @__PURE__ */ jsxs(Btn, { variant: "primary", onClick: () => {
      setEditing(null);
      setShowForm(true);
    }, children: [
      /* @__PURE__ */ jsx(Plus, { size: 15 }),
      " Add staff"
    ] }) }),
    data.staff.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: Users, title: "No staff registered yet" }) : filtered.length === 0 ? /* @__PURE__ */ jsx(EmptyState, { icon: Search, title: "No staff match your search" }) : /* @__PURE__ */ jsxs(Fragment2, { children: [
      /* @__PURE__ */ jsx("div", { className: "hidden md:block overflow-x-auto rounded-lg border border-slate-200 bg-white", children: /* @__PURE__ */ jsxs("table", { className: "w-full text-sm", children: [
        /* @__PURE__ */ jsx("thead", { className: "bg-slate-50 text-left text-xs uppercase text-slate-400", children: /* @__PURE__ */ jsxs("tr", { children: [
          cols.map((f, i) => /* @__PURE__ */ jsx("th", { className: cx("py-2.5", i === 0 && "pl-4"), children: f.label }, f.id)),
          /* @__PURE__ */ jsx("th", { className: "text-right pr-4", children: "Actions" })
        ] }) }),
        /* @__PURE__ */ jsx("tbody", { children: filtered.map((s) => /* @__PURE__ */ jsxs("tr", { className: "border-t border-slate-100 hover:bg-slate-50", children: [
          cols.map((f, i) => /* @__PURE__ */ jsx("td", { className: cx("py-2.5", i === 0 ? "pl-4 font-medium text-slate-700" : "text-slate-600"), children: fieldDisplay(f, s, data) }, f.id)),
          /* @__PURE__ */ jsx("td", { className: "pr-4", children: actions(s) })
        ] }, s.id)) })
      ] }) }),
      /* @__PURE__ */ jsx("div", { className: "flex flex-col gap-3 md:hidden", children: filtered.map((s) => /* @__PURE__ */ jsxs("div", { className: "rounded-lg border border-slate-200 bg-white p-3", children: [
        /* @__PURE__ */ jsxs("div", { className: "flex items-start justify-between gap-2", children: [
          /* @__PURE__ */ jsx("p", { className: "font-medium text-slate-800", children: cols[0] ? fieldDisplay(cols[0], s, data) : s.name }),
          actions(s)
        ] }),
        /* @__PURE__ */ jsx("dl", { className: "mt-1 grid grid-cols-[auto_1fr] gap-x-3 gap-y-0.5 text-xs", children: cols.slice(1).map((f) => /* @__PURE__ */ jsxs(Fragment, { children: [
          /* @__PURE__ */ jsx("dt", { className: "text-slate-400", children: f.label }),
          /* @__PURE__ */ jsx("dd", { className: "break-words text-slate-700", children: fieldDisplay(f, s, data) })
        ] }, f.id)) })
      ] }, s.id)) })
    ] }),
    showForm && /* @__PURE__ */ jsx(StaffFormModal, { staff: editing, data, onSave: save, onClose: () => {
      setShowForm(false);
      setEditing(null);
    } }),
    confirmDeleteId && /* @__PURE__ */ jsx(
      ConfirmDialog,
      {
        message: "Delete this staff member? This cannot be undone.",
        onCancel: () => setConfirmDeleteId(null),
        onConfirm: () => {
          remove(confirmDeleteId);
          setConfirmDeleteId(null);
        }
      }
    )
  ] });
}
function StaffFormModal({ staff, data, onSave, onClose }) {
  const fields = data.staffFields || [];
  const [form, setForm] = useState(() => initialRecord(fields, data, staff || { id: uid("staff") }));
  const errors = dupErrors(fields, form, data.staff, "staff");
  return /* @__PURE__ */ jsxs(Modal, { title: staff ? "Edit staff member" : "Add staff member", onClose, children: [
    /* @__PURE__ */ jsx(DynamicFields, { fields, form, setForm, data, errors }),
    /* @__PURE__ */ jsxs("div", { className: "mt-5 flex justify-end gap-2", children: [
      /* @__PURE__ */ jsx(Btn, { onClick: onClose, children: "Cancel" }),
      /* @__PURE__ */ jsx(Btn, { variant: "primary", disabled: missingRequired(fields, form) || Object.keys(errors).length > 0, onClick: () => onSave(form), children: "Save staff member" })
    ] })
  ] });
}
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
  return /* @__PURE__ */ jsxs("div", { children: [
    /* @__PURE__ */ jsx(Toolbar, { title: "Admin settings", subtitle: "Configure master data used across the system - no code changes required." }),
    /* @__PURE__ */ jsxs("div", { className: "grid grid-cols-1 gap-4 md:grid-cols-2", children: [
      /* @__PURE__ */ jsx(
        ConfigList,
        {
          label: "Inventory categories",
          items: data.categories,
          extraFields: {
            initial: { name: "", group: "" },
            valid: (d) => d.name.trim(),
            display: (c) => `${c.name}${c.group ? ` (${c.group})` : ""}`,
            render: (d, setD) => /* @__PURE__ */ jsxs("div", { className: "flex flex-1 gap-2", children: [
              /* @__PURE__ */ jsx(TextInput, { placeholder: "Category name", value: d.name, onChange: (e) => setD({ ...d, name: e.target.value }) }),
              /* @__PURE__ */ jsx(TextInput, { placeholder: "Group (optional)", value: d.group, onChange: (e) => setD({ ...d, group: e.target.value }) })
            ] })
          },
          onAdd: (d) => {
            const id = uid("cat");
            setCategories([{ id, ...d }, ...data.categories]);
            return id;
          },
          onEdit: (id, d) => setCategories(data.categories.map((c) => c.id === id ? { ...c, ...d } : c)),
          onDelete: (id) => setCategories(data.categories.filter((c) => c.id !== id))
        }
      ),
      /* @__PURE__ */ jsx(
        ConfigList,
        {
          label: "Units of measure",
          items: data.units,
          onAdd: (v) => setUnits([v, ...data.units]),
          onEdit: (id, v) => setUnits(data.units.map((u) => u === id ? v : u)),
          onDelete: (id) => setUnits(data.units.filter((u) => u !== id))
        }
      ),
      /* @__PURE__ */ jsx(
        ConfigList,
        {
          label: "Staff designations",
          items: data.designations,
          onAdd: (v) => setDesignations([v, ...data.designations]),
          onEdit: (id, v) => setDesignations(data.designations.map((d) => d === id ? v : d)),
          onDelete: (id) => setDesignations(data.designations.filter((d) => d !== id))
        }
      ),
      /* @__PURE__ */ jsx(
        ConfigList,
        {
          label: "Departments",
          items: data.departments,
          onAdd: (v) => setDepartments([v, ...data.departments]),
          onEdit: (id, v) => setDepartments(data.departments.map((d) => d === id ? v : d)),
          onDelete: (id) => setDepartments(data.departments.filter((d) => d !== id))
        }
      ),
      /* @__PURE__ */ jsx(
        ConfigList,
        {
          label: "Device handover / takeover sources",
          items: data.sources,
          onAdd: (v) => setSources([v, ...data.sources]),
          onEdit: (id, v) => setSources(data.sources.map((s) => s === id ? v : s)),
          onDelete: (id) => setSources(data.sources.filter((s) => s !== id))
        }
      ),
      /* @__PURE__ */ jsx(
        ConfigList,
        {
          label: "Handing-over officers",
          items: data.handoverOfficers,
          extraFields: {
            initial: { name: "", designation: "" },
            valid: (d) => d.name.trim(),
            display: (o) => `${o.name}${o.designation ? ` (${o.designation})` : ""}`,
            render: (d, setD) => /* @__PURE__ */ jsxs("div", { className: "flex flex-1 gap-2", children: [
              /* @__PURE__ */ jsx(TextInput, { placeholder: "Name", value: d.name, onChange: (e) => setD({ ...d, name: e.target.value }) }),
              /* @__PURE__ */ jsx(TextInput, { placeholder: "Designation", value: d.designation, onChange: (e) => setD({ ...d, designation: e.target.value }) })
            ] })
          },
          onAdd: (d) => {
            const id = uid("off");
            setHandoverOfficers([{ id, ...d }, ...data.handoverOfficers]);
            return id;
          },
          onEdit: (id, d) => setHandoverOfficers(data.handoverOfficers.map((o) => o.id === id ? { ...o, ...d } : o)),
          onDelete: (id) => setHandoverOfficers(data.handoverOfficers.filter((o) => o.id !== id))
        }
      ),
      /* @__PURE__ */ jsx(
        ConfigList,
        {
          label: "Hospital / warehouse types",
          items: data.warehouseTypes || [],
          onAdd: (v) => setWarehouseTypes([...data.warehouseTypes || [], v]),
          onEdit: (id, v) => update((prev) => ({ ...prev, warehouseTypes: prev.warehouseTypes.map((x) => x === id ? v : x), hospitals: prev.hospitals.map((h) => h.type === id ? { ...h, type: v } : h) })),
          onDelete: (id) => setWarehouseTypes((data.warehouseTypes || []).filter((x) => x !== id))
        }
      )
    ] }),
    /* @__PURE__ */ jsxs("div", { className: "mt-4 flex flex-col gap-4", children: [
      /* @__PURE__ */ jsx(
        FieldBuilder,
        {
          title: "Staff form fields",
          description: "Add, rename, reorder or remove the fields shown when adding staff (e.g. phone number). Name and Hospital are core fields.",
          fields: data.staffFields || [],
          onChange: setStaffFields,
          sources: ["designations", "departments", "hospitals", "warehouseTypes", "custom"]
        }
      ),
      /* @__PURE__ */ jsx(
        FieldBuilder,
        {
          title: "Hospital / warehouse form fields",
          description: "Choose which details are collected for each hospital or warehouse.",
          fields: data.hospitalFields || [],
          onChange: setHospitalFields,
          sources: ["warehouseTypes", "designations", "departments", "custom"]
        }
      )
    ] }),
    /* @__PURE__ */ jsx("p", { className: "mt-4 text-xs text-slate-400", children: "Staff designations, departments and hospital types are lists above; the form field builders decide where they appear." })
  ] });
}

// src/entry.jsx
import { jsx as jsx2 } from "react/jsx-runtime";
createRoot(document.getElementById("root")).render(/* @__PURE__ */ jsx2(App, {}));
