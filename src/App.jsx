import React, { useState, useEffect, useMemo, useRef, useCallback } from "react";
import {
  Plus, AlertTriangle, CheckCircle2, Clock, Upload, FileText, Trash2, X,
  Search, ChevronRight, ShieldCheck, CalendarClock, Settings as SettingsIcon,
  Download, Pencil, ArrowLeft, FolderOpen, Loader2, FileSpreadsheet
} from "lucide-react";
import * as XLSX from "xlsx";
import { supabase, DOCS_BUCKET } from "./supabaseClient";

const DAY_MS = 24 * 60 * 60 * 1000;
const INK = "#1F3864";
const MAX_FILE_BYTES = 50 * 1024 * 1024; // Supabase's typical default cap; raise in Supabase Storage settings if you need more

// ---------- date helpers (unchanged from the original) ----------
function todayISO() {
  const d = new Date();
  d.setHours(0, 0, 0, 0);
  return d.toISOString().slice(0, 10);
}
function daysUntil(dateStr) {
  if (!dateStr) return null;
  const d = new Date(dateStr + "T00:00:00");
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  return Math.round((d - today) / DAY_MS);
}
function addYears(dateStr, years) {
  const d = new Date(dateStr + "T00:00:00");
  d.setFullYear(d.getFullYear() + years);
  return d.toISOString().slice(0, 10);
}
function fmt(dateStr) {
  if (!dateStr) return "—";
  const d = new Date(dateStr + "T00:00:00");
  return d.toLocaleDateString("en-IE", { day: "2-digit", month: "short", year: "numeric" });
}
function fmtDateTime(iso) {
  if (!iso) return "—";
  return new Date(iso).toLocaleDateString("en-IE", { day: "2-digit", month: "short", year: "numeric" });
}
function uid() {
  return Math.random().toString(36).slice(2, 10) + Date.now().toString(36);
}
function humanSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

// ---------- status logic (unchanged from the original) ----------
function getIdStatus(client, settings) {
  if (!client.idExpiry) return { label: "ID not yet collected", tone: "danger", days: -Infinity };
  const days = daysUntil(client.idExpiry);
  if (days < 0) return { label: `Expired ${fmt(client.idExpiry)}`, tone: "danger", days };
  if (days <= settings.idReminderDays) return { label: `Renew by ${fmt(client.idExpiry)}`, tone: "warning", days };
  return { label: `Valid until ${fmt(client.idExpiry)}`, tone: "ok", days };
}
function getRiskStatus(client, settings) {
  if (!client.lastRiskAssessment) return { label: "Never assessed", tone: "danger", days: -Infinity, nextDue: null };
  const nextDue = addYears(client.lastRiskAssessment, 1);
  const days = daysUntil(nextDue);
  if (days < 0) return { label: `Overdue since ${fmt(nextDue)}`, tone: "danger", days, nextDue };
  if (days <= settings.riskReminderDays) return { label: `Due ${fmt(nextDue)}`, tone: "warning", days, nextDue };
  return { label: `Next due ${fmt(nextDue)}`, tone: "ok", days, nextDue };
}
const TONE_RANK = { danger: 0, warning: 1, neutral: 2, ok: 3 };
const toneStyles = {
  danger: { bg: "#FDECEC", text: "#B42318", dot: "#E11D48", border: "#F3B4B4" },
  warning: { bg: "#FEF6E7", text: "#92640A", dot: "#D8A013", border: "#F2D89B" },
  ok: { bg: "#EBF5EE", text: "#1E6B44", dot: "#2E9160", border: "#BEE0CC" },
  neutral: { bg: "#F1F2F4", text: "#5B6472", dot: "#98A2B3", border: "#DDE1E6" },
};
function StatusPill({ status, icon }) {
  const s = toneStyles[status.tone];
  const Icon = icon || (status.tone === "danger" ? AlertTriangle : status.tone === "warning" ? Clock : status.tone === "ok" ? CheckCircle2 : FolderOpen);
  return (
    <span style={{ background: s.bg, color: s.text, border: `1px solid ${s.border}` }}
      className="inline-flex items-center gap-1.5 rounded-full px-2.5 py-1 text-xs font-medium whitespace-nowrap">
      <Icon size={13} strokeWidth={2.5} />
      {status.label}
    </span>
  );
}

// ---------- DB row <-> app object mapping ----------
function rowToClient(row) {
  return {
    id: row.id,
    code: row.code || "",
    name: row.name,
    entityType: row.entity_type || "",
    idType: row.id_type || "Passport",
    idNumber: row.id_number || "",
    idExpiry: row.id_expiry || "",
    lastRiskAssessment: row.last_risk_assessment || "",
    riskRating: row.risk_rating || "",
    notes: row.notes || "",
    createdAt: row.created_at,
  };
}
function clientToRow(c) {
  return {
    code: c.code || "",
    name: c.name,
    entity_type: c.entityType || "",
    id_type: c.idType || "Passport",
    id_number: c.idNumber || "",
    id_expiry: c.idExpiry || null,
    last_risk_assessment: c.lastRiskAssessment || null,
    risk_rating: c.riskRating || "",
    notes: c.notes || "",
  };
}
function rowToSettings(row) {
  return { idReminderDays: row.id_reminder_days, riskReminderDays: row.risk_reminder_days };
}
function rowToDoc(row) {
  return { id: row.id, name: row.name, mimeType: row.mime_type, storagePath: row.storage_path, size: row.size, uploadedAt: row.uploaded_at };
}

const DEFAULT_SETTINGS = { idReminderDays: 90, riskReminderDays: 60 };
const EMPTY_FORM = {
  code: "", name: "", entityType: "Individual", idType: "Passport", idNumber: "",
  idExpiry: "", lastRiskAssessment: "", neverAssessed: false, riskRating: "", notes: "",
};

export default function App() {
  const [loaded, setLoaded] = useState(false);
  const [saving, setSaving] = useState(false);
  const [clients, setClients] = useState([]);
  const [settings, setSettings] = useState(DEFAULT_SETTINGS);
  const [error, setError] = useState("");
  const [formError, setFormError] = useState("");
  const [importSummary, setImportSummary] = useState("");
  const [importing, setImporting] = useState(false);
  const importInputRef = useRef(null);

  const [view, setView] = useState("dashboard");
  const [activeId, setActiveId] = useState(null);
  const [filter, setFilter] = useState("attention");
  const [query, setQuery] = useState("");
  const [showAdd, setShowAdd] = useState(false);
  const [showEdit, setShowEdit] = useState(false);
  const [showSettings, setShowSettings] = useState(false);
  const [confirmDeleteId, setConfirmDeleteId] = useState(null);
  const [form, setForm] = useState(EMPTY_FORM);

  const [activeDocs, setActiveDocs] = useState([]);
  const [docsLoading, setDocsLoading] = useState(false);
  const [uploading, setUploading] = useState(false);

  // ---------- initial load ----------
  useEffect(() => {
    (async () => {
      try {
        const { data: clientRows, error: cErr } = await supabase.from("clients").select("*").order("name");
        if (cErr) throw cErr;
        setClients((clientRows || []).map(rowToClient));

        const { data: settingsRow, error: sErr } = await supabase.from("settings").select("*").eq("id", 1).single();
        if (!sErr && settingsRow) setSettings(rowToSettings(settingsRow));
      } catch (e) {
        setError("Couldn't load data from the database. Check your connection and Supabase configuration.");
      } finally {
        setLoaded(true);
      }
    })();
  }, []);

  // ---------- settings ----------
  const persistSettings = useCallback(async (next) => {
    setSettings(next);
    const { error: e } = await supabase.from("settings")
      .update({ id_reminder_days: next.idReminderDays, risk_reminder_days: next.riskReminderDays })
      .eq("id", 1);
    if (e) setError("Couldn't save settings: " + e.message);
  }, []);

  // ---------- derived ----------
  const enriched = useMemo(() => {
    return clients.map((c) => {
      const idS = getIdStatus(c, settings);
      const riskS = getRiskStatus(c, settings);
      const worst = Math.min(
        TONE_RANK[idS.tone] === 3 ? 99 : idS.days,
        TONE_RANK[riskS.tone] === 3 ? 99 : riskS.days
      );
      const worstRank = Math.min(TONE_RANK[idS.tone], TONE_RANK[riskS.tone]);
      return { ...c, idS, riskS, worst, worstRank };
    });
  }, [clients, settings]);

  const counts = useMemo(() => {
    let overdue = 0, dueSoon = 0, ok = 0;
    enriched.forEach((c) => {
      if (c.idS.tone === "danger" || c.riskS.tone === "danger") overdue++;
      else if (c.idS.tone === "warning" || c.riskS.tone === "warning") dueSoon++;
      else ok++;
    });
    return { overdue, dueSoon, ok, total: enriched.length };
  }, [enriched]);

  const filtered = useMemo(() => {
    let list = enriched;
    if (filter === "attention") list = list.filter((c) => c.worstRank <= 1);
    else if (filter === "id") list = list.filter((c) => c.idS.tone === "danger" || c.idS.tone === "warning");
    else if (filter === "risk") list = list.filter((c) => c.riskS.tone === "danger" || c.riskS.tone === "warning");
    if (query.trim()) {
      const q = query.trim().toLowerCase();
      list = list.filter((c) => c.name.toLowerCase().includes(q) || (c.code || "").toLowerCase().includes(q));
    }
    return [...list].sort((a, b) => (a.worstRank !== b.worstRank ? a.worstRank - b.worstRank : a.worst - b.worst));
  }, [enriched, filter, query]);

  const activeClient = useMemo(() => enriched.find((c) => c.id === activeId) || null, [enriched, activeId]);

  // ---------- client CRUD ----------
  function openAdd() { setForm(EMPTY_FORM); setFormError(""); setShowAdd(true); }
  function openEdit(client) {
    setForm({
      code: client.code || "", name: client.name, entityType: client.entityType, idType: client.idType,
      idNumber: client.idNumber || "", idExpiry: client.idExpiry || "",
      lastRiskAssessment: client.lastRiskAssessment || "", neverAssessed: !client.lastRiskAssessment,
      riskRating: client.riskRating || "", notes: client.notes || "",
    });
    setFormError("");
    setShowEdit(true);
  }
  async function saveNewClient() {
    if (!form.name.trim()) { setFormError("Client name is required."); return; }
    setFormError("");
    const row = clientToRow({
      code: form.code.trim(), name: form.name.trim(), entityType: form.entityType, idType: form.idType,
      idNumber: form.idNumber.trim(), idExpiry: form.idExpiry || "",
      lastRiskAssessment: form.neverAssessed ? "" : (form.lastRiskAssessment || ""),
      riskRating: form.riskRating, notes: form.notes.trim(),
    });
    setSaving(true);
    const { data, error: e } = await supabase.from("clients").insert(row).select().single();
    setSaving(false);
    if (e) { setError("Couldn't save client: " + e.message); return; }
    setClients((prev) => [...prev, rowToClient(data)]);
    setShowAdd(false);
  }
  async function saveEditClient() {
    if (!form.name.trim()) { setFormError("Client name is required."); return; }
    setFormError("");
    const row = clientToRow({
      code: form.code.trim(), name: form.name.trim(), entityType: form.entityType, idType: form.idType,
      idNumber: form.idNumber.trim(), idExpiry: form.idExpiry || "",
      lastRiskAssessment: form.neverAssessed ? "" : (form.lastRiskAssessment || ""),
      riskRating: form.riskRating, notes: form.notes.trim(),
    });
    setSaving(true);
    const { error: e } = await supabase.from("clients").update(row).eq("id", activeId);
    setSaving(false);
    if (e) { setError("Couldn't save changes: " + e.message); return; }
    setClients((prev) => prev.map((c) => (c.id === activeId ? { ...c, ...rowToClient({ ...row, id: activeId }) } : c)));
    setShowEdit(false);
  }
  async function performDelete(id) {
    setSaving(true);
    try {
      const { data: docRows } = await supabase.from("documents").select("storage_path").eq("client_id", id);
      if (docRows?.length) {
        await supabase.storage.from(DOCS_BUCKET).remove(docRows.map((d) => d.storage_path));
      }
      const { error: e } = await supabase.from("clients").delete().eq("id", id); // documents rows cascade automatically
      if (e) throw e;
      setClients((prev) => prev.filter((c) => c.id !== id));
      if (activeId === id) { setView("dashboard"); setActiveId(null); }
    } catch (e) {
      setError("Couldn't delete client: " + e.message);
    } finally {
      setSaving(false);
      setConfirmDeleteId(null);
    }
  }
  async function markRiskAssessmentDone(id) {
    const today = todayISO();
    const { error: e } = await supabase.from("clients").update({ last_risk_assessment: today }).eq("id", id);
    if (e) { setError("Couldn't update: " + e.message); return; }
    setClients((prev) => prev.map((c) => (c.id === id ? { ...c, lastRiskAssessment: today } : c)));
  }
  async function quickUpdateIdExpiry(id, newDate) {
    if (!newDate) return;
    const { error: e } = await supabase.from("clients").update({ id_expiry: newDate }).eq("id", id);
    if (e) { setError("Couldn't update: " + e.message); return; }
    setClients((prev) => prev.map((c) => (c.id === id ? { ...c, idExpiry: newDate } : c)));
  }

  // ---------- documents (lazy-loaded per client, real file storage — no chunking needed) ----------
  useEffect(() => {
    if (view !== "detail" || !activeId) { setActiveDocs([]); return; }
    (async () => {
      setDocsLoading(true);
      const { data, error: e } = await supabase.from("documents").select("*").eq("client_id", activeId).order("uploaded_at");
      if (!e) setActiveDocs((data || []).map(rowToDoc));
      setDocsLoading(false);
    })();
  }, [view, activeId]);

  async function handleUpload(clientId, fileList) {
    const files = Array.from(fileList || []);
    if (!files.length) return;
    setUploading(true);
    try {
      for (const file of files) {
        if (file.size > MAX_FILE_BYTES) {
          setError(`"${file.name}" is too large (max ${humanSize(MAX_FILE_BYTES)} per file). Skipped.`);
          continue;
        }
        const path = `${clientId}/${uid()}-${file.name}`;
        const { error: upErr } = await supabase.storage.from(DOCS_BUCKET).upload(path, file);
        if (upErr) { setError(`Failed to upload "${file.name}": ${upErr.message}`); continue; }
        const { data: docRow, error: insErr } = await supabase.from("documents").insert({
          client_id: clientId, name: file.name, mime_type: file.type, storage_path: path, size: file.size,
        }).select().single();
        if (insErr) { setError(`Uploaded but failed to record "${file.name}": ${insErr.message}`); continue; }
        setActiveDocs((prev) => [...prev, rowToDoc(docRow)]);
      }
    } finally {
      setUploading(false);
    }
  }
  async function handleDownload(doc) {
    const { data } = supabase.storage.from(DOCS_BUCKET).getPublicUrl(doc.storagePath);
    const a = document.createElement("a");
    a.href = data.publicUrl;
    a.download = doc.name;
    a.target = "_blank";
    document.body.appendChild(a);
    a.click();
    a.remove();
  }
  async function handleDeleteDoc(doc) {
    await supabase.storage.from(DOCS_BUCKET).remove([doc.storagePath]);
    await supabase.from("documents").delete().eq("id", doc.id);
    setActiveDocs((prev) => prev.filter((d) => d.id !== doc.id));
  }

  // ---------- spreadsheet import ----------
  function pickHeaderKey(keys, exactNames, fuzzyIncludes) {
    const lowerMap = keys.map((k) => ({ k, lower: String(k).toLowerCase().trim() }));
    for (const name of exactNames) { const hit = lowerMap.find((x) => x.lower === name); if (hit) return hit.k; }
    for (const frag of fuzzyIncludes) { const hit = lowerMap.find((x) => x.lower.includes(frag)); if (hit) return hit.k; }
    return null;
  }
  function findHeaderRowIndex(rawRows, maxScan = 20) {
    const targets = ["code", "name", "type"];
    for (let i = 0; i < Math.min(maxScan, rawRows.length); i++) {
      const cells = (rawRows[i] || []).map((c) => String(c ?? "").toLowerCase().trim());
      const matches = targets.filter((t) => cells.some((cell) => cell === t || cell.includes(t)));
      if (matches.length >= 2) return i;
    }
    return 0;
  }
  async function handleImportFile(file) {
    setImporting(true);
    setImportSummary("");
    try {
      const buf = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result);
        reader.onerror = reject;
        reader.readAsArrayBuffer(file);
      });
      const wb = XLSX.read(new Uint8Array(buf), { type: "array" });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw: false });
      if (!rawRows.length) { setError("That spreadsheet appears to be empty."); return; }
      const headerIdx = findHeaderRowIndex(rawRows);
      const headers = (rawRows[headerIdx] || []).map((h) => String(h ?? "").trim());
      const rows = rawRows.slice(headerIdx + 1)
        .map((r) => { const obj = {}; headers.forEach((h, idx) => { if (h) obj[h] = r[idx]; }); return obj; })
        .filter((obj) => Object.values(obj).some((v) => String(v ?? "").trim() !== ""));
      if (!rows.length) { setError("No data rows found below the header row."); return; }
      const codeKey = pickHeaderKey(headers, ["code", "client code", "clientcode", "client number", "client no"], ["code"]);
      const nameKey = pickHeaderKey(headers, ["name", "client name", "clientname"], ["name"]);
      const typeKey = pickHeaderKey(headers, ["type", "client type", "clienttype", "entity type"], ["type"]);
      if (!nameKey) { setError(`Couldn't find a "Name" column. Columns found: ${headers.filter(Boolean).join(", ")}`); return; }

      const newRows = [];
      let skipped = 0;
      const typeValuesSeen = new Set();
      for (const row of rows) {
        const name = String(row[nameKey] ?? "").trim();
        if (!name) { skipped++; continue; }
        const code = codeKey ? String(row[codeKey] ?? "").trim() : "";
        const type = typeKey ? String(row[typeKey] ?? "").trim() : "";
        if (type) typeValuesSeen.add(type);
        newRows.push(clientToRow({ code, name, entityType: type, idType: "Passport", idNumber: "", idExpiry: "", lastRiskAssessment: "", riskRating: "", notes: "" }));
      }
      if (!newRows.length) { setError("No valid rows found — every row was missing a name."); return; }

      const { data: inserted, error: e } = await supabase.from("clients").insert(newRows).select();
      if (e) { setError("Import failed: " + e.message); return; }
      setClients((prev) => [...prev, ...(inserted || []).map(rowToClient)]);

      const warning = typeKey && typeValuesSeen.size === 1
        ? ` Note: every row's "${typeKey}" value was identical ("${[...typeValuesSeen][0]}") — this looks like a category label, not an entity type, so it was imported as-is but may not be useful for classification.`
        : "";
      setImportSummary(`Imported ${newRows.length} client${newRows.length === 1 ? "" : "s"}` + (skipped ? `, skipped ${skipped} row${skipped === 1 ? "" : "s"} with no name.` : ".") + warning);
    } catch (e) {
      setError("Couldn't read that file. Make sure it's a valid .xlsx, .xls, or .csv file.");
    } finally {
      setImporting(false);
    }
  }

  function SummaryCard({ label, value, tone, icon: Icon }) {
    const s = toneStyles[tone];
    return (
      <div className="flex-1 rounded-xl border bg-white p-4 flex items-center gap-3 min-w-[140px]" style={{ borderColor: "#E5E8EC" }}>
        <div className="w-9 h-9 rounded-lg flex items-center justify-center shrink-0" style={{ background: s.bg }}>
          <Icon size={18} style={{ color: s.text }} strokeWidth={2.5} />
        </div>
        <div>
          <div className="text-2xl font-semibold leading-none" style={{ color: INK }}>{value}</div>
          <div className="text-xs text-slate-500 mt-1">{label}</div>
        </div>
      </div>
    );
  }

  if (!loaded) {
    return <div className="min-h-[400px] flex items-center justify-center bg-[#F7F8FA]"><Loader2 className="animate-spin text-slate-400" size={28} /></div>;
  }

  return (
    <div className="w-full min-h-[600px] bg-[#F7F8FA]">
      <div className="max-w-5xl mx-auto px-5 py-6" style={{ fontFamily: "-apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif" }}>
        <div className="flex items-start justify-between mb-6 flex-wrap gap-3">
          <div>
            <div className="flex items-center gap-2">
              <div className="w-8 h-8 rounded-md flex items-center justify-center" style={{ background: INK }}>
                <ShieldCheck size={17} className="text-white" strokeWidth={2.5} />
              </div>
              <h1 className="text-xl font-bold tracking-tight" style={{ color: INK, fontFamily: "Georgia, serif" }}>AML Client Register</h1>
            </div>
            <p className="text-sm text-slate-500 mt-1 ml-10">Client due diligence, annual risk reviews &amp; ID expiry tracking</p>
          </div>
          <div className="flex items-center gap-2">
            <button onClick={() => setShowSettings(true)} className="w-9 h-9 rounded-lg border bg-white flex items-center justify-center hover:bg-slate-50" style={{ borderColor: "#E5E8EC" }} title="Reminder settings">
              <SettingsIcon size={16} className="text-slate-500" />
            </button>
            <input ref={importInputRef} type="file" accept=".xlsx,.xls,.csv" className="hidden"
              onChange={(e) => { const f = e.target.files?.[0]; if (f) handleImportFile(f); e.target.value = ""; }} />
            <button onClick={() => importInputRef.current?.click()} disabled={importing}
              className="flex items-center gap-1.5 rounded-lg px-3 py-2 text-sm font-medium border disabled:opacity-60 hover:bg-slate-50"
              style={{ borderColor: "#E5E8EC", color: "#475569" }} title="Import clients from a spreadsheet">
              {importing ? <Loader2 size={16} className="animate-spin" /> : <FileSpreadsheet size={16} />}
              {importing ? "Importing…" : "Import spreadsheet"}
            </button>
            <button onClick={openAdd} className="flex items-center gap-1.5 rounded-lg px-3.5 py-2 text-sm font-medium text-white hover:opacity-90" style={{ background: INK }}>
              <Plus size={16} /> Add client
            </button>
          </div>
        </div>

        {error && (
          <div className="mb-4 rounded-lg border px-3 py-2 text-sm flex items-center justify-between" style={{ background: "#FDECEC", borderColor: "#F3B4B4", color: "#B42318" }}>
            <span>{error}</span><button onClick={() => setError("")}><X size={14} /></button>
          </div>
        )}
        {importSummary && (
          <div className="mb-4 rounded-lg border px-3 py-2 text-sm flex items-center justify-between" style={{ background: "#EBF5EE", borderColor: "#BEE0CC", color: "#1E6B44" }}>
            <span>{importSummary}</span><button onClick={() => setImportSummary("")}><X size={14} /></button>
          </div>
        )}

        {view === "dashboard" && (
          <>
            <div className="flex gap-3 mb-5 flex-wrap">
              <SummaryCard label="Overdue" value={counts.overdue} tone="danger" icon={AlertTriangle} />
              <SummaryCard label="Due soon" value={counts.dueSoon} tone="warning" icon={Clock} />
              <SummaryCard label="Up to date" value={counts.ok} tone="ok" icon={CheckCircle2} />
              <SummaryCard label="Total clients" value={counts.total} tone="neutral" icon={FolderOpen} />
            </div>
            <div className="flex items-center justify-between mb-3 flex-wrap gap-3">
              <div className="flex gap-1.5 flex-wrap">
                {[{ k: "attention", label: "Needs attention" }, { k: "id", label: "ID expiring" }, { k: "risk", label: "Risk report due" }, { k: "all", label: "All clients" }].map((f) => (
                  <button key={f.k} onClick={() => setFilter(f.k)} className="px-3 py-1.5 rounded-full text-xs font-medium border"
                    style={filter === f.k ? { background: INK, color: "white", borderColor: INK } : { background: "white", color: "#475569", borderColor: "#E5E8EC" }}>
                    {f.label}
                  </button>
                ))}
              </div>
              <div className="relative">
                <Search size={14} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" />
                <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Search name or code…"
                  className="pl-8 pr-3 py-1.5 rounded-lg border text-sm w-52 outline-none" style={{ borderColor: "#E5E8EC" }} />
              </div>
            </div>
            {saving && <div className="text-xs text-slate-400 mb-2">Saving…</div>}
            {filtered.length === 0 ? (
              <div className="rounded-xl border border-dashed py-14 text-center" style={{ borderColor: "#D8DCE1" }}>
                <FolderOpen className="mx-auto text-slate-300 mb-2" size={28} />
                <p className="text-slate-500 text-sm">{clients.length === 0 ? "No clients yet. Add your first client to get started." : "No clients match this view."}</p>
              </div>
            ) : (
              <div className="space-y-2">
                {filtered.map((c) => {
                  const worstTone = c.idS.tone === "danger" || c.riskS.tone === "danger" ? "danger" : c.idS.tone === "warning" || c.riskS.tone === "warning" ? "warning" : "ok";
                  return (
                    <button key={c.id} onClick={() => { setActiveId(c.id); setView("detail"); }}
                      className="w-full text-left bg-white rounded-xl border p-4 flex items-center gap-4 hover:shadow-sm"
                      style={{ borderColor: "#E5E8EC", borderLeftWidth: 4, borderLeftColor: toneStyles[worstTone].dot }}>
                      <div className="flex-1 min-w-0">
                        <div className="flex items-center gap-2">
                          {c.code && <span className="text-xs font-mono px-1.5 py-0.5 rounded shrink-0" style={{ background: "#F1F2F4", color: "#5B6472" }}>{c.code}</span>}
                          <span className="font-semibold text-sm truncate" style={{ color: INK }}>{c.name}</span>
                          <span className="text-xs text-slate-400">{c.entityType}</span>
                        </div>
                        <div className="flex gap-2 mt-2 flex-wrap">
                          <StatusPill status={c.idS} icon={CalendarClock} />
                          <StatusPill status={c.riskS} icon={ShieldCheck} />
                        </div>
                      </div>
                      <ChevronRight size={18} className="text-slate-300 shrink-0" />
                    </button>
                  );
                })}
              </div>
            )}
          </>
        )}

        {view === "detail" && activeClient && (
          <ClientDetail
            client={activeClient}
            docs={activeDocs}
            docsLoading={docsLoading}
            onBack={() => { setView("dashboard"); setActiveId(null); }}
            onEdit={() => openEdit(activeClient)}
            onDelete={() => setConfirmDeleteId(activeClient.id)}
            onMarkRiskDone={() => markRiskAssessmentDone(activeClient.id)}
            onUpdateIdExpiry={(d) => quickUpdateIdExpiry(activeClient.id, d)}
            onUpload={(files) => handleUpload(activeClient.id, files)}
            onDownload={handleDownload}
            onDeleteDoc={handleDeleteDoc}
            uploading={uploading}
          />
        )}
      </div>

      {showAdd && <ClientFormModal title="Add client" form={form} setForm={setForm} onCancel={() => setShowAdd(false)} onSubmit={saveNewClient} formError={formError} />}
      {showEdit && <ClientFormModal title="Edit client" form={form} setForm={setForm} onCancel={() => setShowEdit(false)} onSubmit={saveEditClient} formError={formError} />}
      {showSettings && <SettingsModal settings={settings} onCancel={() => setShowSettings(false)} onSave={(s) => { persistSettings(s); setShowSettings(false); }} />}
      {confirmDeleteId && (
        <ConfirmDialog
          title="Remove this client?"
          message={`This removes ${clients.find((c) => c.id === confirmDeleteId)?.name || "this client"} and all their documents. This can't be undone.`}
          confirmLabel="Remove"
          onCancel={() => setConfirmDeleteId(null)}
          onConfirm={() => performDelete(confirmDeleteId)}
        />
      )}
    </div>
  );
}

function ConfirmDialog({ title, message, confirmLabel, onCancel, onConfirm }) {
  return (
    <div className="fixed inset-0 z-[60] flex items-center justify-center p-4" style={{ background: "rgba(15,23,42,0.45)" }}>
      <div className="bg-white rounded-xl w-full max-w-sm">
        <div className="px-5 py-4 border-b" style={{ borderColor: "#F1F2F4" }}><h3 className="font-bold text-base" style={{ color: INK }}>{title}</h3></div>
        <div className="px-5 py-4 text-sm text-slate-600">{message}</div>
        <div className="flex justify-end gap-2 px-5 py-4 border-t" style={{ borderColor: "#F1F2F4" }}>
          <button onClick={onCancel} className="px-3.5 py-2 rounded-lg text-sm font-medium border" style={{ borderColor: "#E5E8EC", color: "#475569" }}>Cancel</button>
          <button onClick={onConfirm} className="px-3.5 py-2 rounded-lg text-sm font-medium text-white" style={{ background: "#B42318" }}>{confirmLabel}</button>
        </div>
      </div>
    </div>
  );
}

function ClientDetail({ client, docs, docsLoading, onBack, onEdit, onDelete, onMarkRiskDone, onUpdateIdExpiry, onUpload, onDownload, onDeleteDoc, uploading }) {
  const fileInputRef = useRef(null);
  const [showIdEdit, setShowIdEdit] = useState(false);
  const [newIdDate, setNewIdDate] = useState(client.idExpiry || "");

  return (
    <div>
      <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-slate-500 hover:text-slate-700 mb-4"><ArrowLeft size={15} /> Back to all clients</button>
      <div className="bg-white rounded-xl border p-5 mb-4" style={{ borderColor: "#E5E8EC" }}>
        <div className="flex items-start justify-between flex-wrap gap-3">
          <div>
            <div className="flex items-center gap-2">
              {client.code && <span className="text-xs font-mono px-1.5 py-0.5 rounded" style={{ background: "#F1F2F4", color: "#5B6472" }}>{client.code}</span>}
              <h2 className="text-lg font-bold" style={{ color: INK }}>{client.name}</h2>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">{client.entityType} · {client.idType}{client.idNumber ? ` · ${client.idNumber}` : ""}</p>
          </div>
          <div className="flex gap-2">
            <button onClick={onEdit} className="flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-medium hover:bg-slate-50" style={{ borderColor: "#E5E8EC", color: "#475569" }}><Pencil size={13} /> Edit</button>
            <button onClick={onDelete} className="flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-medium hover:bg-red-50" style={{ borderColor: "#F3B4B4", color: "#B42318" }}><Trash2 size={13} /> Remove</button>
          </div>
        </div>
        <div className="grid sm:grid-cols-2 gap-3 mt-5">
          <div className="rounded-lg p-4" style={{ background: toneStyles[client.idS.tone].bg }}>
            <div className="flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide" style={{ color: toneStyles[client.idS.tone].text }}><CalendarClock size={13} /> Identity document</div>
            <div className="text-sm font-medium mt-1.5" style={{ color: INK }}>{client.idS.label}</div>
            {!showIdEdit ? (
              <button onClick={() => setShowIdEdit(true)} className="text-xs underline mt-2" style={{ color: toneStyles[client.idS.tone].text }}>Update expiry date</button>
            ) : (
              <div className="flex items-center gap-2 mt-2">
                <input type="date" value={newIdDate} onChange={(e) => setNewIdDate(e.target.value)} className="text-xs border rounded px-2 py-1" style={{ borderColor: "#E5E8EC" }} />
                <button onClick={() => { onUpdateIdExpiry(newIdDate); setShowIdEdit(false); }} className="text-xs font-medium rounded px-2 py-1 text-white" style={{ background: INK }}>Save</button>
              </div>
            )}
          </div>
          <div className="rounded-lg p-4" style={{ background: toneStyles[client.riskS.tone].bg }}>
            <div className="flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide" style={{ color: toneStyles[client.riskS.tone].text }}><ShieldCheck size={13} /> AML risk assessment</div>
            <div className="text-sm font-medium mt-1.5" style={{ color: INK }}>{client.riskS.label}</div>
            <button onClick={onMarkRiskDone} className="text-xs underline mt-2" style={{ color: toneStyles[client.riskS.tone].text }}>Mark completed today</button>
          </div>
        </div>
        {client.riskRating && <div className="mt-4 text-xs text-slate-500">Risk rating: <span className="font-medium" style={{ color: INK }}>{client.riskRating}</span></div>}
        {client.notes && <div className="mt-3 text-sm text-slate-600 border-t pt-3" style={{ borderColor: "#F1F2F4" }}>{client.notes}</div>}
      </div>

      <div className="bg-white rounded-xl border p-5" style={{ borderColor: "#E5E8EC" }}>
        <div className="flex items-center justify-between mb-1">
          <h3 className="text-sm font-semibold" style={{ color: INK }}>Documents</h3>
          <div>
            <input ref={fileInputRef} type="file" multiple className="hidden" onChange={(e) => { onUpload(e.target.files); e.target.value = ""; }} />
            <button onClick={() => fileInputRef.current?.click()} disabled={uploading}
              className="flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium text-white disabled:opacity-60" style={{ background: INK }}>
              {uploading ? <Loader2 size={13} className="animate-spin" /> : <Upload size={13} />}
              {uploading ? "Uploading…" : "Upload file"}
            </button>
          </div>
        </div>
        <p className="text-xs text-slate-400 mb-3">Up to 50MB per file</p>
        {docsLoading ? (
          <div className="py-6 text-center"><Loader2 className="animate-spin text-slate-300 mx-auto" size={20} /></div>
        ) : docs.length === 0 ? (
          <p className="text-sm text-slate-400 py-4 text-center">No documents on file yet — upload ID scans or a signed risk assessment.</p>
        ) : (
          <div className="space-y-1.5">
            {docs.map((d) => (
              <div key={d.id} className="flex items-center justify-between gap-2 rounded-lg border px-3 py-2" style={{ borderColor: "#F1F2F4" }}>
                <div className="flex items-center gap-2 min-w-0">
                  <FileText size={15} className="text-slate-400 shrink-0" />
                  <div className="min-w-0">
                    <div className="text-sm truncate" style={{ color: INK }}>{d.name}</div>
                    <div className="text-xs text-slate-400">{humanSize(d.size || 0)} · {fmtDateTime(d.uploadedAt)}</div>
                  </div>
                </div>
                <div className="flex items-center gap-1 shrink-0">
                  <button onClick={() => onDownload(d)} className="w-7 h-7 rounded-md flex items-center justify-center hover:bg-slate-100" title="Download"><Download size={14} className="text-slate-500" /></button>
                  <button onClick={() => onDeleteDoc(d)} className="w-7 h-7 rounded-md flex items-center justify-center hover:bg-red-50" title="Delete"><Trash2 size={14} className="text-red-400" /></button>
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

function ClientFormModal({ title, form, setForm, onCancel, onSubmit, formError }) {
  const set = (k, v) => setForm((f) => ({ ...f, [k]: v }));
  const handleKeyDown = (e) => { if (e.key === "Enter" && e.target.tagName !== "TEXTAREA") { e.preventDefault(); onSubmit(); } };
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(15,23,42,0.45)" }}>
      <div className="bg-white rounded-xl w-full max-w-md max-h-[90vh] overflow-y-auto" style={{ fontFamily: "-apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif" }} onKeyDown={handleKeyDown}>
        <div>
          <div className="flex items-center justify-between px-5 py-4 border-b" style={{ borderColor: "#F1F2F4" }}>
            <h3 className="font-bold text-base" style={{ color: INK }}>{title}</h3>
            <button type="button" onClick={onCancel}><X size={18} className="text-slate-400" /></button>
          </div>
          <div className="px-5 py-4 space-y-3">
            <Field label="Client name *"><input required value={form.name} onChange={(e) => set("name", e.target.value)} className="input" /></Field>
            <Field label="Client code"><input value={form.code} onChange={(e) => set("code", e.target.value)} className="input" placeholder="e.g. client number from your system" /></Field>
            <div className="grid grid-cols-2 gap-3">
              <Field label="Entity type">
                <input list="entityTypeOptions" value={form.entityType} onChange={(e) => set("entityType", e.target.value)} className="input" />
                <datalist id="entityTypeOptions"><option value="Individual" /><option value="Company" /><option value="Trust" /><option value="Partnership" /><option value="Other" /></datalist>
              </Field>
              <Field label="ID type">
                <select value={form.idType} onChange={(e) => set("idType", e.target.value)} className="input">
                  <option>Passport</option><option>Driving Licence</option><option>National ID Card</option><option>Certificate of Incorporation</option><option>Other</option>
                </select>
              </Field>
            </div>
            <Field label="ID reference (optional)"><input value={form.idNumber} onChange={(e) => set("idNumber", e.target.value)} className="input" /></Field>
            <Field label="ID expiry date"><input type="date" value={form.idExpiry} onChange={(e) => set("idExpiry", e.target.value)} className="input" /></Field>
            <Field label="Last AML risk assessment">
              <input type="date" value={form.lastRiskAssessment} disabled={form.neverAssessed} onChange={(e) => set("lastRiskAssessment", e.target.value)} className="input disabled:opacity-50" />
              <label className="flex items-center gap-1.5 mt-1.5 text-xs text-slate-500">
                <input type="checkbox" checked={form.neverAssessed} onChange={(e) => set("neverAssessed", e.target.checked)} /> Not yet assessed
              </label>
            </Field>
            <Field label="Risk rating (optional)">
              <select value={form.riskRating} onChange={(e) => set("riskRating", e.target.value)} className="input">
                <option value="">—</option><option>Low</option><option>Medium</option><option>High</option>
              </select>
            </Field>
            <Field label="Notes (optional)"><textarea value={form.notes} onChange={(e) => set("notes", e.target.value)} rows={2} className="input resize-none" /></Field>
          </div>
          <div className="flex items-center justify-end gap-2 px-5 py-4 border-t" style={{ borderColor: "#F1F2F4" }}>
            {formError && <span className="text-xs mr-auto" style={{ color: "#B42318" }}>{formError}</span>}
            <button type="button" onClick={onCancel} className="px-3.5 py-2 rounded-lg text-sm font-medium border" style={{ borderColor: "#E5E8EC", color: "#475569" }}>Cancel</button>
            <button type="button" onClick={onSubmit} className="px-3.5 py-2 rounded-lg text-sm font-medium text-white" style={{ background: INK }}>Save client</button>
          </div>
        </div>
      </div>
      <style>{`.input{width:100%;border:1px solid #E5E8EC;border-radius:8px;padding:7px 10px;font-size:13px;outline:none;color:${INK}}.input:focus{border-color:${INK}}`}</style>
    </div>
  );
}
function Field({ label, children }) { return <div><label className="block text-xs font-medium text-slate-500 mb-1">{label}</label>{children}</div>; }

function SettingsModal({ settings, onCancel, onSave }) {
  const [idReminderDays, setIdReminderDays] = useState(settings.idReminderDays);
  const [riskReminderDays, setRiskReminderDays] = useState(settings.riskReminderDays);
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(15,23,42,0.45)" }}>
      <div className="bg-white rounded-xl w-full max-w-sm" style={{ fontFamily: "-apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif" }}>
        <div className="flex items-center justify-between px-5 py-4 border-b" style={{ borderColor: "#F1F2F4" }}>
          <h3 className="font-bold text-base" style={{ color: INK }}>Reminder settings</h3>
          <button onClick={onCancel}><X size={18} className="text-slate-400" /></button>
        </div>
        <div className="px-5 py-4 space-y-4">
          <div>
            <label className="block text-xs font-medium text-slate-500 mb-1">Flag ID as "renew soon" this many days before it expires</label>
            <input type="number" min={0} value={idReminderDays} onChange={(e) => setIdReminderDays(Number(e.target.value))} style={{ width: "100%", border: "1px solid #E5E8EC", borderRadius: 8, padding: "7px 10px", fontSize: 13 }} />
          </div>
          <div>
            <label className="block text-xs font-medium text-slate-500 mb-1">Flag risk assessment as "due soon" this many days before the annual anniversary</label>
            <input type="number" min={0} value={riskReminderDays} onChange={(e) => setRiskReminderDays(Number(e.target.value))} style={{ width: "100%", border: "1px solid #E5E8EC", borderRadius: 8, padding: "7px 10px", fontSize: 13 }} />
          </div>
        </div>
        <div className="flex justify-end gap-2 px-5 py-4 border-t" style={{ borderColor: "#F1F2F4" }}>
          <button onClick={onCancel} className="px-3.5 py-2 rounded-lg text-sm font-medium border" style={{ borderColor: "#E5E8EC", color: "#475569" }}>Cancel</button>
          <button onClick={() => onSave({ idReminderDays, riskReminderDays })} className="px-3.5 py-2 rounded-lg text-sm font-medium text-white" style={{ background: INK }}>Save</button>
        </div>
      </div>
    </div>
  );
}
