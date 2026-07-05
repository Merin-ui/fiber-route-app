import { useState, useCallback, useEffect, useRef, Component } from "react";
import * as XLSX from "xlsx";

// ─── Supabase ─────────────────────────────────────────────────────────────────
const SB_URL = "https://xgkcmvotarrsfznhvykx.supabase.co";
const SB_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Inhna2Ntdm90YXJyc2Z6bmh2eWt4Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODI5NjQ0MDksImV4cCI6MjA5ODU0MDQwOX0.FaYkfJ_vJGm6lCwNZyIW05q3oolpPtggPU9174j63rE";
const HEADERS = { "Content-Type": "application/json", "apikey": SB_KEY, "Authorization": `Bearer ${SB_KEY}` };
const TABLE = `${SB_URL}/rest/v1/fiber_routes`;

async function dbLoad() {
  try {
    const res = await fetch(`${TABLE}?select=*`, { headers: HEADERS });
    if (!res.ok) throw new Error(res.status);
    const rows = await res.json();
    const active = rows.filter(r => !r.is_archived).map(r => r.data);
    const archived = rows.filter(r => r.is_archived).map(r => r.data);
    return { active, archived };
  } catch (e) { console.error("Load error:", e); return { active: [], archived: [] }; }
}

async function dbUpsert(route, isArchived = false) {
  try {
    await fetch(TABLE, {
      method: "POST",
      headers: { ...HEADERS, "Prefer": "resolution=merge-duplicates" },
      body: JSON.stringify({ id: String(route.id), data: route, is_archived: isArchived, updated_at: new Date().toISOString() }),
    });
  } catch (e) { console.error("Save error:", e); }
}

async function dbDelete(id) {
  try {
    await fetch(`${TABLE}?id=eq.${encodeURIComponent(id)}`, { method: "DELETE", headers: HEADERS });
  } catch (e) { console.error("Delete error:", e); }
}

// ─── Checkpoints ──────────────────────────────────────────────────────────────
const COMMON_CHECKS = [
  { id: "c1", label: "Cable sheath intact — no cuts, damage or exposed core" },
  { id: "c2", label: "Cable sag within safe height (min 5m road, 3m elsewhere)" },
  { id: "c3", label: "Route marking / signage in place" },
  { id: "c4", label: "No encroachment or construction activity near cable" },
];
const AERIAL_CHECKS = [
  { id: "a1", label: "Pole condition — no tilt, crack or rot" },
  { id: "a2", label: "Cable lashing intact — no loose or broken lashing" },
  { id: "a3", label: "Messenger wire tension adequate" },
  { id: "a4", label: "Mid-span clearance from trees / branches adequate" },
  { id: "a5", label: "Cable guard at road crossing intact" },
];
const UG_CHECKS = [
  { id: "u1", label: "Manhole / chamber lid intact and properly seated" },
  { id: "u2", label: "Joint box lid secured and waterproof" },
  { id: "u3", label: "Duct entries sealed — no open ducts" },
  { id: "u4", label: "Fiber loop inside chamber — not on ground" },
  { id: "u5", label: "No water ingress / flooding in chamber" },
  { id: "u6", label: "Splice tray properly mounted and closed" },
  { id: "u7", label: "Spec done as per design / drawing" },
  { id: "u8", label: "Chamber gap — proper clearance maintained" },
  { id: "u9", label: "Chamber quality — no cracks, proper finish" },
  { id: "u10", label: "Joint closure installation — correct and secure" },
  { id: "u11", label: "Fibre splicing quality — no excess loss, clean joints" },
];

const TRENCH_METHODS = ["Open Trench", "HDD", "OT (Other)"];

const getChecks = (type) => {
  if (type === "Aerial") return [...COMMON_CHECKS, ...AERIAL_CHECKS];
  if (type === "Underground") return [...COMMON_CHECKS, ...UG_CHECKS];
  return [...COMMON_CHECKS, ...AERIAL_CHECKS, ...UG_CHECKS];
};

const SECTION_TYPES = ["Aerial", "Underground", "Both"];
const POINT_TYPES = ["Cable Section", "Manhole", "Joint Box", "Pole", "Chamber", "Road Crossing", "Other"];

// ─── Factories ────────────────────────────────────────────────────────────────
const uid = () => Date.now() + Math.floor(Math.random() * 10000);

function makeRoute() {
  return {
    id: uid(), routeName: "", from: "", to: "", distance: "", district: "",
    inspector: "", date: new Date().toISOString().split("T")[0],
    startTime: "", endTime: "", weather: "",
    extraFields: [], points: [], createdAt: new Date().toISOString(),
  };
}

function makePoint() {
  return { id: uid(), chainage: "", landmark: "", sectionType: "Underground", pointType: "Cable Section",
    trenchMethod: "", depth: "", checks: {}, note: "" };
}

// ─── Status config ────────────────────────────────────────────────────────────
const S_CYCLE = [null, "pass", "fail", "flag", "na"];
const S_CFG = {
  pass: { icon: "✓", color: "#fff", bg: "#16a34a", label: "Pass", light: "#dcfce7", text: "#166534" },
  fail: { icon: "✗", color: "#fff", bg: "#dc2626", label: "Fail", light: "#fee2e2", text: "#991b1b" },
  flag: { icon: "⚑", color: "#fff", bg: "#d97706", label: "Flag", light: "#fef3c7", text: "#92400e" },
  na:   { icon: "—", color: "#fff", bg: "#94a3b8", label: "N/A",  light: "#f1f5f9", text: "#475569" },
};

// ─── Export ───────────────────────────────────────────────────────────────────
function exportToXLSX(routes, filename) {
  const headers = ["Sl.No","Route Name","From","To","Distance (km)","District","Inspector","Date","Start Time","End Time","Weather",
    "Chainage","Landmark/ID","Section","Point Type","Trench Method","Depth (m)","Check Item","Status","Issue Notes","General Remarks"];

  const rows = [headers];
  routes.forEach((r, ri) => {
    const points = r.points || [];
    if (points.length === 0) {
      rows.push([ri+1, r.routeName, r.from, r.to, r.distance, r.district, r.inspector, r.date, r.weather,
        "","","","","","","",""]);
    } else {
      points.forEach((p, pi) => {
        const items = getChecks(p.sectionType);
        const failedItems = items.filter(i => p.checks[i.id]?.status === "fail" || p.checks[i.id]?.status === "flag");
        const displayItems = failedItems.length > 0 ? failedItems : items.filter(i => p.checks[i.id]?.status === "pass").slice(0,1);
        if (displayItems.length === 0) {
          const routeInfo = pi === 0 ? [ri+1, r.routeName, r.from, r.to, r.distance, r.district, r.inspector, r.date, r.startTime||"", r.endTime||"", r.weather] : ["","","","","","","","","","",""];
          rows.push([...routeInfo, p.chainage, p.landmark, p.sectionType, p.pointType, p.trenchMethod||"", p.depth||"", "Not checked","","",p.note||""]);
        } else {
          displayItems.forEach((item, ii) => {
            const res = p.checks[item.id] || {};
            const routeInfo = pi === 0 && ii === 0 ? [ri+1, r.routeName, r.from, r.to, r.distance, r.district, r.inspector, r.date, r.startTime||"", r.endTime||"", r.weather] : ["","","","","","","","","","",""];
            const pointInfo = ii === 0 ? [p.chainage, p.landmark, p.sectionType, p.pointType, p.trenchMethod||"", p.depth||""] : ["","","","","",""];
            rows.push([...routeInfo, ...pointInfo, item.label, res.status?.toUpperCase()||"", res.note||"", ii===0?(p.note||""):""]);
          });
        }
      });
    }
    r.extraFields?.forEach(f => {
      if (f.label && f.value) rows.push(["", `[${f.label}]`, f.value]);
    });
  });

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws["!cols"] = [6,20,12,12,10,10,12,12,8,8,10,10,14,12,14,14,8,45,8,40,30].map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Route Visits");
  XLSX.writeFile(wb, filename);
}

// ─── Error Boundary ───────────────────────────────────────────────────────────
class ErrorBoundary extends Component {
  constructor(props) { super(props); this.state = { error: null }; }
  static getDerivedStateFromError(e) { return { error: e }; }
  render() {
    if (this.state.error) return (
      <div style={{ fontFamily:"sans-serif", padding:40, textAlign:"center", maxWidth:500, margin:"60px auto" }}>
        <div style={{ fontSize:40, marginBottom:16 }}>⚠️</div>
        <div style={{ fontSize:18, fontWeight:700, marginBottom:8 }}>Something went wrong</div>
        <div style={{ fontSize:13, color:"#6b7280", marginBottom:24 }}>{this.state.error?.message}</div>
        <button onClick={() => window.location.reload()} style={{ background:"#0f172a", color:"#fff",
          border:"none", borderRadius:8, padding:"10px 24px", fontSize:14, fontWeight:600, cursor:"pointer" }}>
          Reload App
        </button>
      </div>
    );
    return this.props.children;
  }
}

// ─── Shared UI ────────────────────────────────────────────────────────────────
const inp = { border:"1px solid #d1d5db", borderRadius:8, padding:"10px 12px", fontSize:14,
  width:"100%", boxSizing:"border-box", outline:"none", fontFamily:"inherit", background:"#fff" };
const lbl = { fontSize:12, fontWeight:700, color:"#64748b", marginBottom:4, display:"block", letterSpacing:"0.03em" };
const card = { background:"#fff", borderRadius:14, border:"1px solid #e5e7eb", padding:18, marginBottom:14 };

function Pill({ children, color, bg }) {
  return <span style={{ fontSize:11, fontWeight:700, color, background:bg, borderRadius:6,
    padding:"2px 8px", display:"inline-block" }}>{children}</span>;
}

function StatBox({ value, label, color }) {
  return (
    <div style={{ flex:1, background:"#fff", border:"1px solid #e5e7eb", borderRadius:10,
      padding:"12px 8px", textAlign:"center", borderTop:`3px solid ${color}` }}>
      <div style={{ fontSize:24, fontWeight:800, color }}>{value}</div>
      <div style={{ fontSize:11, color:"#64748b", marginTop:2 }}>{label}</div>
    </div>
  );
}

// ─── Check Item ───────────────────────────────────────────────────────────────
function CheckItem({ item, result, onSetResult, onSetNote }) {
  const [noteOpen, setNoteOpen] = useState(false);
  const status = result?.status || null;
  const cfg = status ? S_CFG[status] : null;
  const isIssue = status === "fail" || status === "flag";

  const handleTap = () => {
    const idx = S_CYCLE.indexOf(status);
    const next = S_CYCLE[(idx + 1) % S_CYCLE.length];
    onSetResult(item.id, next);
    if (next === "fail" || next === "flag") setNoteOpen(true);
  };

  return (
    <div style={{ borderBottom:"1px solid #f1f5f9",
      background: status === "fail" ? "#fff5f5" : status === "flag" ? "#fffbeb" :
        status === "pass" ? "#f0fdf4" : "#fff" }}>
      <div style={{ display:"flex", alignItems:"stretch", minHeight:52 }}>
        {/* Tap target */}
        <button onClick={handleTap} style={{ width:52, minHeight:52, border:"none", flexShrink:0,
          background: cfg ? cfg.bg : "#f1f5f9", color: cfg ? "#fff" : "#9ca3af",
          fontSize: cfg ? 20 : 14, fontWeight:800, cursor:"pointer", transition:"background 0.1s" }}>
          {cfg ? cfg.icon : "○"}
        </button>
        {/* Label */}
        <div style={{ flex:1, padding:"10px 12px", display:"flex", alignItems:"center", cursor:"pointer" }}
          onClick={handleTap}>
          <span style={{ fontSize:13, color: status === "pass" ? "#166534" : "#1e293b",
            lineHeight:1.4, fontWeight: isIssue ? 600 : 400 }}>{item.label}</span>
        </div>
        {/* Note btn */}
        <button onClick={() => setNoteOpen(o => !o)} style={{ width:44, border:"none",
          background: result?.note ? "#eff6ff" : "transparent",
          color: result?.note ? "#1d4ed8" : "#cbd5e1", cursor:"pointer", fontSize:16,
          borderLeft:"1px solid #f1f5f9", flexShrink:0 }}>✏</button>
      </div>
      {/* Note input — auto open for issues */}
      {(noteOpen || (isIssue && status && !result?.note)) && status && (
        <div style={{ padding:"8px 12px 12px 52px" }}>
          <textarea autoFocus={isIssue && !result?.note}
            style={{ ...inp, minHeight:56, resize:"vertical", fontSize:13 }}
            placeholder={isIssue ? "Describe the issue found…" : "Add a note (optional)…"}
            value={result?.note || ""}
            onChange={e => onSetNote(item.id, e.target.value)} />
        </div>
      )}
      {result?.note && !noteOpen && status && (
        <div style={{ padding:"2px 12px 8px 52px", fontSize:11, color:"#64748b", fontStyle:"italic" }}>
          📝 {result.note}
        </div>
      )}
    </div>
  );
}

// ─── Point Card ───────────────────────────────────────────────────────────────
function PointCard({ point, index, onUpdate, onDelete }) {
  const [open, setOpen] = useState(true);
  const items = getChecks(point.sectionType);
  const checked = items.filter(i => point.checks[i.id]?.status).length;
  const fails = items.filter(i => point.checks[i.id]?.status === "fail").length;
  const flags = items.filter(i => point.checks[i.id]?.status === "flag").length;
  const progress = items.length > 0 ? Math.round((checked / items.length) * 100) : 0;

  const setResult = (itemId, status) =>
    onUpdate({ ...point, checks: { ...point.checks, [itemId]: { ...point.checks[itemId], status } } });
  const setNote = (itemId, note) =>
    onUpdate({ ...point, checks: { ...point.checks, [itemId]: { ...point.checks[itemId], note } } });
  const markAllPass = () => {
    const nc = { ...point.checks };
    items.forEach(i => { if (!nc[i.id]?.status) nc[i.id] = { status: "pass" }; });
    onUpdate({ ...point, checks: nc });
  };

  const typeColor = point.sectionType === "Aerial" ? { bg:"#dbeafe", text:"#1d4ed8" } :
    point.sectionType === "Underground" ? { bg:"#dcfce7", text:"#166534" } :
    { bg:"#f3e8ff", text:"#7c3aed" };

  return (
    <div style={{ border:"1px solid #e5e7eb", borderRadius:12, marginBottom:12, overflow:"hidden",
      boxShadow:"0 1px 4px rgba(0,0,0,0.06)" }}>
      {/* Header */}
      <div style={{ background: fails > 0 ? "#fff1f2" : flags > 0 ? "#fffbeb" : "#f8fafc",
        padding:"12px 14px", borderBottom: open ? "1px solid #e5e7eb" : "none" }}>
        <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:10 }}>
          <div style={{ display:"flex", alignItems:"center", gap:8 }}>
            <span style={{ width:26, height:26, background:"#0f172a", color:"#fff", borderRadius:"50%",
              display:"flex", alignItems:"center", justifyContent:"center", fontSize:12, fontWeight:800, flexShrink:0 }}>
              {index + 1}
            </span>
            <span style={{ fontWeight:800, fontSize:14, color:"#0f172a" }}>{point.chainage || "—"}</span>
            <Pill color={typeColor.text} bg={typeColor.bg}>{point.sectionType}</Pill>
            <Pill color="#475569" bg="#f1f5f9">{point.pointType}</Pill>
          </div>
          <div style={{ display:"flex", alignItems:"center", gap:8 }}>
            {fails > 0 && <Pill color="#991b1b" bg="#fee2e2">✗ {fails}</Pill>}
            {flags > 0 && <Pill color="#92400e" bg="#fef3c7">⚑ {flags}</Pill>}
            <button onClick={() => setOpen(o => !o)} style={{ border:"1px solid #e5e7eb", borderRadius:7,
              padding:"4px 10px", fontSize:12, cursor:"pointer", background:"#fff", color:"#64748b", fontWeight:600 }}>
              {open ? "▲" : "▼"}
            </button>
            <button onClick={() => onDelete(point.id)} style={{ border:"none", background:"none",
              cursor:"pointer", color:"#dc2626", fontSize:18, padding:"0 2px" }}>✕</button>
          </div>
        </div>
        {/* Point fields */}
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:8 }}>
          <div>
            <label style={lbl}>Chainage / Location</label>
            <input style={{ ...inp, fontSize:13 }} placeholder="e.g. 0+500"
              value={point.chainage} onChange={e => onUpdate({ ...point, chainage: e.target.value })} />
          </div>
          <div>
            <label style={lbl}>Landmark / Manhole ID</label>
            <input style={{ ...inp, fontSize:13 }} placeholder="e.g. MH-014"
              value={point.landmark} onChange={e => onUpdate({ ...point, landmark: e.target.value })} />
          </div>
          <div>
            <label style={lbl}>Section Type</label>
            <select style={{ ...inp, fontSize:13 }} value={point.sectionType}
              onChange={e => onUpdate({ ...point, sectionType: e.target.value, checks: {} })}>
              {SECTION_TYPES.map(t => <option key={t}>{t}</option>)}
            </select>
          </div>
          <div>
            <label style={lbl}>Point Type</label>
            <select style={{ ...inp, fontSize:13 }} value={point.pointType}
              onChange={e => onUpdate({ ...point, pointType: e.target.value })}>
              {POINT_TYPES.map(t => <option key={t}>{t}</option>)}
            </select>
          </div>
          <div>
            <label style={lbl}>Trench Method</label>
            <select style={{ ...inp, fontSize:13 }} value={point.trenchMethod||""}
              onChange={e => onUpdate({ ...point, trenchMethod: e.target.value })}>
              <option value="">— Select —</option>
              {TRENCH_METHODS.map(t => <option key={t}>{t}</option>)}
            </select>
          </div>
          <div>
            <label style={lbl}>Depth (m)</label>
            <input style={{ ...inp, fontSize:13 }} placeholder="e.g. 1.2"
              value={point.depth||""}
              onChange={e => onUpdate({ ...point, depth: e.target.value })} />
          </div>
        </div>
        {/* Progress */}
        <div style={{ marginTop:10 }}>
          <div style={{ display:"flex", justifyContent:"space-between", fontSize:11, color:"#64748b", marginBottom:4 }}>
            <span>{checked}/{items.length} checked</span>
            <span style={{ fontWeight:700, color: fails > 0 ? "#dc2626" : flags > 0 ? "#d97706" : "#16a34a" }}>
              {progress}%
            </span>
          </div>
          <div style={{ height:4, background:"#e5e7eb", borderRadius:99, overflow:"hidden" }}>
            <div style={{ height:"100%", borderRadius:99, transition:"width 0.3s",
              width:`${progress}%`,
              background: fails > 0 ? "#dc2626" : flags > 0 ? "#f59e0b" : "#22c55e" }} />
          </div>
        </div>
      </div>

      {/* Checklist */}
      {open && (
        <>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center",
            padding:"8px 14px", background:"#f8fafc", borderBottom:"1px solid #f1f5f9" }}>
            <span style={{ fontSize:12, color:"#64748b", fontWeight:600 }}>
              {items.length} checkpoints
            </span>
            <button onClick={markAllPass} style={{ border:"1px solid #16a34a", borderRadius:6,
              padding:"4px 12px", fontSize:12, fontWeight:700, cursor:"pointer",
              background:"#dcfce7", color:"#166534" }}>✓ All Pass</button>
          </div>
          {items.map(item => (
            <CheckItem key={item.id} item={item} result={point.checks[item.id]}
              onSetResult={setResult} onSetNote={setNote} />
          ))}
          <div style={{ padding:"10px 14px", background:"#f8fafc", borderTop:"1px solid #f1f5f9" }}>
            <label style={lbl}>General Remarks</label>
            <input style={{ ...inp, fontSize:13 }} placeholder="Any other observations at this point…"
              value={point.note} onChange={e => onUpdate({ ...point, note: e.target.value })} />
          </div>
        </>
      )}
    </div>
  );
}

// ─── Route Form (new / edit) ──────────────────────────────────────────────────
function RouteForm({ route, onChange }) {
  const BASE_FIELDS = [
    { key:"routeName", label:"Route Name *", placeholder:"e.g. Raichur – Syndnur Fiber Route" },
    { key:"district",  label:"District",     placeholder:"e.g. Raichur" },
    { key:"from",      label:"From",         placeholder:"Start point" },
    { key:"to",        label:"To",           placeholder:"End point" },
    { key:"distance",  label:"Distance (km)",placeholder:"e.g. 12.5" },
    { key:"inspector", label:"Inspector",    placeholder:"Your name" },
    { key:"weather",   label:"Weather",      placeholder:"e.g. Clear, 28°C" },
  ];

  const addExtraField = () =>
    onChange({ ...route, extraFields: [...(route.extraFields||[]), { id:uid(), label:"", value:"" }] });
  const updateExtra = (id, key, val) =>
    onChange({ ...route, extraFields: (route.extraFields||[]).map(f => f.id===id ? {...f,[key]:val} : f) });
  const removeExtra = (id) =>
    onChange({ ...route, extraFields: (route.extraFields||[]).filter(f => f.id !== id) });

  return (
    <div style={card}>
      <div style={{ fontSize:14, fontWeight:800, color:"#0f172a", marginBottom:14 }}>Route Details</div>
      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10, marginBottom:10 }}>
        {BASE_FIELDS.map(({ key, label, placeholder }) => (
          <div key={key} style={key === "routeName" ? { gridColumn:"1/-1" } : {}}>
            <label style={lbl}>{label}</label>
            <input style={inp} placeholder={placeholder} value={route[key]||""}
              onChange={e => onChange({ ...route, [key]: e.target.value })} />
          </div>
        ))}
        <div>
          <label style={lbl}>Date of Visit</label>
          <input style={inp} type="date" value={route.date||""}
            onChange={e => onChange({ ...route, date: e.target.value })} />
        </div>
        <div>
          <label style={lbl}>Start Time</label>
          <input style={inp} type="time" value={route.startTime||""}
            onChange={e => onChange({ ...route, startTime: e.target.value })} />
        </div>
        <div>
          <label style={lbl}>End Time</label>
          <input style={inp} type="time" value={route.endTime||""}
            onChange={e => onChange({ ...route, endTime: e.target.value })} />
        </div>
      </div>
      {/* Extra fields */}
      {(route.extraFields||[]).map(f => (
        <div key={f.id} style={{ display:"flex", gap:8, marginBottom:8, alignItems:"center" }}>
          <input style={{ ...inp, flex:1 }} placeholder="Field name" value={f.label}
            onChange={e => updateExtra(f.id, "label", e.target.value)} />
          <input style={{ ...inp, flex:2 }} placeholder="Value" value={f.value}
            onChange={e => updateExtra(f.id, "value", e.target.value)} />
          <button onClick={() => removeExtra(f.id)} style={{ border:"none", background:"none",
            cursor:"pointer", color:"#dc2626", fontSize:18, flexShrink:0 }}>✕</button>
        </div>
      ))}
      <button onClick={addExtraField} style={{ border:"1px dashed #94a3b8", borderRadius:7,
        padding:"7px 14px", fontSize:12, fontWeight:600, cursor:"pointer",
        background:"#f8fafc", color:"#64748b", width:"100%" }}>
        + Add Custom Field
      </button>
    </div>
  );
}

// ─── Active Route Screen ──────────────────────────────────────────────────────
function ActiveScreen({ route, onChange, onSaveToHistory }) {
  const points = route.points || [];
  const totalFails = points.reduce((a,p) => a + Object.values(p.checks||{}).filter(r=>r.status==="fail").length, 0);
  const totalFlags = points.reduce((a,p) => a + Object.values(p.checks||{}).filter(r=>r.status==="flag").length, 0);
  const totalChecked = points.reduce((a,p) => a + Object.values(p.checks||{}).filter(r=>r.status).length, 0);

  const addPoint = () => onChange({ ...route, points:[...points, makePoint()] });
  const updatePoint = (updated) => onChange({ ...route, points:points.map(p=>p.id===updated.id?updated:p) });
  const deletePoint = (id) => onChange({ ...route, points:points.filter(p=>p.id!==id) });

  return (
    <div>
      <RouteForm route={route} onChange={onChange} />

      {/* Stats */}
      {points.length > 0 && (
        <div style={{ display:"flex", gap:8, marginBottom:14 }}>
          <StatBox value={points.length} label="Points" color="#0ea5e9" />
          <StatBox value={totalChecked} label="Checked" color="#7c3aed" />
          <StatBox value={totalFails} label="Fails" color="#dc2626" />
          <StatBox value={totalFlags} label="Flags" color="#d97706" />
        </div>
      )}

      {/* Points */}
      {points.map((p, i) => (
        <PointCard key={p.id} point={p} index={i} onUpdate={updatePoint} onDelete={deletePoint} />
      ))}

      {/* Add point */}
      <button onClick={addPoint} style={{ width:"100%", border:"2px dashed #0ea5e9", borderRadius:12,
        padding:16, fontSize:15, fontWeight:700, cursor:"pointer", background:"#f0f9ff",
        color:"#0ea5e9", marginBottom:14, display:"flex", alignItems:"center",
        justifyContent:"center", gap:8 }}>
        <span style={{ fontSize:20 }}>+</span> Add Inspection Point
      </button>

      {points.length === 0 && (
        <div style={{ textAlign:"center", color:"#94a3b8", fontSize:14, padding:"16px 0 8px" }}>
          Tap above to log your first point as you walk the route
        </div>
      )}

      {/* Save to history */}
      {points.length > 0 && (
        <button onClick={onSaveToHistory} style={{ width:"100%", border:"none", borderRadius:12,
          padding:16, fontSize:15, fontWeight:800, cursor:"pointer",
          background:"linear-gradient(135deg,#7c3aed,#6d28d9)", color:"#fff", marginBottom:8 }}>
          🗂 Save to History
        </button>
      )}
    </div>
  );
}

// ─── History Screen ────────────────────────────────────────────────────────────
function HistoryScreen({ routes, onReopen, onDelete, onExport }) {
  const [search, setSearch] = useState("");
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");
  const [selected, setSelected] = useState(null);

  const filtered = [...routes]
    .sort((a,b) => new Date(b.archivedAt||b.createdAt) - new Date(a.archivedAt||a.createdAt))
    .filter(r => {
      if (search && !r.routeName?.toLowerCase().includes(search.toLowerCase()) &&
          !r.district?.toLowerCase().includes(search.toLowerCase()) &&
          !r.from?.toLowerCase().includes(search.toLowerCase())) return false;
      if (dateFrom && r.date < dateFrom) return false;
      if (dateTo && r.date > dateTo) return false;
      return true;
    });

  if (selected) {
    const r = routes.find(x => x.id === selected);
    if (!r) { setSelected(null); return null; }
    const points = r.points || [];
    const fails = points.reduce((a,p)=>a+Object.values(p.checks||{}).filter(c=>c.status==="fail").length,0);
    const flags = points.reduce((a,p)=>a+Object.values(p.checks||{}).filter(c=>c.status==="flag").length,0);
    const pass = points.reduce((a,p)=>a+Object.values(p.checks||{}).filter(c=>c.status==="pass").length,0);

    return (
      <div>
        <button onClick={() => setSelected(null)} style={{ border:"1px solid #e5e7eb", borderRadius:8,
          padding:"8px 16px", fontSize:13, fontWeight:600, cursor:"pointer",
          background:"#fff", color:"#374151", marginBottom:14, display:"flex", alignItems:"center", gap:6 }}>
          ← Back to History
        </button>

        <div style={{ ...card, borderTop:"4px solid #7c3aed" }}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", flexWrap:"wrap", gap:10 }}>
            <div>
              <div style={{ fontSize:18, fontWeight:800, color:"#0f172a" }}>{r.routeName||"Unnamed Route"}</div>
              {(r.from||r.to) && <div style={{ fontSize:13, color:"#6b7280", marginTop:3 }}>{r.from} → {r.to}</div>}
              <div style={{ fontSize:12, color:"#94a3b8", marginTop:2 }}>
                {r.date}
                {(r.startTime||r.endTime) && " · " + (r.startTime||"") + (r.startTime&&r.endTime?" – ":"") + (r.endTime||"")}
                {r.district && " · "+r.district} {r.distance && "· "+r.distance+" km"} {r.inspector && "· "+r.inspector}
              </div>
              {r.archivedAt && <div style={{ fontSize:11, color:"#94a3b8", marginTop:2 }}>
                Saved {new Date(r.archivedAt).toLocaleString()}
              </div>}
              {(r.extraFields||[]).filter(f=>f.label&&f.value).map(f => (
                <div key={f.id} style={{ fontSize:12, color:"#6b7280", marginTop:2 }}>
                  <strong>{f.label}:</strong> {f.value}
                </div>
              ))}
            </div>
            <div style={{ display:"flex", gap:8, flexWrap:"wrap" }}>
              <button onClick={() => exportToXLSX([r], `route-${r.routeName||"visit"}-${r.date||"export"}.xlsx`)}
                style={{ border:"1px solid #0f172a", borderRadius:8, padding:"8px 14px",
                  fontSize:13, fontWeight:600, cursor:"pointer", background:"#0f172a", color:"#fff" }}>
                ⬇ Export
              </button>
              <button onClick={() => { onReopen(r.id); setSelected(null); }}
                style={{ border:"1px solid #0ea5e9", borderRadius:8, padding:"8px 14px",
                  fontSize:13, fontWeight:600, cursor:"pointer", background:"#eff6ff", color:"#0ea5e9" }}>
                ↩ Reopen
              </button>
              <button onClick={() => { onDelete(r.id); setSelected(null); }}
                style={{ border:"1px solid #fee2e2", borderRadius:8, padding:"8px 14px",
                  fontSize:13, fontWeight:600, cursor:"pointer", background:"#fff5f5", color:"#dc2626" }}>
                🗑 Delete
              </button>
            </div>
          </div>
        </div>

        <div style={{ display:"flex", gap:8, marginBottom:14 }}>
          <StatBox value={points.length} label="Points" color="#0ea5e9" />
          <StatBox value={pass} label="Pass" color="#16a34a" />
          <StatBox value={fails} label="Fails" color="#dc2626" />
          <StatBox value={flags} label="Flags" color="#d97706" />
        </div>

        {points.map((p, idx) => {
          const allItems = getChecks(p.sectionType);
          const issues = allItems.filter(i => p.checks[i.id]?.status === "fail" || p.checks[i.id]?.status === "flag");
          const passes = allItems.filter(i => p.checks[i.id]?.status === "pass");
          const pFails = issues.filter(i => p.checks[i.id]?.status === "fail").length;
          const pFlags = issues.filter(i => p.checks[i.id]?.status === "flag").length;
          const typeColor = p.sectionType==="Aerial" ? {bg:"#dbeafe",text:"#1d4ed8"} :
            p.sectionType==="Underground" ? {bg:"#dcfce7",text:"#166534"} : {bg:"#f3e8ff",text:"#7c3aed"};

          return (
            <div key={p.id} style={{ ...card, marginBottom:10,
              borderLeft:`4px solid ${pFails>0?"#dc2626":pFlags>0?"#d97706":"#16a34a"}` }}>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:8 }}>
                <div style={{ display:"flex", alignItems:"center", gap:8 }}>
                  <span style={{ width:24, height:24, background:"#0f172a", color:"#fff", borderRadius:"50%",
                    display:"flex", alignItems:"center", justifyContent:"center", fontSize:11, fontWeight:800 }}>
                    {idx+1}
                  </span>
                  <span style={{ fontWeight:700, fontSize:14 }}>{p.chainage||"—"}</span>
                  {p.landmark && <span style={{ fontSize:12, color:"#6b7280" }}>{p.landmark}</span>}
                  <Pill color={typeColor.text} bg={typeColor.bg}>{p.sectionType}</Pill>
                  {p.trenchMethod && <Pill color="#475569" bg="#f1f5f9">{p.trenchMethod}</Pill>}
                  {p.depth && <Pill color="#475569" bg="#f1f5f9">⬇ {p.depth}m</Pill>}
                </div>
                <div style={{ display:"flex", gap:6 }}>
                  <span style={{ fontSize:11, color:"#16a34a", fontWeight:700 }}>✓{passes.length}</span>
                  {pFails>0 && <Pill color="#991b1b" bg="#fee2e2">✗{pFails}</Pill>}
                  {pFlags>0 && <Pill color="#92400e" bg="#fef3c7">⚑{pFlags}</Pill>}
                </div>
              </div>
              {issues.map(item => {
                const res = p.checks[item.id];
                return (
                  <div key={item.id} style={{ fontSize:12, marginBottom:6, paddingLeft:10,
                    borderLeft:`2px solid ${res.status==="fail"?"#dc2626":"#d97706"}` }}>
                    <span style={{ fontWeight:700, color:res.status==="fail"?"#dc2626":"#d97706" }}>
                      {res.status==="fail"?"✗":"⚑"}
                    </span>{" "}{item.label}
                    {res.note && <div style={{ color:"#6b7280", fontStyle:"italic", marginTop:2 }}>📝 {res.note}</div>}
                  </div>
                );
              })}
              {p.note && <div style={{ fontSize:12, color:"#6b7280", marginTop:6, fontStyle:"italic" }}>📌 {p.note}</div>}
            </div>
          );
        })}
      </div>
    );
  }

  return (
    <div>
      {/* Filters */}
      <div style={card}>
        <div style={{ fontSize:13, fontWeight:800, color:"#0f172a", marginBottom:12 }}>🔍 Filter</div>
        <input style={{ ...inp, marginBottom:10 }} placeholder="Search route name, district, location…"
          value={search} onChange={e => setSearch(e.target.value)} />
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10, marginBottom:10 }}>
          <div>
            <label style={lbl}>Date from</label>
            <input style={inp} type="date" value={dateFrom} onChange={e => setDateFrom(e.target.value)} />
          </div>
          <div>
            <label style={lbl}>Date to</label>
            <input style={inp} type="date" value={dateTo} onChange={e => setDateTo(e.target.value)} />
          </div>
        </div>
        {(search||dateFrom||dateTo) && (
          <button onClick={() => { setSearch(""); setDateFrom(""); setDateTo(""); }}
            style={{ border:"1px solid #fee2e2", borderRadius:7, padding:"6px 14px", fontSize:12,
              fontWeight:600, cursor:"pointer", background:"#fff5f5", color:"#dc2626" }}>
            ✕ Clear filters
          </button>
        )}
      </div>

      <div style={{ fontSize:13, color:"#64748b", marginBottom:12 }}>
        {filtered.length} of {routes.length} route{routes.length!==1?"s":""}
      </div>

      {filtered.length === 0 && routes.length === 0 && (
        <div style={{ ...card, textAlign:"center", padding:"48px 20px" }}>
          <div style={{ fontSize:36, marginBottom:12 }}>🗺</div>
          <div style={{ fontSize:15, fontWeight:700, color:"#374151" }}>No routes saved yet</div>
          <div style={{ fontSize:13, color:"#94a3b8", marginTop:6 }}>
            Complete a route and tap "Save to History"
          </div>
        </div>
      )}

      {filtered.length === 0 && routes.length > 0 && (
        <div style={{ ...card, textAlign:"center", padding:"40px 20px", color:"#94a3b8", fontSize:14 }}>
          No routes match your filters.
        </div>
      )}

      {/* Export all */}
      {filtered.length > 0 && (
        <button onClick={() => exportToXLSX(filtered, `fiber-routes-${new Date().toISOString().split("T")[0]}.xlsx`)}
          style={{ width:"100%", border:"1px solid #0f172a", borderRadius:10, padding:"12px",
            fontSize:14, fontWeight:700, cursor:"pointer", background:"#0f172a", color:"#fff", marginBottom:12 }}>
          ⬇ Export All Filtered Routes (.xlsx)
        </button>
      )}

      {filtered.map(r => {
        const points = r.points||[];
        const fails = points.reduce((a,p)=>a+Object.values(p.checks||{}).filter(c=>c.status==="fail").length,0);
        const flags = points.reduce((a,p)=>a+Object.values(p.checks||{}).filter(c=>c.status==="flag").length,0);
        return (
          <div key={r.id} onClick={() => setSelected(r.id)} style={{ ...card, cursor:"pointer",
            borderLeft:`4px solid ${fails>0?"#dc2626":flags>0?"#d97706":"#7c3aed"}`,
            transition:"box-shadow 0.15s" }}
            onMouseEnter={e=>e.currentTarget.style.boxShadow="0 4px 14px rgba(0,0,0,0.1)"}
            onMouseLeave={e=>e.currentTarget.style.boxShadow="none"}>
            <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start" }}>
              <div style={{ flex:1 }}>
                <div style={{ fontSize:15, fontWeight:800, color:"#0f172a" }}>{r.routeName||"Unnamed Route"}</div>
                <div style={{ fontSize:12, color:"#6b7280", marginTop:3 }}>
                  {r.date}
                  {(r.startTime||r.endTime) && " · "+(r.startTime||"")+(r.startTime&&r.endTime?" – ":"")+(r.endTime||"")}
                  {r.district&&" · "+r.district}
                  {(r.from&&r.to)&&" · "+r.from+" → "+r.to}
                  {r.distance&&" · "+r.distance+"km"}
                </div>
                <div style={{ fontSize:11, color:"#94a3b8", marginTop:2 }}>
                  {points.length} point{points.length!==1?"s":""}
                  {r.archivedAt && " · Saved "+new Date(r.archivedAt).toLocaleDateString()}
                </div>
              </div>
              <div style={{ display:"flex", gap:6, alignItems:"center", marginLeft:10, flexShrink:0 }}>
                {fails>0 && <Pill color="#991b1b" bg="#fee2e2">✗{fails}</Pill>}
                {flags>0 && <Pill color="#92400e" bg="#fef3c7">⚑{flags}</Pill>}
                {fails===0&&flags===0 && <Pill color="#166534" bg="#dcfce7">✓ OK</Pill>}
                <span style={{ color:"#94a3b8", fontSize:16 }}>›</span>
              </div>
            </div>
          </div>
        );
      })}
    </div>
  );
}

// ─── Main App ─────────────────────────────────────────────────────────────────
export default function App() {
  const [screen, setScreen] = useState("active"); // active | history
  const [route, setRoute] = useState(makeRoute());
  const [history, setHistory] = useState([]);
  const [syncStatus, setSyncStatus] = useState("loading");
  const [isLoaded, setIsLoaded] = useState(false);
  const saveTimer = useRef(null);
  const routeRef = useRef(route);
  useEffect(() => { routeRef.current = route; }, [route]);

  // Load on mount
  useEffect(() => {
    dbLoad().then(({ active, archived }) => {
      if (active.length > 0) setRoute(active[0]);
      if (archived.length > 0) setHistory(archived);
      setIsLoaded(true);
      setSyncStatus("idle");
    }).catch(() => { setIsLoaded(true); setSyncStatus("error"); });
  }, []);

  // Auto-save active route
  const saveActive = useCallback((r) => {
    if (!isLoaded) return;
    setSyncStatus("saving");
    clearTimeout(saveTimer.current);
    saveTimer.current = setTimeout(() => {
      dbUpsert(r, false).then(() => setSyncStatus("saved")).catch(() => setSyncStatus("error"));
    }, 1200);
  }, [isLoaded]);

  const handleChange = useCallback((updated) => {
    setRoute(updated);
    saveActive(updated);
  }, [saveActive]);

  const handleSaveToHistory = useCallback(async () => {
    if (!routeRef.current.routeName?.trim()) {
      alert("Please enter a Route Name before saving.");
      return;
    }
    const archived = { ...routeRef.current, archivedAt: new Date().toISOString() };
    // Replace if same id already in history, else prepend
    setHistory(prev => {
      const exists = prev.findIndex(r => r.id === archived.id);
      return exists >= 0 ? prev.map((r,i) => i===exists ? archived : r) : [archived, ...prev];
    });
    await dbUpsert(archived, true);
    await dbDelete(String(archived.id) + "-active"); // cleanup old key if any
    // fresh route
    const fresh = makeRoute();
    setRoute(fresh);
    await dbUpsert(fresh, false);
    setSyncStatus("saved");
    setScreen("history");
  }, []);

  const handleReopen = useCallback(async (id) => {
    const r = history.find(x => x.id === id);
    if (!r) return;
    const { archivedAt, ...data } = r;
    setRoute(data);
    saveActive(data);
    setScreen("active");
  }, [history, saveActive]);

  const handleDelete = useCallback(async (id) => {
    if (!confirm("Delete this route from history?")) return;
    setHistory(prev => prev.filter(r => r.id !== id));
    await dbDelete(String(id));
  }, []);

  const syncColor = { saving:"#94a3b8", saved:"#16a34a", error:"#dc2626", loading:"#94a3b8" }[syncStatus] || "#94a3b8";
  const syncLabel = { saving:"⏳ Saving…", saved:"✓ Saved", error:"⚠ Error", loading:"⏳ Loading…" }[syncStatus] || "";

  return (
    <ErrorBoundary>
      <div style={{ fontFamily:"'Inter','Segoe UI',system-ui,sans-serif", background:"#f1f5f9",
        minHeight:"100vh", maxWidth:640, margin:"0 auto" }}>

        {/* Header */}
        <div style={{ background:"linear-gradient(135deg,#0f172a,#1e3a5f)", color:"#fff",
          padding:"16px 18px", position:"sticky", top:0, zIndex:100,
          boxShadow:"0 2px 12px rgba(0,0,0,0.15)" }}>
          <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between" }}>
            <div>
              <div style={{ fontSize:17, fontWeight:900, letterSpacing:"-0.02em" }}>🔵 Fiber Route Inspector</div>
              <div style={{ fontSize:11, color:"#94a3b8", marginTop:2 }}>
                {route.routeName ? route.routeName : "No active route"}
                {syncLabel && <span style={{ color:syncColor, marginLeft:8 }}>{syncLabel}</span>}
              </div>
            </div>
            {screen === "active" && (
              <div style={{ display:"flex", gap:6, alignItems:"center" }}>
                {route.points?.length > 0 && (
                  <>
                    {Object.values(route.points.reduce((a,p)=>({...a,...p.checks}),{})).filter(r=>r.status==="fail").length > 0 && (
                      <span style={{ background:"#dc2626", color:"#fff", borderRadius:999,
                        padding:"3px 10px", fontSize:12, fontWeight:700 }}>
                        ✗ {Object.values(route.points.reduce((a,p)=>({...a,...p.checks}),{})).filter(r=>r.status==="fail").length}
                      </span>
                    )}
                  </>
                )}
              </div>
            )}
          </div>
        </div>

        {/* Nav */}
        <div style={{ display:"flex", background:"#fff", borderBottom:"1px solid #e5e7eb",
          position:"sticky", top:61, zIndex:99 }}>
          {[
            { id:"active", label:"Current Route" },
            { id:"history", label:`History (${history.length})` },
          ].map(t => (
            <button key={t.id} onClick={() => setScreen(t.id)} style={{
              flex:1, padding:"13px 8px", fontSize:13, fontWeight:700, border:"none",
              background:"none", cursor:"pointer",
              borderBottom: screen===t.id ? "3px solid #7c3aed" : "3px solid transparent",
              color: screen===t.id ? "#7c3aed" : "#64748b",
              transition:"all 0.15s",
            }}>{t.label}</button>
          ))}
        </div>

        {/* Body */}
        <div style={{ padding:"16px 14px", paddingBottom:40 }}>
          {syncStatus === "loading" ? (
            <div style={{ textAlign:"center", padding:"60px 0", color:"#64748b", fontSize:14 }}>
              ⏳ Loading your data…
            </div>
          ) : screen === "active" ? (
            <ActiveScreen route={route} onChange={handleChange} onSaveToHistory={handleSaveToHistory} />
          ) : (
            <HistoryScreen routes={history} onReopen={handleReopen} onDelete={handleDelete} />
          )}
        </div>
      </div>
    </ErrorBoundary>
  );
}
