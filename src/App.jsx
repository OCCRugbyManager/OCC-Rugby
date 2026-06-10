import { supabase } from './supabase.js'
import { useState, useEffect, useMemo, useCallback, useRef } from "react";
import { LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, BarChart, Bar, LabelList, PieChart, Pie, Cell, Legend } from "recharts";
import { Users, ClipboardCheck, BarChart3, UserCog, LogOut, Plus, Trash2, Edit2, Download, X, Shield, Upload, FileSpreadsheet, UserX } from "lucide-react";
import * as XLSX from "xlsx";

// ---------- THEME ----------
const C = {
  bg: "#071320", bg2: "#0a1e30", card: "#0e2640", card2: "#132f50",
  border: "#1a3d5c", text: "#ddeeff", muted: "#6b90b0",
  blue: "#2563a8", blueL: "#4a8fd4", green: "#1a6b3a", greenL: "#2a9a54",
  greenText: "#3dbf6a", accent: "#1e7a42",
};

const STATUSES = [
  { code: "A",  label: "Asistió",                       short: "Asistió",      present: true,  color: "#1e7a42" },
  { code: "AD", label: "Asistió y entrenó diferenciado", short: "Diferenciado", present: true,  color: "#0e7490" },
  { code: "AN", label: "Asistió y no entrenó",           short: "No entrenó",   present: true,  color: "#92620a" },
  { code: "NA", label: "No Asistió",                     short: "Ausente",      present: false, color: "#9b1c1c" },
  { code: "NS", label: "No Asistió (Selección)",         short: "Selección",    present: false, color: "#6b21a8" },
];
const STATUS_MAP = Object.fromEntries(STATUSES.map((s) => [s.code, s]));
const PUESTOS = ["Backs", "Fws", "1° Línea"];
const TIERS = ["Tier 1", "Tier 2"];
const RED_WEEKS = new Set([7, 13, 19, 20, 27, 32]);
const EXTRA_MON = new Set([2, 3, 4, 5, 6]);
const WEEK1 = new Date(2026, 1, 16);
const MAX_WEEK = 40;

function fmt(d) { return ("0" + d.getDate()).slice(-2) + "/" + ("0" + (d.getMonth() + 1)).slice(-2); }
function addD(base, n) { const d = new Date(base); d.setDate(base.getDate() + n); return d; }
function genSessions() {
  const list = [];
  for (let w = 1; w <= MAX_WEEK; w++) {
    if (RED_WEEKS.has(w)) continue;
    const mon = addD(WEEK1, (w - 1) * 7);
    if (RED_WEEKS.has(w - 1) || EXTRA_MON.has(w)) list.push({ id: `S${w}-LUN`, week: w, dia: "Lunes", fecha: fmt(mon), ts: mon.getTime() });
    if (w === 1) {
      const wed = addD(mon, 2), thu = addD(mon, 3);
      list.push({ id: "S1-MIE", week: 1, dia: "Miércoles", fecha: fmt(wed), ts: wed.getTime() });
      list.push({ id: "S1-JUE", week: 1, dia: "Jueves",    fecha: fmt(thu), ts: thu.getTime() });
    } else {
      const tue = addD(mon, 1), thu = addD(mon, 3);
      list.push({ id: `S${w}-MAR`, week: w, dia: "Martes", fecha: fmt(tue), ts: tue.getTime() });
      list.push({ id: `S${w}-JUE`, week: w, dia: "Jueves", fecha: fmt(thu), ts: thu.getTime() });
    }
  }
  return list;
}
const SESSIONS = genSessions();
const SESSION_BY_ID = Object.fromEntries(SESSIONS.map((s) => [s.id, s]));

const IMPORT_FILE = "OCC Rugby 2026  Asistencias  04JUN26.xlsx";
const norm = (s) => (s == null ? "" : s.toString()).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();

function classifyHeader(h) {
  const n = norm(h);
  if (!n) return "ignore";
  if (n.includes("apellido")) return "apellido";
  if (n.includes("apodo") || n.includes("sobrenombre") || n.includes("nick")) return "apodo";
  if (n.includes("nombre completo") || n === "jugador" || n.includes("nombre y apellido")) return "fullname";
  if (n.includes("puesto") || n.includes("posicion")) return "puesto";
  if (n.includes("categoria") || n.includes("tier") || n === "cat") return "tier";
  if (n === "nombre" || n.startsWith("nombre")) return "nombre";
  if (n.includes("total") || n.includes("porcentaje") || n.includes("%") || n.includes("promedio") || n.includes("prom") || n.includes("asistencia gral")) return "ignore";
  return "session";
}
function matchByDate(y, m, d) {
  const f = SESSIONS.find((s) => { const dt = new Date(s.ts); return dt.getFullYear() === y && dt.getMonth() === m && dt.getDate() === d; });
  return f ? f.id : null;
}
const PRESET_DATES = [
  { d: [2026, 2, 26], st: "cancelled" },
  { d: [2026, 3, 21], st: "cancelled" },
  { d: [2026, 3, 16], st: "norecord" },
  { d: [2026, 4,  5], st: "norecord" },
  { d: [2026, 4, 26], st: "norecord" },
];
const PRESET_STATUS = {};
PRESET_DATES.forEach(({ d, st }) => { const id = matchByDate(d[0], d[1], d[2]); if (id) PRESET_STATUS[id] = st; });
function sessStatus(data, id) { const v = data.sessionStatus[id]; return v !== undefined ? v : (PRESET_STATUS[id] || "normal"); }
function parseSessionId(h) {
  if (h instanceof Date) return matchByDate(h.getFullYear(), h.getMonth(), h.getDate());
  const n = norm(h);
  if (!n) return null;
  const wk = n.match(/sem\w*\s*(\d+)/) || n.match(/\bs\s*(\d+)\b/);
  let day = null;
  if (/lun/.test(n)) day = "LUN";
  else if (/jue/.test(n)) day = "JUE";
  else if (/mar/.test(n)) day = "MAR";
  else if (/mie|mié/.test(n)) day = "MIE";
  if (wk && day) { const id = `S${wk[1]}-${day}`; if (SESSION_BY_ID[id]) return id; }
  const dm = n.match(/(\d{1,2})[\/\-.](\d{1,2})(?:[\/\-.](\d{2,4}))?/);
  if (dm) {
    const d2 = +dm[1], m2 = +dm[2] - 1;
    const y2 = dm[3] ? (+dm[3] < 100 ? 2000 + +dm[3] : +dm[3]) : 2026;
    const id = matchByDate(y2, m2, d2); if (id) return id;
  }
  return null;
}
function guessStatus(v) {
  const n = norm(v);
  if (!n) return "ignore";
  if (n.includes("diferenciado") || n === "ad" || n === "a/d") return "AD";
  if (n.includes("no entreno") || n === "an") return "AN";
  if (n.includes("seleccion") || n === "ns" || n === "sel") return "NS";
  if (["a", "si", "sí", "x", "✓", "p", "presente", "1", "asistio", "asistió"].includes(n)) return "A";
  if (["na", "no", "f", "falta", "ausente", "0"].includes(n)) return "NA";
  if (n.includes("asisti")) return "A";
  return "ignore";
}
function mapPuesto(raw) {
  const n = norm(raw);
  if (n.includes("back")) return "Backs";
  if (n.includes("1") || n.includes("linea") || n.includes("primera")) return "1° Línea";
  if (n.includes("fw") || n.includes("forward") || n.includes("delant") || n.includes("fwd")) return "Fws";
  return raw ? raw.toString().trim() : PUESTOS[0];
}

// apellido, nombre display helper
function displayName(p) { return `${p.apellido}, ${p.nombre}`.trim().replace(/^,\s*/, ""); }

// Per-player name correction — called on import AND on every storage load
function fixPlayerName(nombre, apellido, apodo) {
  apodo = apodo || "";
  const n = norm(nombre), a = norm(apellido);

  // Geronimo Juan: keep exactly as-is
  if (n === "geronimo" || a === "juan" && n === "geronimo") return { nombre, apellido, apodo };

  // Martin Horacio Gonzalez → Martin Gonzalez (drop middle name "Horacio")
  if (a.includes("gonzalez") && (n === "martin" || n.startsWith("martin"))) {
    const realApellido = apellido.trim().split(/\s+/).find(w => norm(w).includes("gonzalez")) || "Gonzalez";
    return { nombre: "Martin", apellido: realApellido, apodo };
  }

  // Abuelo Azambuja (any variation) → Martin Azambuja, apodo=Abuelo
  if (n.includes("azambuja") || a.includes("azambuja")) {
    return { nombre: "Martin", apellido: "Azambuja", apodo: apodo || "Abuelo" };
  }
  if (n === "abuelo" || ap_has(apodo, "abuelo")) {
    // only if related to Azambuja
    if (a.includes("azambuja")) return { nombre: "Martin", apellido: "Azambuja", apodo: "Abuelo" };
  }

  // Pepe Nacho Garcia — "Pepe Nacho" is the nombre
  // Handles: nombre="Pepe" apellido="nacho Garcia" OR nombre="Pepe" apellido="Garcia" apodo has nacho
  const full = (nombre + " " + apellido + " " + apodo).toLowerCase();
  if (full.includes("pepe") && full.includes("garcia")) {
    const cleanApodo = apodo.replace(/pepe\s*nacho/i,"").replace(/\bnacho\b/i,"").replace(/\bpepe\b/i,"").trim();
    return { nombre: "Pepe Nacho", apellido: "Garcia", apodo: cleanApodo };
  }

  // Auto-fix: nombre="Juan" only, apellido="SecondName RealSurname"
  // e.g. nombre="Juan" apellido="Alfonso Arin" → nombre="Juan Alfonso" apellido="Arin"
  if (n === "juan" && apellido.trim().includes(" ")) {
    const parts = apellido.trim().split(/\s+/);
    const secondName = parts[0];
    const realApellido = parts.slice(1).join(" ");
    if (realApellido) return { nombre: `Juan ${secondName}`, apellido: realApellido, apodo };
  }

  return { nombre, apellido, apodo };
}
function ap_has(str, sub) { return norm(str).includes(sub); }

// Apply fixPlayerName to all players — used on every storage load
function migratePlayerNames(d) {
  if (!d.players || d.players.length === 0) return d;
  const fixed = d.players.map((p) => {
    const f = fixPlayerName(p.nombre || "", p.apellido || "", p.apodo || "");
    return { ...p, ...f };
  });
  return { ...d, players: fixed };
}

const ROLE_LABEL = { admin: "Administrador", marcador: "Marcador", viewer: "Visualizador" };

// ---------- SHAMROCK IMAGE ----------
// ---------- SHAMROCK IMAGE ----------
const TREBOL_B64 = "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";
function Shamrock({ size = 28, opacity = 1 }) {
  return <img src={`data:image/jpeg;base64,${TREBOL_B64}`} width={size} height={size} style={{ opacity, objectFit: "contain", display: "block" }} alt="OCC" />;
}

// ---------- APP ----------
export default function App() {
  const [data, setData]           = useState(null);
  const [loading, setLoading]     = useState(true);
  const [currentUser, setCurrentUser] = useState(null);
  const [tab, setTab]             = useState("marcar");

  // Load all data from Supabase
  useEffect(() => {
    (async () => {
      try {
        const [playersRes, attendanceRes, sessionStatusRes, usersRes] = await Promise.all([
          supabase.from("players").select("*"),
          supabase.from("attendance").select("*"),
          supabase.from("session_status").select("*"),
          supabase.from("users").select("*"),
        ]);

        // Build attendance object: { session_id: { player_id: code } }
        const attendance = {};
        for (const row of (attendanceRes.data || [])) {
          if (!attendance[row.session_id]) attendance[row.session_id] = {};
          attendance[row.session_id][row.player_id] = row.code;
        }

        // Build sessionStatus object: { session_id: status }
        const sessionStatus = {};
        for (const row of (sessionStatusRes.data || [])) {
          sessionStatus[row.session_id] = row.status;
        }

        const rawPlayers = (playersRes.data || []).map(p => ({
          id: p.id, nombre: p.nombre, apellido: p.apellido,
          apodo: p.apodo || "", puesto: p.puesto, tier: p.tier, activo: p.activo !== false,
        }));

        // Apply name corrections
        const players = rawPlayers.map(p => {
          const f = fixPlayerName(p.nombre || "", p.apellido || "", p.apodo || "");
          return { ...p, ...f };
        });

        const users = (usersRes.data || []).map(u => ({
          user: u.username, pin: u.pin, role: u.role, name: u.name,
        }));

        // Fallback admin if no users in DB yet
        if (users.length === 0) {
          users.push({ user: "admin", pin: "1234", role: "admin", name: "Juan Martín Ovalle" });
        }

        const d = { players, attendance, sessionStatus, users };
        setData(d);

        // Restore session from localStorage
        try {
          const saved = localStorage.getItem("occ-rugby-user");
          if (saved) {
            const s = JSON.parse(saved);
            const m = users.find(x => x.user === s.user && x.pin === s.pin);
            if (m) setCurrentUser(m);
          }
        } catch (e) {}

      } catch (err) {
        console.error("Error loading data:", err);
        // Fallback empty state
        setData({ players: [], attendance: {}, sessionStatus: {},
          users: [{ user: "admin", pin: "1234", role: "admin", name: "Juan Martín Ovalle" }] });
      }
      setLoading(false);
    })();
  }, []);

  // persist: syncs local state AND Supabase
  const persist = useCallback(async (next) => {
    setData(next);
    // We don't bulk-write here — individual operations handle Supabase writes.
    // This keeps local state in sync for instant UI updates.
  }, []);

  // Supabase write helpers (called from child components)
  const db = {
    // Players
    upsertPlayer: async (p) => {
      await supabase.from("players").upsert({
        id: p.id, nombre: p.nombre, apellido: p.apellido,
        apodo: p.apodo || "", puesto: p.puesto, tier: p.tier, activo: p.activo !== false,
      });
    },
    deletePlayer: async (id) => {
      await supabase.from("players").delete().eq("id", id);
      await supabase.from("attendance").delete().eq("player_id", id);
    },
    importPlayers: async (players, attendance) => {
      // Delete all existing players and attendance first
      await supabase.from("attendance").delete().neq("session_id", "__never__");
      await supabase.from("players").delete().neq("id", "__never__");
      // Insert new players
      if (players.length > 0) {
        await supabase.from("players").insert(players.map(p => ({
          id: p.id, nombre: p.nombre, apellido: p.apellido,
          apodo: p.apodo || "", puesto: p.puesto, tier: p.tier, activo: true,
        })));
      }
      // Insert attendance records
      const rows = [];
      for (const [sid, playerMap] of Object.entries(attendance)) {
        for (const [pid, code] of Object.entries(playerMap)) {
          rows.push({ session_id: sid, player_id: pid, code });
        }
      }
      if (rows.length > 0) {
        // Insert in batches of 500
        for (let i = 0; i < rows.length; i += 500) {
          await supabase.from("attendance").insert(rows.slice(i, i + 500));
        }
      }
    },
    // Attendance
    setAttendance: async (sessionId, playerId, code) => {
      if (code == null) {
        await supabase.from("attendance").delete()
          .eq("session_id", sessionId).eq("player_id", playerId);
      } else {
        await supabase.from("attendance").upsert({ session_id: sessionId, player_id: playerId, code });
      }
    },
    // Session status
    setSessionStatus: async (sessionId, status) => {
      await supabase.from("session_status").upsert({ session_id: sessionId, status });
    },
    // Users
    upsertUser: async (u) => {
      await supabase.from("users").upsert({ username: u.user, pin: u.pin, role: u.role, name: u.name });
    },
    deleteUser: async (username) => {
      await supabase.from("users").delete().eq("username", username);
    },
  };

  const doLogin = (u) => {
    setCurrentUser(u);
    try { localStorage.setItem("occ-rugby-user", JSON.stringify({ user: u.user, pin: u.pin })); } catch (e) {}
  };
  const doLogout = () => {
    setCurrentUser(null);
    try { localStorage.removeItem("occ-rugby-user"); } catch (e) {}
  };

  if (loading) return (
    <div style={{ background: C.bg, color: C.muted, minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center", flexDirection: "column", gap: 12 }}>
      <div style={{ width: 44, height: 44, borderRadius: 10, overflow: "hidden" }}>
        <img src={`data:image/jpeg;base64,${TREBOL_B64}`} width={44} height={44} style={{ objectFit: "cover" }} alt="OCC" />
      </div>
      <div style={{ fontSize: 13 }}>Cargando…</div>
    </div>
  );
  if (!currentUser) return <Login data={data} onLogin={doLogin} />;

  const role = currentUser.role;
  const can  = { mark: role === "admin" || role === "marcador", editPlayers: role === "admin", users: role === "admin" };
  const tabs = [
    { id: "marcar",    label: "Asistencia", icon: ClipboardCheck, show: true },
    { id: "jugadores", label: "Jugadores",  icon: Users,          show: true },
    { id: "reportes",  label: "Reportes",   icon: BarChart3,      show: true },
    { id: "usuarios",  label: "Usuarios",   icon: UserCog,        show: can.users },
  ].filter(t => t.show);

  return (
    <div style={{ background: C.bg, color: C.text, fontFamily: "'Inter', system-ui, -apple-system, sans-serif" }} className="min-h-screen">
      {/* HEADER */}
      <div style={{ background: C.bg2, borderBottom: `1px solid ${C.border}` }} className="px-4 py-3 flex items-center justify-between sticky top-0 z-20">
        <div className="flex items-center gap-3">
          <img src={`data:image/jpeg;base64,${TREBOL_B64}`} width={34} height={34} style={{ borderRadius: 8, objectFit: "cover", display: "block", flexShrink: 0 }} alt="OCC" />
          <div>
            <div className="font-bold leading-tight" style={{ fontSize: 13, letterSpacing: "0.02em" }}>Control Asistencias OCC 2026</div>
            <div style={{ color: C.muted, fontSize: 11, letterSpacing: "0.03em" }}>Plantel superior · Rugby</div>
          </div>
        </div>
        <div className="flex items-center gap-3">
          <div className="text-right hidden sm:block">
            <div style={{ fontSize: 12, fontWeight: 600 }}>{currentUser.name}</div>
            <div style={{ color: C.greenText, fontSize: 11 }}>{ROLE_LABEL[role]}</div>
          </div>
          <button onClick={doLogout} style={{ background: C.card2, border: `1px solid ${C.border}` }} className="p-2 rounded-lg active:opacity-70"><LogOut size={15} /></button>
        </div>
      </div>

      <div className="p-3 pb-24 max-w-3xl mx-auto">
        {tab === "marcar"    && <Marcar    data={data} setData={setData} db={db} canMark={can.mark} />}
        {tab === "jugadores" && <Jugadores data={data} setData={setData} db={db} canEdit={can.editPlayers} />}
        {tab === "reportes"  && <Reportes  data={data} />}
        {tab === "usuarios"  && can.users && <Usuarios data={data} setData={setData} db={db} me={currentUser} />}
      </div>

      <div style={{ background: C.bg2, borderTop: `1px solid ${C.border}` }} className="fixed bottom-0 left-0 right-0 z-20">
        <div className="max-w-3xl mx-auto flex">
          {tabs.map(t => {
            const Ic = t.icon; const active = tab === t.id;
            return (
              <button key={t.id} onClick={() => setTab(t.id)} className="flex-1 py-2.5 flex flex-col items-center gap-0.5"
                style={{ color: active ? C.greenText : C.muted, borderTop: active ? `2px solid ${C.greenText}` : "2px solid transparent" }}>
                <Ic size={19} /><span style={{ fontSize: 11 }}>{t.label}</span>
              </button>
            );
          })}
        </div>
      </div>
    </div>
  );
}


// ---------- LOGIN ----------
function Login({ data, onLogin }) {
  const [user, setUser] = useState(""); const [pin, setPin] = useState(""); const [err, setErr] = useState("");
  const submit = () => {
    const m = data.users.find((u) => u.user.toLowerCase() === user.trim().toLowerCase() && u.pin === pin.trim());
    if (m) onLogin(m); else setErr("Usuario o PIN incorrecto");
  };
  return (
    <div style={{ background: C.bg, color: C.text }} className="min-h-screen flex items-center justify-center p-6">
      <div style={{ background: C.card, border: `1px solid ${C.border}` }} className="rounded-2xl p-6 w-full max-w-sm">
        <div className="flex items-center gap-3 mb-1">
          <img src={`data:image/jpeg;base64,${TREBOL_B64}`} width={44} height={44} style={{ borderRadius: 10, objectFit: "cover", display: "block", flexShrink: 0 }} alt="OCC" />
          <div>
            <div style={{ fontSize: 15, fontWeight: 700 }}>Control Asistencias OCC</div>
            <div style={{ color: C.muted, fontSize: 11 }}>Plantel superior · Rugby 2026</div>
          </div>
        </div>
        <p style={{ color: C.muted }} className="text-xs mb-5 mt-3">Ingresá para gestionar el plantel</p>
        <label style={{ color: C.muted }} className="text-xs">Usuario</label>
        <input value={user} onChange={(e) => setUser(e.target.value)} autoCapitalize="none" style={inpStyle2} className="mt-1 mb-3" placeholder="admin" />
        <label style={{ color: C.muted }} className="text-xs">PIN</label>
        <input value={pin} onChange={(e) => setPin(e.target.value)} type="password" onKeyDown={(e) => e.key === "Enter" && submit()} style={inpStyle2} className="mt-1 mb-2" placeholder="••••" />
        {err && <div style={{ color: "#f87171" }} className="text-xs mb-2">{err}</div>}
        <button onClick={submit} style={{ background: `linear-gradient(135deg, ${C.green} 0%, ${C.greenL} 100%)`, color: "#fff" }}
          className="w-full rounded-lg py-2.5 font-semibold text-sm mt-2 active:opacity-80">Ingresar</button>
        <p style={{ color: C.muted }} className="text-xs mt-4 text-center">Acceso inicial: <b>admin</b> / PIN <b>1234</b></p>
      </div>
    </div>
  );
}
const inpStyle2 = { background: C.bg2, border: `1px solid ${C.border}`, color: C.text, width: "100%", borderRadius: 8, padding: "8px 12px", fontSize: 14, outline: "none" };

// ---------- SHARED ----------
function Card({ children, className = "", style = {} }) {
  return <div style={{ background: C.card, border: `1px solid ${C.border}`, ...style }} className={`rounded-xl ${className}`}>{children}</div>;
}

function StatCard({ label, value, sub, accent }) {
  return (
    <div style={{
      background: `linear-gradient(160deg, ${C.card2} 0%, ${C.card} 100%)`,
      border: `1px solid ${C.border}`,
      borderRadius: 14,
      padding: "12px 10px 13px",
      flex: 1,
      minWidth: 0,
      textAlign: "center",
      display: "flex",
      flexDirection: "column",
      alignItems: "center",
      gap: 2,
    }}>
      <div style={{ color: C.muted, fontSize: 10, textTransform: "uppercase", letterSpacing: "0.05em", fontWeight: 600, lineHeight: 1.3 }}>{label}</div>
      <div style={{ color: accent ? C.greenText : C.blueL, fontSize: 30, fontWeight: 800, lineHeight: 1, letterSpacing: "-0.02em", marginTop: 4 }}>{value}</div>
      {sub && <div style={{ color: C.greenText, fontSize: 10, fontWeight: 700, marginTop: 2, background: "rgba(61,191,106,0.13)", borderRadius: 99, padding: "2px 8px" }}>{sub}</div>}
    </div>
  );
}

function fullName(p)    { return `${p.nombre} ${p.apellido}`.trim(); }
const inpStyle = { background: C.bg2, border: `1px solid ${C.border}`, color: C.text, width: "100%", borderRadius: 8, padding: "8px 12px", fontSize: 14, outline: "none" };
const selSmall = { background: C.bg2, border: `1px solid ${C.border}`, color: C.text, borderRadius: 7, padding: "5px 8px", fontSize: 12, outline: "none", width: "100%" };
function Field({ label, children }) { return <div className="mb-2"><label style={{ color: C.muted }} className="text-xs">{label}</label><div className="mt-1">{children}</div></div>; }
function Modal({ title, children, onClose, wide }) {
  return (
    <div className="fixed inset-0 z-40 flex items-end sm:items-center justify-center p-3" style={{ background: "rgba(0,0,0,.65)" }} onClick={onClose}>
      <div onClick={(e) => e.stopPropagation()} style={{ background: C.card, border: `1px solid ${C.border}` }} className={`rounded-2xl p-4 w-full ${wide ? "max-w-lg" : "max-w-sm"} max-h-[88vh] overflow-y-auto`}>
        <div className="flex items-center justify-between mb-3"><div className="font-bold">{title}</div><button onClick={onClose} style={{ color: C.muted }}><X size={20} /></button></div>
        {children}
      </div>
    </div>
  );
}

// ---------- MARCAR ----------
function Marcar({ data, setData, db, canMark }) {
  const activos = data.players.filter((p) => p.activo !== false);
  const now = Date.now();
  const defaultId = useMemo(() => { let best = SESSIONS[0]?.id, bd = Infinity; SESSIONS.forEach((s) => { const d = Math.abs(s.ts - now); if (d < bd) { bd = d; best = s.id; } }); return best; }, []);
  const [sid, setSid]         = useState(defaultId);
  const [search, setSearch]   = useState("");
  const [showAbsent, setShowAbsent] = useState(false);
  const playerRefs = useRef({});
  const listRef = useRef(null);
  const sStatus = sessStatus(data, sid);
  const att     = data.attendance[sid] || {};

  const setStatus = (pid, code) => {
    const next = JSON.parse(JSON.stringify(data));
    if (!next.attendance[sid]) next.attendance[sid] = {};
    const isSame = next.attendance[sid][pid] === code;
    if (isSame) { delete next.attendance[sid][pid]; db.setAttendance(sid, pid, null); }
    else { next.attendance[sid][pid] = code; db.setAttendance(sid, pid, code); }
    setData(next);
  };
  const setSessionStatus = (st) => {
    const next = JSON.parse(JSON.stringify(data));
    next.sessionStatus[sid] = st;
    setData(next);
    db.setSessionStatus(sid, st);
  };

  const scrollToPlayer = (pid) => {
    // Clear search so the player is visible
    setSearch("");
    setShowAbsent(false);
    // Use a small timeout so the list re-renders first
    setTimeout(() => {
      const el = playerRefs.current[pid];
      if (el) el.scrollIntoView({ behavior: "smooth", block: "center" });
    }, 80);
  };

  // sort by apellido
  const sorted = [...activos].sort((a, b) => displayName(a).localeCompare(displayName(b)));
  const filtered = sorted.filter((p) => { const q = search.toLowerCase(); return !q || displayName(p).toLowerCase().includes(q) || (p.apodo || "").toLowerCase().includes(q); });

  const marked  = Object.keys(att).length;
  const present = Object.values(att).filter((c) => STATUS_MAP[c]?.present).length;

  // absent = marked explicitly as NA, OR not marked at all
  const absentList = activos.filter((p) => {
    const code = att[p.id];
    return !code || code === "NA";
  }).sort((a, b) => displayName(a).localeCompare(displayName(b)));

  const byWeek = useMemo(() => { const m = {}; SESSIONS.forEach((s) => { (m[s.week] = m[s.week] || []).push(s); }); return m; }, []);

  return (
    <div className="space-y-3">
      <Card className="p-3">
        <label style={{ color: C.muted }} className="text-xs">Sesión de práctica</label>
        <select value={sid} onChange={(e) => setSid(e.target.value)} style={inpStyle} className="mt-1">
          {Object.keys(byWeek).map((w) => (<optgroup key={w} label={`Semana ${w}`}>{byWeek[w].map((s) => (<option key={s.id} value={s.id}>{`Sem ${s.week} · ${s.dia} ${s.fecha}`}</option>))}</optgroup>))}
        </select>
        <div className="flex gap-2 mt-2 flex-wrap">
          {[{ k: "normal", t: "Normal" }, { k: "cancelled", t: "Cancelada" }, { k: "norecord", t: "Sin registro" }].map((o) => (
            <button key={o.k} disabled={!canMark} onClick={() => setSessionStatus(o.k)}
              style={{ background: sStatus === o.k ? C.greenL : C.bg2, color: sStatus === o.k ? "#fff" : C.muted, border: `1px solid ${sStatus===o.k ? C.greenL : C.border}`, opacity: canMark ? 1 : 0.5 }}
              className="text-xs px-3 py-1.5 rounded-lg font-medium">{o.t}</button>
          ))}
        </div>
        {sStatus !== "normal" && <div style={{ color: "#fbbf24" }} className="text-xs mt-2">Sesión marcada como {sStatus === "cancelled" ? "Cancelada" : "Sin registro"}: no se computa en estadísticas.</div>}
      </Card>

      <div className="flex gap-2">
        <StatCard label="Marcados"  value={`${marked}/${activos.length}`} />
        <StatCard label="Presentes" value={present} accent />
      </div>

      <div className="flex gap-2">
        <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Buscar por apellido o apodo…"
          style={{ ...inpStyle, background: C.card, flex: 1 }} />
        <button onClick={() => setShowAbsent(!showAbsent)}
          style={{ background: showAbsent ? "#9b1c1c" : C.card2, color: showAbsent ? "#fff" : C.muted, border: `1px solid ${showAbsent ? "#9b1c1c" : C.border}`, borderRadius: 8, padding: "0 14px", fontSize: 12, fontWeight: 600, whiteSpace:"nowrap", display:"flex", alignItems:"center", gap:5 }}>
          <UserX size={14} /> Ausentes {absentList.length > 0 && <span style={{ background: "#9b1c1c", color:"#fff", borderRadius:99, padding:"1px 6px", fontSize:10 }}>{absentList.length}</span>}
        </button>
      </div>

      {showAbsent && (
        <Card className="p-3" style={{ borderColor: "#9b1c1c" }}>
          <div style={{ color: "#f87171", fontSize: 12, fontWeight: 600, marginBottom: 6 }}>Sin confirmar presencia ({absentList.length}) — <span style={{ color: C.muted, fontWeight: 400 }}>toca un nombre para ir a él</span></div>
          {absentList.length === 0
            ? <div style={{ color: C.muted, fontSize: 12 }}>¡Todos marcados!</div>
            : <div className="flex flex-wrap gap-1.5">
                {absentList.map((p) => (
                  <button key={p.id} onClick={() => scrollToPlayer(p.id)}
                    style={{ background: C.bg2, border: `1px solid ${att[p.id] === "NA" ? "#9b1c1c" : C.border}`, borderRadius: 6, padding: "3px 8px", fontSize: 11, color: att[p.id] === "NA" ? "#f87171" : C.muted, cursor: "pointer" }}>
                    {displayName(p)}{att[p.id] === "NA" ? " · NA" : ""}
                  </button>
                ))}
              </div>
          }
        </Card>
      )}

      {activos.length === 0 && <Card className="p-6 text-center"><span style={{ color: C.muted }} className="text-sm">No hay jugadores cargados. Andá a Jugadores e importá tu Excel.</span></Card>}

      <div className="space-y-2" ref={listRef}>
        {filtered.map((p) => {
          const cur = att[p.id];
          return (
            <div key={p.id} ref={(el) => { playerRefs.current[p.id] = el; }}>
              <Card className="p-3">
                <div className="flex items-center justify-between mb-2">
                  <div className="min-w-0">
                    <div className="font-semibold text-sm truncate">{displayName(p)}{p.apodo && <span style={{ color: C.blueL }} className="font-normal"> · {p.apodo}</span>}</div>
                    <div style={{ color: C.muted }} className="text-xs">{p.puesto} · {p.tier}</div>
                  </div>
                  {cur && <span style={{ background: STATUS_MAP[cur].color, color: "#fff" }} className="text-xs px-2 py-0.5 rounded-full font-semibold whitespace-nowrap">{STATUS_MAP[cur].short}</span>}
                </div>
                <div className="flex gap-1.5 flex-wrap">
                  {STATUSES.map((s) => (
                    <button key={s.code} disabled={!canMark || sStatus !== "normal"} onClick={() => setStatus(p.id, s.code)} title={s.label}
                      style={{ background: cur === s.code ? s.color : C.bg2, color: cur === s.code ? "#fff" : C.muted, border: `1px solid ${cur === s.code ? s.color : C.border}`, opacity: canMark && sStatus === "normal" ? 1 : 0.45 }}
                      className="text-xs px-2.5 py-1.5 rounded-lg font-medium flex-1 min-w-0">{s.code}</button>
                  ))}
                </div>
              </Card>
            </div>
          );
        })}
      </div>
      <Card className="p-3">
        <div style={{ color: C.muted }} className="text-xs font-medium mb-1.5">Referencia</div>
        <div className="space-y-1">
          {STATUSES.map((s) => (<div key={s.code} className="flex items-center gap-2 text-xs"><span style={{ background: s.color, color: "#fff" }} className="w-7 text-center rounded font-bold">{s.code}</span><span style={{ color: C.text }}>{s.label}</span><span style={{ color: s.present ? C.greenText : "#f87171" }} className="ml-auto">{s.present ? "presente" : "ausente"}</span></div>))}
        </div>
      </Card>
    </div>
  );
}

// ---------- JUGADORES ----------
function Jugadores({ data, setData, db, canEdit }) {
  const [editing, setEditing]   = useState(null);
  const [search, setSearch]     = useState("");
  const [importing, setImporting] = useState(false);
  const blank = { nombre: "", apellido: "", apodo: "", puesto: PUESTOS[0], tier: TIERS[0], activo: true };

  const save = (p) => {
    const next = JSON.parse(JSON.stringify(data));
    if (!p.id) p.id = "p_" + Date.now() + "_" + Math.floor(Math.random() * 999);
    const idx = next.players.findIndex(x => x.id === p.id);
    if (idx >= 0) next.players[idx] = p; else next.players.push(p);
    setData(next);
    db.upsertPlayer(p);
    setEditing(null);
  };
  const remove = (id) => {
    const next = JSON.parse(JSON.stringify(data));
    next.players = next.players.filter(x => x.id !== id);
    const newAtt = JSON.parse(JSON.stringify(next.attendance));
    for (const sid of Object.keys(newAtt)) { delete newAtt[sid][id]; }
    next.attendance = newAtt;
    setData(next);
    db.deletePlayer(id);
  };
  const list = data.players
    .filter((p) => { const q = search.toLowerCase(); return !q || displayName(p).toLowerCase().includes(q) || (p.apodo || "").toLowerCase().includes(q); })
    .sort((a, b) => displayName(a).localeCompare(displayName(b)));

  return (
    <div className="space-y-3">
      <div className="flex items-center justify-between gap-2">
        <div className="font-bold">Jugadores <span style={{ color: C.muted }} className="text-sm font-normal">({data.players.length})</span></div>
        {canEdit && (
          <div className="flex gap-2">
            <button onClick={() => setImporting(true)} style={{ background: C.card2, color: C.blueL, border: `1px solid ${C.border}` }} className="text-sm px-3 py-1.5 rounded-lg font-semibold flex items-center gap-1 active:opacity-80"><Upload size={15} /> Importar</button>
            <button onClick={() => setEditing({ ...blank })} style={{ background: `linear-gradient(135deg, ${C.green} 0%, ${C.greenL} 100%)`, color: "#fff" }} className="text-sm px-3 py-1.5 rounded-lg font-semibold flex items-center gap-1 active:opacity-80"><Plus size={15} /> Agregar</button>
          </div>
        )}
      </div>
      <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Buscar…" style={{ ...inpStyle, background: C.card }} />
      <div className="space-y-2">
        {list.map((p) => (
          <Card key={p.id} className="p-3 flex items-center justify-between">
            <div className="min-w-0">
              <div className="font-semibold text-sm truncate">{displayName(p)}{p.apodo && <span style={{ color: C.blueL }} className="font-normal"> · {p.apodo}</span>}{p.activo === false && <span style={{ color: "#f87171" }} className="text-xs"> · inactivo</span>}</div>
              <div className="flex gap-1.5 mt-1">
                <span style={{ background: C.card2, color: C.blueL }} className="text-xs px-2 py-0.5 rounded-full">{p.puesto}</span>
                <span style={{ background: C.card2, color: p.tier === "Tier 1" ? C.greenText : C.muted }} className="text-xs px-2 py-0.5 rounded-full">{p.tier}</span>
              </div>
            </div>
            {canEdit && (<div className="flex gap-1.5"><button onClick={() => setEditing({ ...p })} style={{ background: C.card2 }} className="p-2 rounded-lg"><Edit2 size={15} /></button><button onClick={() => remove(p.id)} style={{ background: C.card2, color: "#f87171" }} className="p-2 rounded-lg"><Trash2 size={15} /></button></div>)}
          </Card>
        ))}
      </div>

      {editing && (
        <Modal onClose={() => setEditing(null)} title={editing.id ? "Editar jugador" : "Nuevo jugador"}>
          <Field label="Nombre"><input value={editing.nombre} onChange={(e) => setEditing({ ...editing, nombre: e.target.value })} style={inpStyle} /></Field>
          <Field label="Apellido"><input value={editing.apellido} onChange={(e) => setEditing({ ...editing, apellido: e.target.value })} style={inpStyle} /></Field>
          <Field label="Apodo"><input value={editing.apodo} onChange={(e) => setEditing({ ...editing, apodo: e.target.value })} style={inpStyle} /></Field>
          <Field label="Puesto"><select value={editing.puesto} onChange={(e) => setEditing({ ...editing, puesto: e.target.value })} style={inpStyle}>{PUESTOS.map((x) => <option key={x}>{x}</option>)}</select></Field>
          <Field label="Categoría"><select value={editing.tier} onChange={(e) => setEditing({ ...editing, tier: e.target.value })} style={inpStyle}>{TIERS.map((x) => <option key={x}>{x}</option>)}</select></Field>
          <label className="flex items-center gap-2 text-sm mt-1" style={{ color: C.text }}><input type="checkbox" checked={editing.activo !== false} onChange={(e) => setEditing({ ...editing, activo: e.target.checked })} /> Activo</label>
          <button onClick={() => save(editing)} disabled={!editing.nombre || !editing.apellido} style={{ background: `linear-gradient(135deg, ${C.green} 0%, ${C.greenL} 100%)`, color: "#fff", opacity: (!editing.nombre || !editing.apellido) ? 0.5 : 1 }} className="w-full rounded-lg py-2.5 font-semibold text-sm mt-3">Guardar</button>
        </Modal>
      )}
      {canEdit && importing && <Importer data={data} setData={setData} db={db} onClose={() => setImporting(false)} />}
    </div>
  );
}

// ---------- IMPORTER ----------
const ROLE_OPTS = [["ignore","— Ignorar —"],["fullname","Nombre completo"],["nombre","Nombre"],["apellido","Apellido"],["apodo","Apodo"],["puesto","Puesto"],["tier","Categoría"],["session","Sesión"]];
const VAL_OPTS  = [["ignore","Ignorar"],["A","Asistió"],["AD","Diferenciado"],["AN","No entrenó"],["NA","Ausente"],["NS","Selección"]];

function Importer({ data, setData, db, onClose }) {
  const [stage, setStage]         = useState("loading");
  const [error, setError]         = useState("");
  const [sheets, setSheets]       = useState([]);
  const [sheetName, setSheetName] = useState("");
  const [rows, setRows]           = useState([]);
  const [headerIdx, setHeaderIdx] = useState(0);
  const [colRoles, setColRoles]   = useState([]);
  const [sessionMap, setSessionMap] = useState({});
  const [valueMap, setValueMap]   = useState({});
  const wbRef = useRef(null);

  const pickSheet = (wb, name) => {
    setSheetName(name);
    const arr = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: "", raw: false });
    let hIdx = 0;
    for (let i = 0; i < Math.min(6, arr.length); i++) { const j = (arr[i] || []).map(norm).join("|"); if (/apodo|puesto|categoria|tier|jugador|nombre|apellido/.test(j)) { hIdx = i; break; } }
    const headers = arr[hIdx] || [];
    const roles = headers.map((h) => classifyHeader(h));
    const sMap = {}; headers.forEach((h, i) => { if (roles[i] === "session") { const id = parseSessionId(h); if (id) sMap[i] = id; } });
    setRows(arr); setHeaderIdx(hIdx); setColRoles(roles); setSessionMap(sMap); setValueMap({});
  };
  const loadBuf = (buf) => {
    try { const wb = XLSX.read(buf, { type: "array", cellDates: true }); wbRef.current = wb; setSheets(wb.SheetNames); pickSheet(wb, wb.SheetNames[0]); setStage("map"); }
    catch (e) { setError("No pude leer el archivo: " + e.message); setStage("error"); }
  };
  useEffect(() => { (async () => { try { const buf = await window.fs.readFile(IMPORT_FILE); loadBuf(buf); } catch (e) { setStage("load"); } })(); }, []);
  const onFile = (e) => { const f = e.target.files[0]; if (!f) return; const rd = new FileReader(); rd.onload = () => loadBuf(new Uint8Array(rd.result)); rd.readAsArrayBuffer(f); };

  const headers = rows[headerIdx] || [];
  const distinctValues = useMemo(() => {
    const set = new Set();
    for (let r = headerIdx + 1; r < rows.length; r++) colRoles.forEach((role, i) => { if (role === "session") { const v = (rows[r]?.[i] ?? "").toString().trim(); if (v) set.add(v); } });
    return [...set];
  }, [rows, headerIdx, colRoles]);
  const eff = (v) => (valueMap[v] !== undefined ? valueMap[v] : guessStatus(v));

  const preview = useMemo(() => {
    let players = 0, cells = 0; const sids = new Set(Object.values(sessionMap).filter(Boolean));
    const fc = colRoles.indexOf("fullname"), nc = colRoles.indexOf("nombre"), ac = colRoles.indexOf("apellido");
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r]; if (!row) continue;
      const nm = fc >= 0 ? (row[fc] || "") : ((row[nc] || "") + " " + (row[ac] || ""));
      if (!nm.toString().trim()) continue; players++;
      colRoles.forEach((role, i) => { if (role === "session" && sessionMap[i]) { const v = (row[i] ?? "").toString().trim(); if (v) { const c = eff(v); if (c && c !== "ignore") cells++; } } });
    }
    return { players, sessions: sids.size, cells };
  }, [rows, headerIdx, colRoles, sessionMap, valueMap]);

  const doImport = () => {
    const next = JSON.parse(JSON.stringify(data)); next.players = []; next.attendance = {};
    const fc = colRoles.indexOf("fullname"), nc = colRoles.indexOf("nombre"), ac = colRoles.indexOf("apellido"),
          apc = colRoles.indexOf("apodo"), pc = colRoles.indexOf("puesto"), tc = colRoles.indexOf("tier");
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r]; if (!row) continue;
      let nombre = "", apellido = "";
      if (fc >= 0) { const parts = (row[fc] || "").toString().trim().split(/\s+/); if (!parts[0]) continue; nombre = parts[0]; apellido = parts.slice(1).join(" "); }
      else { nombre = (row[nc] || "").toString().trim(); apellido = (row[ac] || "").toString().trim(); if (ac < 0 && nombre.includes(" ")) { const p = nombre.split(/\s+/); nombre = p[0]; apellido = p.slice(1).join(" "); } }
      if (!nombre && !apellido) continue;
      const pid = "p_" + r + "_" + Math.floor(Math.random() * 9999);
      const tier = norm(row[tc]).includes("2") ? "Tier 2" : "Tier 1";
      let apodo = (row[apc] || "").toString().trim();
      // Apply name corrections before saving
      const fixed = fixPlayerName(nombre, apellido, apodo);
      nombre = fixed.nombre; apellido = fixed.apellido; apodo = fixed.apodo;
      next.players.push({ id: pid, nombre, apellido, apodo, puesto: mapPuesto(row[pc]), tier, activo: true });
      colRoles.forEach((role, i) => {
        if (role !== "session") return; const sid = sessionMap[i]; if (!sid) return;
        const raw = (row[i] ?? "").toString().trim(); if (!raw) return;
        const code = eff(raw); if (!code || code === "ignore") return;
        if (!next.attendance[sid]) next.attendance[sid] = {}; next.attendance[sid][pid] = code;
      });
    }
    setData(next);
    db.importPlayers(next.players, next.attendance).then(() => {
      // reload from DB to get consistent state
    });
    onClose();
  };

  const setRole = (i, v) => { const a = [...colRoles]; a[i] = v; setColRoles(a); };
  const hasName = colRoles.includes("fullname") || colRoles.includes("nombre");

  return (
    <Modal wide onClose={onClose} title="Importar desde Excel">
      {stage === "loading" && <div style={{ color: C.muted }} className="text-sm py-6 text-center">Leyendo archivo…</div>}
      {stage === "error"   && <div style={{ color: "#f87171" }} className="text-sm py-4">{error}</div>}
      {stage === "load" && (
        <div className="py-4 text-center">
          <FileSpreadsheet size={32} style={{ color: C.greenText }} className="mx-auto mb-2" />
          <p style={{ color: C.muted }} className="text-sm mb-3">No encontré el archivo automáticamente. Seleccionalo:</p>
          <label style={{ background: `linear-gradient(135deg, ${C.green} 0%, ${C.greenL} 100%)`, color: "#fff" }} className="inline-block rounded-lg px-4 py-2 font-semibold text-sm cursor-pointer">
            Elegir archivo .xlsx
            <input type="file" accept=".xlsx,.xls" onChange={onFile} className="hidden" />
          </label>
        </div>
      )}
      {stage === "map" && (
        <div className="space-y-4">
          {sheets.length > 1 && (<div><label style={{ color: C.muted }} className="text-xs">Hoja</label><select value={sheetName} onChange={(e) => pickSheet(wbRef.current, e.target.value)} style={inpStyle} className="mt-1">{sheets.map((s) => <option key={s}>{s}</option>)}</select></div>)}
          <div>
            <div className="text-sm font-semibold mb-2">1. Columnas detectadas</div>
            <div className="space-y-1.5 max-h-44 overflow-y-auto pr-1">
              {headers.map((h, i) => (
                <div key={i} className="flex items-center gap-2">
                  <div className="text-xs flex-1 truncate" style={{ color: C.text }}>{h?.toString() || <span style={{ color: C.muted }}>(col {i + 1})</span>}</div>
                  <select value={colRoles[i]} onChange={(e) => setRole(i, e.target.value)} style={{ ...inpStyle, width: 130, padding: "4px 8px", fontSize: 12 }}>{ROLE_OPTS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select>
                  {colRoles[i] === "session" && (
                    <select value={sessionMap[i] || ""} onChange={(e) => setSessionMap({ ...sessionMap, [i]: e.target.value || undefined })} style={{ ...inpStyle, width: 140, padding: "4px 8px", fontSize: 12 }}>
                      <option value="">— sin mapear —</option>
                      {SESSIONS.map((s) => <option key={s.id} value={s.id}>{`S${s.week} ${s.dia.slice(0,3)} ${s.fecha}`}</option>)}
                    </select>
                  )}
                </div>
              ))}
            </div>
            {!hasName && <div style={{ color: "#fbbf24" }} className="text-xs mt-1">Asigná al menos una columna de Nombre.</div>}
          </div>
          {distinctValues.length > 0 && (
            <div>
              <div className="text-sm font-semibold mb-2">2. Significado de cada valor de asistencia</div>
              <div className="space-y-1.5 max-h-40 overflow-y-auto pr-1">
                {distinctValues.map((v) => (
                  <div key={v} className="flex items-center gap-2">
                    <code style={{ background: C.bg2, color: C.blueL }} className="text-xs px-2 py-1 rounded flex-1 truncate">{v}</code>
                    <select value={eff(v)} onChange={(e) => setValueMap({ ...valueMap, [v]: e.target.value })} style={{ ...inpStyle, width: 150, padding: "4px 8px", fontSize: 12 }}>{VAL_OPTS.map(([code, l]) => <option key={code} value={code}>{l}</option>)}</select>
                  </div>
                ))}
              </div>
            </div>
          )}
          <Card className="p-3">
            <div className="text-xs" style={{ color: C.muted }}>Se importarán:</div>
            <div className="flex gap-4 mt-1 text-sm">
              <span><b style={{ color: C.greenText }}>{preview.players}</b> jugadores</span>
              <span><b style={{ color: C.greenText }}>{preview.sessions}</b> sesiones</span>
              <span><b style={{ color: C.greenText }}>{preview.cells}</b> registros</span>
            </div>
            <div style={{ color: "#fbbf24" }} className="text-xs mt-2">Esto reemplaza los jugadores y asistencias actuales.</div>
          </Card>
          <div className="flex gap-2">
            <button onClick={onClose} style={{ background: C.card2, color: C.text }} className="flex-1 rounded-lg py-2.5 font-semibold text-sm">Cancelar</button>
            <button onClick={doImport} disabled={!hasName || preview.players === 0} style={{ background: `linear-gradient(135deg, ${C.green} 0%, ${C.greenL} 100%)`, color: "#fff", opacity: (!hasName || preview.players === 0) ? 0.5 : 1 }} className="flex-1 rounded-lg py-2.5 font-semibold text-sm">Importar</button>
          </div>
        </div>
      )}
    </Modal>
  );
}

// ---------- STATS ----------
function computeStats(data, filters = {}) {
  const { jugadorId, puesto, tier, semanaDesde, semanaHasta } = filters;
  let computable = SESSIONS.filter((s) => sessStatus(data, s.id) === "normal" && Object.keys(data.attendance[s.id] || {}).length > 0);
  if (semanaDesde) computable = computable.filter((s) => s.week >= semanaDesde);
  if (semanaHasta) computable = computable.filter((s) => s.week <= semanaHasta);

  // For ranking/pie: restrict players to filters
  let filteredPlayers = data.players;
  if (puesto)     filteredPlayers = filteredPlayers.filter((p) => p.puesto === puesto);
  if (tier)       filteredPlayers = filteredPlayers.filter((p) => p.tier === tier);
  if (jugadorId)  filteredPlayers = filteredPlayers.filter((p) => p.id === jugadorId);

  // presentIn counts from ALL players (for general averages)
  const presentIn = (sid) => Object.entries(data.attendance[sid] || {}).filter(([, c]) => STATUS_MAP[c]?.present).map(([pid]) => pid);

  // presentInScope: filtered by puesto/tier/jugador
  const presentInScope = (sid) => presentIn(sid).filter((pid) => filteredPlayers.find((p) => p.id === pid));

  // attendedSet: ALWAYS global (never filtered to 1 when jugador selected)
  const globalAttendedSet = new Set();
  computable.forEach((s) => presentIn(s.id).forEach((pid) => globalAttendedSet.add(pid)));

  // attendedSet scoped for display when not jugador filter
  const attendedSet = new Set();
  computable.forEach((s) => presentInScope(s.id).forEach((pid) => attendedSet.add(pid)));

  const avg = (fn) => {
    if (!computable.length) return 0;
    const t = computable.reduce((a, s) => a + presentIn(s.id).filter((pid) => { const p = data.players.find((x) => x.id === pid); return p && fn(p); }).length, 0);
    return t / computable.length;
  };

  const avgGen = avg(() => true);
  const avgT1  = avg((p) => p.tier === "Tier 1");
  const avgT2  = avg((p) => p.tier === "Tier 2");
  const t1Players = data.players.filter((p) => p.tier === "Tier 1");
  const t2Players = data.players.filter((p) => p.tier === "Tier 2");
  const t1Pct  = t1Players.length ? (avgT1 / t1Players.length) * 100 : 0;
  const t2Pct  = t2Players.length ? (avgT2 / t2Players.length) * 100 : 0;
  const genPct = data.players.length ? (avgGen / data.players.length) * 100 : 0;

  const ranking = filteredPlayers.map((p) => {
    let a = 0;
    const byCode = { A: 0, AD: 0, AN: 0, NA: 0, NS: 0 };
    computable.forEach((s) => {
      const code = data.attendance[s.id]?.[p.id];
      if (code) {
        byCode[code] = (byCode[code] || 0) + 1;
      } else {
        // No record = counts as Ausente for stats
        byCode.NA = (byCode.NA || 0) + 1;
      }
      if (STATUS_MAP[code]?.present) a++;
    });
    return { ...p, asistidas: a, pct: computable.length ? (a / computable.length) * 100 : 0, byCode };
  }).sort((a, b) => b.asistidas - a.asistidas || b.pct - a.pct);

  // Evolution: semanal promedio (respecting scope filters)
  const weeks = {};
  computable.forEach((s) => {
    const cnt = presentInScope(s.id).length;
    (weeks[s.week] = weeks[s.week] || []).push(cnt);
  });
  const evolution = Object.keys(weeks).map((w) => ({
    semana: `S${w}`, week: +w,
    promedio: +(weeks[w].reduce((a, b) => a + b, 0) / weeks[w].length).toFixed(1),
  })).sort((a, b) => a.week - b.week);

  // Evolution por práctica (scoped)
  const evolutionPractica = computable.map((s) => ({
    label: `${s.dia.slice(0,3)} ${s.fecha}`,
    semana: s.week, id: s.id,
    asistentes: presentInScope(s.id).length,
  }));

  // Player-specific evolution: ordinal value per session
  // Y values: NA=0, AN=1, AD=2, A=3, NS=4, no-record=null
  const codeToY = { NA: 0, AN: 1, AD: 2, A: 3, NS: 4 };
  let evolutionJugador = [];
  if (jugadorId) {
    evolutionJugador = computable.map((s) => {
      const code = data.attendance[s.id]?.[jugadorId];
      return {
        label: `${s.dia.slice(0,3)} ${s.fecha}`,
        semana: s.week, id: s.id,
        code: code || null,
        y: code != null ? (codeToY[code] ?? null) : null,
      };
    });
  }

  // Bar chart por puesto (respecting tier filter if any)
  const porPuesto = PUESTOS.map((pu) => {
    const puPlayers = data.players.filter((p) => p.puesto === pu && (!tier || p.tier === tier));
    const prom = +avg((p) => p.puesto === pu && (!tier || p.tier === tier)).toFixed(1);
    const pct  = puPlayers.length ? Math.round((prom / puPlayers.length) * 100) : 0;
    return { name: pu, prom, pct, total: puPlayers.length };
  });

  // Dynamic Y domain for evolution chart: clean integer ticks, line centered
  const allEvolVals = [
    ...evolution.map((e) => e.promedio),
    ...evolutionPractica.map((e) => e.asistentes),
  ].filter((v) => v != null && !isNaN(v));

  let evolYDomain = [60, 130];
  let evolYTicks = [60, 70, 80, 90, 100, 110, 120, 130];

  if (allEvolVals.length) {
    const minV = Math.min(...allEvolVals);
    const maxV = Math.max(...allEvolVals);
    const range = Math.max(maxV - minV, 1);
    // Choose a nice step size: try 1,2,5,10,20,25,50
    const targetTicks = 6;
    const rawStep = range / (targetTicks - 1);
    const niceSteps = [1, 2, 5, 10, 15, 20, 25, 50];
    const step = niceSteps.find((s) => s >= rawStep) || niceSteps[niceSteps.length - 1];
    const lo = Math.floor((minV - step) / step) * step;
    const hi = Math.ceil((maxV + step) / step) * step;
    const ticks = [];
    for (let t = lo; t <= hi; t += step) ticks.push(t);
    evolYDomain = [lo, hi];
    evolYTicks = ticks;
  }

  return { computable, attendedSet, globalAttendedSet, avgGen, avgT1, avgT2, t1Pct, t2Pct, genPct, t1Players, t2Players, ranking, evolution, evolutionPractica, evolutionJugador, porPuesto, totalSesiones: computable.length, evolYDomain, evolYTicks };
}

// Bar label showing pct + promedio inside bar
function BarDualLabel(props) {
  const { x, y, width, height, value } = props;
  // value is an object {pct, prom} passed via custom content
  if (!value || height < 30) return null;
  const { pct, prom } = value;
  const cx = x + width / 2;
  const cy = y + height / 2;
  return (
    <g>
      <text x={cx} y={cy - 5} textAnchor="middle" fill="#fff" fontSize={12} fontWeight="700">{pct}%</text>
      <text x={cx} y={cy + 10} textAnchor="middle" fill="rgba(255,255,255,0.75)" fontSize={10} fontWeight="500">{Math.round(prom)} jug.</text>
    </g>
  );
}
function BarDualLabelWrapper(props) {
  // recharts passes the bar's payload — we need pct and prom from the data
  const { x, y, width, height, index, data } = props;
  if (!data || data[index] == null || height < 30) return null;
  const { pct, prom } = data[index];
  return <BarDualLabel x={x} y={y} width={width} height={height} value={{ pct, prom }} />;
}

// Player pie + table
function PlayerPieChart({ player, totalSesiones }) {
  const { byCode } = player;
  const tableRows = [
    { name: "Asistió",       code: "A",  value: byCode.A  || 0, color: "#1e7a42" },
    { name: "Diferenciado",  code: "AD", value: byCode.AD || 0, color: "#0e7490" },
    { name: "No entrenó",    code: "AN", value: byCode.AN || 0, color: "#92620a" },
    { name: "Ausente",       code: "NA", value: byCode.NA || 0, color: "#9b1c1c" },
    { name: "Selección",     code: "NS", value: byCode.NS || 0, color: "#6b21a8" },
  ];
  // Pie includes a "sin registro" slice for visual completeness but NOT in table
  const sinReg = Math.max(0, totalSesiones - Object.values(byCode).reduce((a, b) => a + b, 0));
  const allPieRows = [...tableRows, { name: "Sin registro", code: "--", value: sinReg, color: "#1a3d5c" }];
  const pieData = allPieRows.filter((r) => r.value > 0);
  const RADIAN = Math.PI / 180;
  const renderLabel = ({ cx, cy, midAngle, innerRadius, outerRadius, percent }) => {
    if (percent < 0.05) return null;
    const r = innerRadius + (outerRadius - innerRadius) * 0.55;
    return <text x={cx + r * Math.cos(-midAngle * RADIAN)} y={cy + r * Math.sin(-midAngle * RADIAN)} fill="#fff" textAnchor="middle" dominantBaseline="central" fontSize={11} fontWeight="700">{`${Math.round(percent * 100)}%`}</text>;
  };
  return (
    <Card className="p-3">
      <div className="font-semibold text-sm mb-1">Distribución — {displayName(player)}</div>
      <div style={{ color: C.muted }} className="text-xs mb-3">{player.puesto} · {player.tier} · {player.asistidas}/{totalSesiones} presencias</div>
      <div style={{ display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap" }}>
        <div style={{ flex: "0 0 180px" }}>
          <ResponsiveContainer width="100%" height={180}>
            <PieChart>
              <Pie data={pieData} cx="50%" cy="50%" outerRadius={80} dataKey="value" labelLine={false} label={renderLabel}>
                {pieData.map((e, i) => <Cell key={i} fill={e.color} />)}
              </Pie>
              <Tooltip contentStyle={{ background: C.card2, border: `1px solid ${C.border}`, borderRadius: 8, color: C.text }} formatter={(v, n) => [`${v} prácticas`, n]} />
            </PieChart>
          </ResponsiveContainer>
        </div>
        <div style={{ flex: 1, minWidth: 140 }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
            <thead>
              <tr style={{ color: C.muted }}>
                <th style={{ textAlign: "left", paddingBottom: 4, fontWeight: 600 }}>Categoría</th>
                <th style={{ textAlign: "center", paddingBottom: 4, fontWeight: 600 }}>N°</th>
                <th style={{ textAlign: "center", paddingBottom: 4, fontWeight: 600 }}>%</th>
              </tr>
            </thead>
            <tbody>
              {tableRows.map((r) => (
                <tr key={r.code} style={{ borderTop: `1px solid ${C.border}` }}>
                  <td style={{ padding: "4px 0", display: "flex", alignItems: "center", gap: 5 }}>
                    <span style={{ width: 10, height: 10, borderRadius: 2, background: r.color, display: "inline-block", flexShrink: 0 }} />
                    {r.name}
                  </td>
                  <td style={{ textAlign: "center", fontWeight: 700, color: r.value > 0 ? C.text : C.muted }}>{r.value}</td>
                  <td style={{ textAlign: "center", color: C.muted }}>{totalSesiones ? Math.round((r.value / totalSesiones) * 100) : 0}%</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </Card>
  );
}

// Player evolution chart: categorical Y axis
const Y_TICKS    = [0, 1, 2, 3, 4];
const Y_LABELS   = { 0: "Ausente", 1: "No entrenó", 2: "Diferenciado", 3: "Asistió", 4: "Selección" };
const Y_COLORS   = { 0: "#9b1c1c", 1: "#92620a", 2: "#0e7490", 3: "#1e7a42", 4: "#6b21a8" };

function PlayerEvolutionChart({ evolutionJugador }) {
  if (!evolutionJugador.length) return null;
  const tickFormatter = (v) => Y_LABELS[v] || "";
  const dotColor = (entry) => Y_COLORS[entry.y] || C.greenText;
  const CustomDot = (props) => {
    const { cx, cy, payload } = props;
    if (payload.y == null) return null;
    return <circle cx={cx} cy={cy} r={5} fill={Y_COLORS[payload.y] || C.greenText} stroke="#fff" strokeWidth={1.5} />;
  };
  const CustomTooltip = ({ active, payload, label }) => {
    if (!active || !payload?.length) return null;
    const d = payload[0]?.payload;
    return (
      <div style={{ background: C.card2, border: `1px solid ${C.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 12 }}>
        <div style={{ color: C.muted, marginBottom: 4 }}>{d.label}</div>
        {d.code ? <div style={{ color: Y_COLORS[d.y], fontWeight: 700 }}>{Y_LABELS[d.y]}</div> : <div style={{ color: C.muted }}>Sin registro</div>}
      </div>
    );
  };
  return (
    <Card className="p-3">
      <div className="font-semibold text-sm mb-2">Evolución por práctica</div>
      <ResponsiveContainer width="100%" height={220}>
        <LineChart data={evolutionJugador} margin={{ top: 10, right: 10, left: 10, bottom: 0 }}>
          <CartesianGrid strokeDasharray="3 3" stroke={C.border} />
          <XAxis dataKey="label" stroke={C.muted} fontSize={10} interval="preserveStartEnd" />
          <YAxis stroke={C.muted} fontSize={10} ticks={Y_TICKS} tickFormatter={tickFormatter} domain={[-0.3, 4.3]} width={80} />
          <Tooltip content={<CustomTooltip />} />
          <Line type="monotone" dataKey="y" stroke={C.greenText} strokeWidth={2} dot={<CustomDot />} connectNulls={false} name="Estado" />
        </LineChart>
      </ResponsiveContainer>
    </Card>
  );
}

// ---------- REPORTES ----------
function Reportes({ data }) {
  const [filtJugador,  setFiltJugador]  = useState("");
  const [filtPuesto,   setFiltPuesto]   = useState("");
  const [filtTier,     setFiltTier]     = useState("");
  const [filtSemDesde, setFiltSemDesde] = useState("");
  const [filtSemHasta, setFiltSemHasta] = useState("");
  const [evolMode,     setEvolMode]     = useState("semanal");

  const filters = {
    jugadorId:   filtJugador  || null,
    puesto:      filtPuesto   || null,
    tier:        filtTier     || null,
    semanaDesde: filtSemDesde ? +filtSemDesde : null,
    semanaHasta: filtSemHasta ? +filtSemHasta : null,
  };

  const s = useMemo(() => computeStats(data, filters), [data, filtJugador, filtPuesto, filtTier, filtSemDesde, filtSemHasta]);
  const selectedPlayer = filtJugador ? s.ranking.find((p) => p.id === filtJugador) : null;
  const allWeeks = [...new Set(SESSIONS.map((ss) => ss.week))].sort((a, b) => a - b);
  const hasFilters = filtJugador || filtPuesto || filtTier || filtSemDesde || filtSemHasta;
  const clearFilters = () => { setFiltJugador(""); setFiltPuesto(""); setFiltTier(""); setFiltSemDesde(""); setFiltSemHasta(""); };

  // Jugador dropdown sorted apellido, nombre
  const playersSorted = [...data.players].sort((a, b) => displayName(a).localeCompare(displayName(b)));

  const [jugadorSearch, setJugadorSearch] = useState("");
  const [jugadorOpen, setJugadorOpen] = useState(false);
  const jugadorRef = useRef(null);

  // Close dropdown on outside click
  useEffect(() => {
    const handler = (e) => { if (jugadorRef.current && !jugadorRef.current.contains(e.target)) setJugadorOpen(false); };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, []);

  const exportCSV = () => {
    const head = ["Jugador", "Apodo", "Puesto", "Tier", "Asistidas", "Total", "Porcentaje"];
    const rows = s.ranking.map((p) => [displayName(p), p.apodo || "", p.puesto, p.tier, p.asistidas, s.totalSesiones, p.pct.toFixed(1) + "%"]);
    const csv = [head, ...rows].map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(",")).join("\n");
    const blob = new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob); const a = document.createElement("a"); a.href = url; a.download = "asistencias_rugby.csv"; a.click(); URL.revokeObjectURL(url);
  };

  if (s.totalSesiones === 0 && !hasFilters) return (
    <Card className="p-6 text-center"><span style={{ color: C.muted }} className="text-sm">Aún no hay sesiones con registros. Marcá asistencia o importá tu Excel para ver estadísticas.</span></Card>
  );

  return (
    <div className="space-y-3">

      {/* HEADER with shamrock */}
      <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 4 }}>
        <img src={`data:image/jpeg;base64,${TREBOL_B64}`} width={28} height={28} style={{ borderRadius: 6, objectFit: "cover", display: "block", flexShrink: 0 }} alt="OCC" />
        <div>
          <div style={{ fontWeight: 700, fontSize: 14, letterSpacing: "0.02em" }}>Reportes de Asistencia</div>
          <div style={{ color: C.muted, fontSize: 11 }}>OCC Rugby 2026 · Plantel superior</div>
        </div>
      </div>

      {/* FILTROS */}
      <Card className="p-3">
        <div className="flex items-center justify-between mb-2">
          <div style={{ fontWeight: 600, fontSize: 13 }}>Filtros</div>
          {hasFilters && <button onClick={clearFilters} style={{ color: C.muted, fontSize: 11, display:"flex", alignItems:"center", gap:3 }}><X size={13} /> Limpiar</button>}
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
          {/* Left column: Jugador, Puesto, Grupo */}
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            <div ref={jugadorRef}>
              <label style={{ color: C.muted, fontSize: 10, textTransform: "uppercase", letterSpacing: "0.05em" }}>Jugador</label>
              <div style={{ position: "relative", marginTop: 2 }}>
                <input
                  value={jugadorSearch}
                  onChange={(e) => { setJugadorSearch(e.target.value); setJugadorOpen(true); if (!e.target.value) { setFiltJugador(""); } }}
                  onFocus={() => setJugadorOpen(true)}
                  placeholder="Buscar jugador…"
                  style={{ ...selSmall, paddingRight: filtJugador ? 24 : 8 }}
                />
                {filtJugador && (
                  <button onClick={() => { setFiltJugador(""); setJugadorSearch(""); setJugadorOpen(false); }}
                    style={{ position: "absolute", right: 5, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", color: C.muted, cursor: "pointer", padding: 0, lineHeight: 1 }}>
                    <X size={12} />
                  </button>
                )}
                {jugadorOpen && (
                  <div style={{ position: "absolute", top: "calc(100% + 2px)", left: 0, right: 0, background: C.card2, border: `1px solid ${C.border}`, borderRadius: 8, zIndex: 50, maxHeight: 200, overflowY: "auto" }}>
                    {(() => {
                      const q = jugadorSearch.toLowerCase();
                      const matches = playersSorted.filter((p) =>
                        !q || displayName(p).toLowerCase().includes(q) || (p.apodo || "").toLowerCase().includes(q)
                      );
                      if (!matches.length) return <div style={{ color: C.muted, fontSize: 12, padding: "8px 10px" }}>Sin resultados</div>;
                      return [
                        <div key="all" onMouseDown={() => { setFiltJugador(""); setJugadorSearch(""); setJugadorOpen(false); }}
                          style={{ padding: "6px 10px", fontSize: 12, color: !filtJugador ? C.greenText : C.muted, cursor: "pointer", borderBottom: `1px solid ${C.border}` }}>
                          Todos los jugadores
                        </div>,
                        ...matches.map((p) => (
                          <div key={p.id} onMouseDown={() => { setFiltJugador(p.id); setJugadorSearch(displayName(p)); setJugadorOpen(false); }}
                            style={{ padding: "6px 10px", fontSize: 12, color: filtJugador === p.id ? C.greenText : C.text, background: filtJugador === p.id ? "rgba(61,191,106,0.08)" : "transparent", cursor: "pointer" }}>
                            {displayName(p)}{p.apodo ? ` · ${p.apodo}` : ""}
                          </div>
                        ))
                      ];
                    })()}
                  </div>
                )}
              </div>
            </div>
            <div>
              <label style={{ color: C.muted, fontSize: 10, textTransform: "uppercase", letterSpacing: "0.05em" }}>Puesto</label>
              <select value={filtPuesto} onChange={(e) => setFiltPuesto(e.target.value)} disabled={!!filtJugador}
                style={{ ...selSmall, marginTop: 2, opacity: filtJugador ? 0.4 : 1, cursor: filtJugador ? "not-allowed" : "default" }}>
                <option value="">Todos</option>
                {PUESTOS.map((p) => <option key={p}>{p}</option>)}
              </select>
            </div>
            <div>
              <label style={{ color: C.muted, fontSize: 10, textTransform: "uppercase", letterSpacing: "0.05em" }}>Grupo / Tier</label>
              <select value={filtTier} onChange={(e) => setFiltTier(e.target.value)} disabled={!!filtJugador}
                style={{ ...selSmall, marginTop: 2, opacity: filtJugador ? 0.4 : 1, cursor: filtJugador ? "not-allowed" : "default" }}>
                <option value="">Todos</option>
                {TIERS.map((t) => <option key={t}>{t}</option>)}
              </select>
            </div>
          </div>
          {/* Right column: Semana desde/hasta */}
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            <div>
              <label style={{ color: C.muted, fontSize: 10, textTransform: "uppercase", letterSpacing: "0.05em" }}>Semana desde</label>
              <select value={filtSemDesde} onChange={(e) => setFiltSemDesde(e.target.value)} style={{ ...selSmall, marginTop: 2 }}>
                <option value="">Inicio</option>
                {allWeeks.map((w) => <option key={w} value={w}>Sem {w}</option>)}
              </select>
            </div>
            <div>
              <label style={{ color: C.muted, fontSize: 10, textTransform: "uppercase", letterSpacing: "0.05em" }}>Semana hasta</label>
              <select value={filtSemHasta} onChange={(e) => setFiltSemHasta(e.target.value)} style={{ ...selSmall, marginTop: 2 }}>
                <option value="">Fin</option>
                {allWeeks.map((w) => <option key={w} value={w}>Sem {w}</option>)}
              </select>
            </div>
          </div>
        </div>
      </Card>

      {s.totalSesiones === 0 && <Card className="p-4 text-center"><span style={{ color: C.muted }} className="text-sm">Sin datos para los filtros seleccionados.</span></Card>}

      {s.totalSesiones > 0 && <>

        {/* STAT CARDS */}
        <div style={{ display: "flex", gap: 8 }}>
          <StatCard label="Asistieron a alguna práctica" value={s.globalAttendedSet.size} accent />
          <StatCard label="Prácticas computadas" value={s.totalSesiones} />
        </div>
        <div style={{ display: "flex", gap: 8 }}>
          <StatCard label="Prom. jug / práctica" value={Math.round(s.avgGen)} sub={`${Math.round(s.genPct)}% del plantel`} accent />
          <StatCard label="Prom. Tier 1" value={Math.round(s.avgT1)} sub={`${Math.round(s.t1Pct)}% del plantel T1`} />
          <StatCard label="Prom. Tier 2" value={Math.round(s.avgT2)} sub={`${Math.round(s.t2Pct)}% del plantel T2`} />
        </div>

        {/* PIE CHART individual */}
        {selectedPlayer && <PlayerPieChart player={selectedPlayer} totalSesiones={s.totalSesiones} />}

        {/* EVOLUCIÓN */}
        {!filtJugador ? (
          <Card className="p-3">
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 8, flexWrap: "wrap", gap: 6 }}>
              <div style={{ fontWeight: 600, fontSize: 13 }}>Evolución de asistentes</div>
              <select value={evolMode} onChange={(e) => setEvolMode(e.target.value)} style={selSmall} className="w-auto">
                <option value="semanal">Por semana (promedio)</option>
                <option value="practica">Por práctica</option>
              </select>
            </div>
            <ResponsiveContainer width="100%" height={210}>
              <LineChart data={evolMode === "semanal" ? s.evolution : s.evolutionPractica} margin={{ top: 5, right: 8, left: -20, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke={C.border} />
                <XAxis dataKey={evolMode === "semanal" ? "semana" : "label"} stroke={C.muted} fontSize={10} interval="preserveStartEnd" />
                <YAxis stroke={C.muted} fontSize={11} domain={s.evolYDomain} ticks={s.evolYTicks} />
                <Tooltip contentStyle={{ background: C.card2, border: `1px solid ${C.border}`, borderRadius: 8, color: C.text }} />
                <Line type="monotone" dataKey={evolMode === "semanal" ? "promedio" : "asistentes"} stroke={C.greenText} strokeWidth={2.5} dot={{ fill: C.greenText, r: 3 }} name={evolMode === "semanal" ? "Prom. asistentes" : "Asistentes"} />
              </LineChart>
            </ResponsiveContainer>
          </Card>
        ) : (
          <PlayerEvolutionChart evolutionJugador={s.evolutionJugador} />
        )}

        {/* PROMEDIO POR PUESTO — hidden when jugador or puesto filter active */}
        {!filtJugador && !filtPuesto && (
          <Card className="p-3">
            <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 8 }}>Promedio por puesto{filtTier ? ` · ${filtTier}` : ""}</div>
            <ResponsiveContainer width="100%" height={190}>
              <BarChart data={s.porPuesto} margin={{ top: 16, right: 8, left: -20, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke={C.border} />
                <XAxis dataKey="name" stroke={C.muted} fontSize={11} />
                <YAxis stroke={C.muted} fontSize={11} />
                <Tooltip
                  cursor={{ fill: "rgba(255,255,255,0.04)" }}
                  contentStyle={{ background: C.card2, border: `1px solid ${C.border}`, borderRadius: 8, color: C.text }}
                  formatter={(v, n, props) => [`${Math.round(v)} jugadores · ${props.payload.pct}%`, "Promedio"]}
                />
                <Bar dataKey="prom" fill={C.blue} radius={[5, 5, 0, 0]} name="Prom. asistentes" isAnimationActive={false}>
                  <LabelList content={(props) => <BarDualLabelWrapper {...props} data={s.porPuesto} />} />
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </Card>
        )}

        {/* RANKING */}
        <Card className="p-3">
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 8 }}>
            <div style={{ fontWeight: 600, fontSize: 13 }}>Ranking de asistencia</div>
            <button onClick={exportCSV} style={{ background: C.card2, color: C.greenText, border: `1px solid ${C.border}`, borderRadius: 7, padding: "4px 10px", fontSize: 12, display: "flex", alignItems: "center", gap: 4 }}><Download size={13} /> CSV</button>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs" style={{ borderCollapse: "collapse" }}>
              <thead><tr style={{ color: C.muted }}>
                <th className="text-left py-1.5 pr-2">#</th>
                <th className="text-left py-1.5 pr-2">Jugador</th>
                <th className="text-center py-1.5 px-1">Tier</th>
                <th className="text-center py-1.5 px-1">Asist.</th>
                <th className="text-center py-1.5 px-1">%</th>
              </tr></thead>
              <tbody>
                {s.ranking.map((p, i) => (
                  <tr key={p.id} style={{ borderTop: `1px solid ${C.border}` }}>
                    <td className="py-1.5 pr-2" style={{ color: C.muted }}>{i + 1}</td>
                    <td className="py-1.5 pr-2">
                      <div className="font-medium">{displayName(p)}</div>
                      <div style={{ color: C.muted }}>{p.apodo ? `${p.apodo} · ` : ""}{p.puesto}</div>
                    </td>
                    <td className="text-center px-1" style={{ color: p.tier === "Tier 1" ? C.greenText : C.muted }}>{p.tier.replace("Tier ", "T")}</td>
                    <td className="text-center px-1 font-semibold">{p.asistidas}/{s.totalSesiones}</td>
                    <td className="text-center px-1">
                      <span style={{ color: p.pct >= 75 ? C.greenText : p.pct >= 50 ? "#fbbf24" : "#f87171" }} className="font-semibold">{Math.round(p.pct)}%</span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </Card>
      </>}
    </div>
  );
}

// ---------- USUARIOS ----------
function Usuarios({ data, setData, db, me }) {
  const [nu, setNu] = useState({ user: "", pin: "", name: "", role: "marcador" });
  const add = () => {
    if (!nu.user || !nu.pin || !nu.name) return;
    if (data.users.some(u => u.user.toLowerCase() === nu.user.toLowerCase())) return alert("Ese usuario ya existe");
    const newUser = { ...nu, user: nu.user.trim() };
    const next = JSON.parse(JSON.stringify(data));
    next.users.push(newUser);
    setData(next);
    db.upsertUser(newUser);
    setNu({ user: "", pin: "", name: "", role: "marcador" });
  };
  const remove = (u) => {
    if (u === me.user) return alert("No podés eliminar tu propio usuario");
    const next = JSON.parse(JSON.stringify(data));
    next.users = next.users.filter(x => x.user !== u);
    setData(next);
    db.deleteUser(u);
  };
  return (
    <div className="space-y-3">
      <div className="font-bold flex items-center gap-2"><Shield size={18} style={{ color: C.greenText }} /> Usuarios y permisos</div>
      <Card className="p-3 space-y-2">
        <div className="font-semibold text-sm">Nuevo usuario</div>
        <input placeholder="Nombre" value={nu.name} onChange={(e) => setNu({ ...nu, name: e.target.value })} style={inpStyle} />
        <input placeholder="Usuario" autoCapitalize="none" value={nu.user} onChange={(e) => setNu({ ...nu, user: e.target.value })} style={inpStyle} />
        <input placeholder="PIN" value={nu.pin} onChange={(e) => setNu({ ...nu, pin: e.target.value })} style={inpStyle} />
        <select value={nu.role} onChange={(e) => setNu({ ...nu, role: e.target.value })} style={inpStyle}>
          <option value="admin">Administrador (todo)</option>
          <option value="marcador">Marcador (marca + ve reportes)</option>
          <option value="viewer">Visualizador (solo ve)</option>
        </select>
        <button onClick={add} style={{ background: `linear-gradient(135deg, ${C.green} 0%, ${C.greenL} 100%)`, color: "#fff" }} className="w-full rounded-lg py-2 font-semibold text-sm">Agregar usuario</button>
      </Card>
      <div className="space-y-2">
        {data.users.map((u) => (
          <Card key={u.user} className="p-3 flex items-center justify-between">
            <div><div className="font-semibold text-sm">{u.name} {u.user === me.user && <span style={{ color: C.greenText }} className="text-xs">(vos)</span>}</div><div style={{ color: C.muted }} className="text-xs">@{u.user} · {ROLE_LABEL[u.role]}</div></div>
            {u.user !== me.user && <button onClick={() => remove(u.user)} style={{ background: C.card2, color: "#f87171" }} className="p-2 rounded-lg"><Trash2 size={15} /></button>}
          </Card>
        ))}
      </div>
      <Card className="p-3"><div style={{ color: C.muted }} className="text-xs">Los datos se comparten entre todos los usuarios de esta app. Cada dispositivo recuerda su sesión iniciada.</div></Card>
    </div>
  );
}
