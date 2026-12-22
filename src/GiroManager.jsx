import { useState, useEffect, useMemo, useCallback, useRef, Fragment } from "react";
import { createClient } from "@supabase/supabase-js";
import ModuloImport from "./ModuloImport.jsx";
import ModuloSpalmatura from "./ModuloSpalmatura.jsx";
import ModuloFatturato from "./ModuloFatturato.jsx";
import ModuloCaricoSemplice from "./ModuloCaricoSemplice.jsx";
import ModuloPrenotato from "./ModuloPrenotato.jsx";
import ModuloAvanzamento from "./ModuloAvanzamento.jsx";
import ModuloEditoriNewEntry from "./ModuloEditoriNewEntry.jsx";
import ModuloTerne from "./ModuloTerne.jsx";
import ModuloPubblicaRpn from "./ModuloPubblicaRpn.jsx";
import ModuloRankingEditori from "./ModuloRankingEditori.jsx";
import ModuloSftp from "./ModuloSftp.jsx";
import { fetchPrenotatoRpn, fetchPrenotatoRpnCedola, parseEaggrega, importAggregato } from "./rpnPrenotatoSync.js";
import { tema, cv, impostaTema, temaAttivo, FONT, FONT_TITOLI, SU_ACCENT, OMBRA_CARD, OMBRA_POPUP, stileBtn, stileInput, stileTh, stileTd, stileTag, stileLabel } from "./tema.js";

const SUPABASE_URL = "https://tdflwenlylhctxssatax.supabase.co";
const SUPABASE_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InRkZmx3ZW5seWxoY3R4c3NhdGF4Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3NzYzMzgyNzYsImV4cCI6MjA5MTkxNDI3Nn0.l35qEL7LOvyYuI1McQlVqj4vbyTqmlevcmqWbTGYi2Q";

const normEditoreKey = n => (n || "").trim().toLowerCase();
// Mese d'uscita del titolo come arriva dai file editore ("OTTOBRE", " ottobre ", "2024"…), ripulito per tabelle ed export
const meseUscita = t => (t.uscita || "").trim().toUpperCase();

const ACCOUNT_BY_COD = {
  "103": "CALAVETTA",
  "108": "CALAVETTA",
  "112": "PASSARINI",
  "118": "CALAVETTA",
  "12": "CALAVETTA",
  "134": "PARRELLA",
  "137": "CALAVETTA",
  "138": "PASSARINI",
  "152": "CALAVETTA",
  "22": "PARRELLA",
  "277": "PARRELLA",
  "290": "CALAVETTA",
  "296": "CALAVETTA",
  "299": "CALAVETTA",
  "305": "VENTURA",
  "308": "CALAVETTA",
  "320": "PASSARINI",
  "326": "VENTURA",
  "333": "CALAVETTA",
  "347": "CALAVETTA",
  "366": "CALAVETTA",
  "37": "CALAVETTA",
  "386": "CALAVETTA",
  "422": "SALA",
  "428": "PALLOTTA",
  "437": "CALAVETTA",
  "455": "VENTURA",
  "465": "PASSARINI",
  "468": "PARRELLA",
  "487": "SALA",
  "502": "CALAVETTA",
  "510": "CALAVETTA",
  "522": "BRIZZI",
  "524": "PARRELLA",
  "532": "PASSARINI",
  "534": "CALAVETTA",
  "565": "PALLOTTA",
  "568": "CALAVETTA",
  "58": "CALAVETTA",
  "64": "CALAVETTA",
  "671": "PARRELLA",
  "683": "CALAVETTA",
  "692": "CALAVETTA",
  "710": "PASSARINI",
  "72": "SALA",
  "724": "CALAVETTA",
  "73": "PARRELLA",
  "735": "VENTURA",
  "738": "VENTURA",
  "739": "PASSARINI",
  "747": "PASSARINI",
  "750": "PASSARINI",
  "751": "PASSARINI",
  "753": "PASSARINI",
  "763": "BRIZZI",
  "77": "CALAVETTA",
  "773": "PARRELLA",
  "776": "CALAVETTA",
  "780": "CALAVETTA",
  "795": "PASSARINI",
  "821": "SALA",
  "854": "CALAVETTA",
  "909": "PARRELLA",
  "919": "CALAVETTA",
  "934": "CALAVETTA",
  "935": "PARRELLA",
  "937": "CALAVETTA",
  "941": "PASSARINI",
  "945": "CALAVETTA",
  "952": "CALAVETTA",
  "992": "CALAVETTA",
  "995": "CALAVETTA",
  "A21": "CALAVETTA",
  "A54": "PASSARINI",
  "A58": "CALAVETTA",
  "A59": "BRIZZI",
  "A60": "PASSARINI",
  "A61": "SALA",
  "A77": "CALAVETTA",
  "A86": "PARRELLA",
  "A94": "VALZASINA",
  "A98": "SALA",
  "AC2": "CALAVETTA",
  "AC7": "CALAVETTA",
  "AD6": "SALA",
  "AL5": "VENTURA",
  "AL9": "BRIZZI",
  "B44": "PARRELLA",
  "B58": "PARRELLA",
  "B59": "PARRELLA",
  "B81": "PARRELLA",
  "C48": "CALAVETTA",
  "C52": "CALAVETTA",
  "C72": "PASSARINI",
  "C79": "VENTURA",
  "C85": "CALAVETTA",
  "D52": "SALA",
  "D65": "SALA",
  "D71": "SALA",
  "D80": "PARRELLA",
  "D92": "PASSARINI",
  "D95": "BRIZZI"
};

// Client Supabase per la sessione: chiave predefinita "sb-tdflwenlylhctxssatax-auth-token", la stessa del
// PDE Hub e delle altre app su albertospde.github.io, così l'accesso è unico (vedi App).
const sbAuth = createClient(SUPABASE_URL, SUPABASE_KEY);

const sb = {
  auth: {
    signIn: async (email, password) => {
      const r = await fetch(`${SUPABASE_URL}/auth/v1/token?grant_type=password`, {
        method: "POST", headers: { "Content-Type": "application/json", "apikey": SUPABASE_KEY },
        body: JSON.stringify({ email, password }),
      });
      return r.json();
    },
    signOut: async (token) => {
      await fetch(`${SUPABASE_URL}/auth/v1/logout`, { method: "POST", headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}` } });
    },
    getUser: async (token) => {
      const r = await fetch(`${SUPABASE_URL}/auth/v1/user`, { headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}` } });
      return r.json();
    },
  },
};

// Anno di una cedola extra per i filtri Anno di Extragiri/Campagne: l'anno scritto nel nome
// ("CAMPAGNA ADELPHI 2027" → 2027, se più d'uno l'ultimo), altrimenti l'anno di uscita del titolo; null se nessuno.
const annoCedolaExtra = (t) => {
  const m = String(t.n_cedola ?? "").match(/\b20\d{2}\b/g);
  if (m) return Number(m[m.length - 1]);
  const yr = t.uscita ? new Date(t.uscita).getFullYear() : NaN;
  return isNaN(yr) ? null : yr;
};

const sbFetch = async (path, token) => {
  const r = await fetch(`${SUPABASE_URL}/rest/v1/${path}`, {
    headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Accept": "application/json", "Range-Unit": "items", "Range": "0-499999" },
  });
  return r.json();
};

// Cedole extra con "Segui la sequenza del file" (tabella cedole_ordine_file): i loro titoli
// hanno ordine_file = true e in cedola (e su RPN) seguono solo la posizione = riga del file.
const marcaOrdineFile = async (rows, token) => {
  try {
    const r = await sbFetch("cedole_ordine_file?select=n_cedola", token);
    const set = new Set((Array.isArray(r) ? r : []).map(x => x.n_cedola));
    return set.size ? rows.map(t => (set.has(t.n_cedola) ? { ...t, ordine_file: true } : t)) : rows;
  } catch { return rows; }
};
// Ordine dei titoli in cedola: ranking editore → editore → posizione; per le cedole con
// "Segui la sequenza del file" solo posizione.
const ordinaInCedola = (a, b) => (a.n_cedola ?? "").localeCompare(b.n_cedola ?? "")
  || ((a.ordine_file || b.ordine_file)
    ? ((a.posizione ?? 0) - (b.posizione ?? 0)) || (a.id ?? 0) - (b.id ?? 0)
    : ((a.ranking_editore ?? 99) - (b.ranking_editore ?? 99)) || (a.editore_nome ?? "").localeCompare(b.editore_nome ?? "") || (a.posizione ?? 0) - (b.posizione ?? 0));

// FIX 5: Funzione per salvare un titolo su Supabase (PATCH)
const sbUpdateTitolo = async (id, updates, token) => {
  const r = await fetch(`${SUPABASE_URL}/rest/v1/titoli?id=eq.${id}`, {
    method: "PATCH",
    headers: {
      "apikey": SUPABASE_KEY,
      "Authorization": `Bearer ${token}`,
      "Content-Type": "application/json",
      "Prefer": "return=minimal",
    },
    body: JSON.stringify(updates),
  });
  return r.ok;
};

// Cancellazione titolo da Giri e Cedole (DELETE)
const sbDeleteTitolo = async (id, token) => {
  const r = await fetch(`${SUPABASE_URL}/rest/v1/titoli?id=eq.${id}`, {
    method: "DELETE",
    headers: {
      "apikey": SUPABASE_KEY,
      "Authorization": `Bearer ${token}`,
      "Prefer": "return=minimal",
    },
  });
  return r.ok;
};

// Stato apertura/chiusura di Giri Vendita ed Extragiri/Campagne (tabella giro_cedola_stato:
// tipo "giro" con chiave = giro_label es. "5 2026", tipo "extra" con chiave = n_cedola).
// Usato per ingrigire nelle tendine i giri/cedole chiusi, senza toccare i titoli sottostanti.
const sbSetStatoChiusura = async (tipo, chiave, chiuso, token) => {
  const r = await fetch(`${SUPABASE_URL}/rest/v1/giro_cedola_stato`, {
    method: "POST",
    headers: {
      "apikey": SUPABASE_KEY,
      "Authorization": `Bearer ${token}`,
      "Content-Type": "application/json",
      "Prefer": "resolution=merge-duplicates,return=minimal",
    },
    body: JSON.stringify([{ tipo, chiave, chiuso, updated_at: new Date().toISOString() }]),
  });
  return r.ok;
};

const T = tema({
  bg: "#1a2140", surface: "#212d54", border: "#2e3d6b", borderHi: "#3d4f82",
  text: "#f0f2f8", textMid: "#8b9cc8", textDim: "#4a5a8a",
  accent: "#7b9fe8", green: "#4caf7d", red: "#e05c5c", blue: "#4a5da0", purple: "#9c6fcf",
});

const css = {
  app: { background: "transparent", color: T.text, minHeight: "100vh", fontFamily: FONT, fontSize: "13.5px" },
  sidebar: { width: 250, background: cv("rgba(22,31,71,.82)", "rgba(255,255,255,.80)"), backdropFilter: "blur(6px)", WebkitBackdropFilter: "blur(6px)", border: `1px solid ${T.border}`, borderRadius: 18, boxShadow: cv("0 12px 26px -12px rgba(0,0,0,.7)", "0 12px 26px -16px rgba(20,45,90,.45)"), display: "flex", flexDirection: "column", flexShrink: 0, minHeight: 0, overflow: "hidden" },
  main: { flex: 1, minWidth: 0, overflow: "hidden", display: "flex", flexDirection: "column" },
  header: { borderBottom: `1px solid ${T.border}`, padding: "10px 24px", display: "flex", alignItems: "center", gap: 16, background: cv("rgba(22,31,71,.82)", "rgba(255,255,255,.80)"), backdropFilter: "blur(6px)", WebkitBackdropFilter: "blur(6px)", boxShadow: cv("0 12px 26px -16px rgba(0,0,0,.7)", "0 12px 26px -20px rgba(20,45,90,.45)"), flexShrink: 0, position: "relative", zIndex: 50 },
  btn: stileBtn,
  input: stileInput,
  tag: stileTag,
  table: { width: "100%", borderCollapse: "collapse" },
  th: { ...stileTh, position: "sticky", top: 0, background: T.surface, zIndex: 1 },
  td: stileTd,
};

const CANALI_RETE = ["LIBRACCIO", "LIB_RELIGIOSE", "LIB_COOP", "INDIPENDENTI_ALTRE_CATENE"];

// MOD 1: Gruppo 94 (AURORA → DIRETTI_TIPOGRAFIA) ora in GROSSISTI
// MOD 2: "Aurora" rinominata in "Diretti da Tipografia"
const MACROGRUPPI = [
  { id: "RETE", label: "Rete", canali: ["LIBRACCIO", "LIB_RELIGIOSE", "LIB_COOP", "INDIPENDENTI_ALTRE_CATENE"] },
  { id: "CATENE", label: "Catene Centralizzate", canali: ["FELTRINELLI", "MONDADORI", "UBIK", "GIUNTI"] },
  { id: "GROSSISTI", label: "Grossisti", canali: ["FASTBOOK", "CENTROLIBRI", "GROSSISTI", "AURORA"] },
  { id: "ONLINE", label: "Online", canali: ["AMAZON", "IBS", "ALTRI_ONLINE"] },
];

// Obiettivo di un titolo ripartito sui canali coi pesi di spalmatura (editore + formato).
// Le quote sono normalizzate sul totale dei pesi e arrotondate col metodo dei resti più grandi,
// così la somma dei canali è sempre esattamente l'obiettivo del titolo.
// Ritorna { CODICE: copie } oppure null se l'editore non ha pesi per quel formato.
const spalmaturaCache = new WeakMap();
const indiceSpalmatura = (spalmatura) => {
  let idx = spalmaturaCache.get(spalmatura);
  if (!idx) {
    idx = {};
    spalmatura.forEach(s => { const k = `${s.editore_nome}|${s.formato}`; (idx[k] = idx[k] || []).push(s); });
    spalmaturaCache.set(spalmatura, idx);
  }
  return idx;
};
const objPerCanale = (t, spalmatura) => {
  const pesi = (indiceSpalmatura(spalmatura)[`${t.editore_nome}|${t.formato || "Cover"}`] || []).filter(s => Number(s.percentuale) > 0);
  if (!pesi.length) return null;
  const obj = t.obiettivo_assegnato || 0;
  const totPct = pesi.reduce((s, p) => s + Number(p.percentuale), 0);
  const quote = pesi.map(p => { const esatto = obj * Number(p.percentuale) / totPct; return { cod: p.canale_codice, n: Math.floor(esatto), resto: esatto - Math.floor(esatto) }; });
  let mancano = obj - quote.reduce((s, q) => s + q.n, 0);
  [...quote].sort((a, b) => b.resto - a.resto).forEach(q => { if (mancano > 0) { q.n++; mancano--; } });
  const out = {};
  quote.forEach(q => { out[q.cod] = (out[q.cod] || 0) + q.n; });
  return out;
};

// Label di visualizzazione canali (MOD 2: AURORA → "Diretti da Tipografia")
const CANALE_DISPLAY_NAMES = {
  AURORA: "Diretti da Tipografia",
};
// Helper per ottenere il nome visualizzato di un canale
const getCanaleDisplayName = (canale) => {
  if (!canale) return "";
  return CANALE_DISPLAY_NAMES[canale.codice] || canale.nome;
};

function LoginScreen({ onLogin }) {
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);

  const handleLogin = async () => {
    setLoading(true); setError("");
    // la sessione resta salvata nella chiave condivisa col PDE Hub
    const { data, error: err } = await sbAuth.auth.signInWithPassword({ email: email.trim(), password });
    if (!err && data?.session) onLogin(data.session.access_token, data.user);
    else setError("Email o password errati.");
    setLoading(false);
  };

  return (
    <div id="gm-login" style={{ ...css.app, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", height: "100vh", gap: 28 }}>
      <div style={{ background: T.surface, border: `1px solid ${T.border}`, borderRadius: 20, padding: "28px 36px 32px", width: 420, maxWidth: "92vw", boxSizing: "border-box", display: "flex", flexDirection: "column", gap: 16, boxShadow: cv("0 4px 18px rgba(0,0,0,.35)", "0 4px 18px rgba(20,45,90,0.08)") }}>
        <div style={{ background: "#fff", borderRadius: 14, padding: "14px 12px", boxSizing: "border-box", width: "100%" }}>
          <img src={`${import.meta.env.BASE_URL}logo/giro-manager-logo-960.png`} style={{ width: "100%", display: "block" }} alt="Giro Manager" />
        </div>
        <p style={{ margin: "0 0 6px", color: T.textMid, fontSize: "15px", textAlign: "center" }}>Accedi con le credenziali PDE</p>
        <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
          <label style={{ ...stileLabel, fontSize: "14px" }}>Email</label>
          <input style={{ ...css.input, width: "100%", boxSizing: "border-box", padding: "12px 14px", fontSize: "16px", borderRadius: 10 }} type="email" value={email} onChange={e => setEmail(e.target.value)} onKeyDown={e => e.key === "Enter" && handleLogin()} />
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
          <label style={{ ...stileLabel, fontSize: "14px" }}>Password</label>
          <input style={{ ...css.input, width: "100%", boxSizing: "border-box", padding: "12px 14px", fontSize: "16px", borderRadius: 10 }} type="password" value={password} onChange={e => setPassword(e.target.value)} onKeyDown={e => e.key === "Enter" && handleLogin()} />
        </div>
        {error && <div style={{ color: T.red, fontSize: "14px", fontWeight: 600, textAlign: "center" }}>{error}</div>}
        <button style={{ ...css.btn("accent"), width: "100%", padding: "13px 20px", fontSize: "16px", marginTop: 4 }} onClick={handleLogin} disabled={loading}>{loading ? "Accesso..." : "Accedi"}</button>
      </div>
      <div style={{ color: T.textMid, fontSize: "13px" }}>Powered by PDE</div>
    </div>
  );
}

function Badge({ label, color }) { return <span style={css.tag(color)}>{label}</span>; }

function ProgressBar({ value, total, color = T.accent }) {
  const pct = total > 0 ? Math.min(100, Math.round((value / total) * 100)) : 0;
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
      <div style={{ width: 80, height: 6, background: T.border, borderRadius: 9, overflow: "hidden" }}>
        <div style={{ width: `${pct}%`, height: "100%", background: pct >= 100 ? T.green : color }} />
      </div>
      <span style={{ color: T.textMid, fontSize: "11px" }}>{pct}%</span>
    </div>
  );
}

function KpiCard({ label, value, sub, color = T.accent }) {
  return (
    <div style={{ background: T.surface, border: `1px solid ${T.border}`, borderRadius: 14, padding: "16px 20px", minWidth: 160, boxShadow: OMBRA_CARD }}>
      <div style={{ color: T.textMid, fontSize: "11px", fontWeight: 600, letterSpacing: "0.03em", textTransform: "uppercase", marginBottom: 8 }}>{label}</div>
      <div style={{ color, fontSize: "26px", fontWeight: 800, lineHeight: 1 }}>{value}</div>
      {sub && <div style={{ color: T.textMid, fontSize: "12px", marginTop: 6 }}>{sub}</div>}
    </div>
  );
}

// FIX 5: EditModal ora riceve anche token e onSaveDB per salvare su Supabase
function EditModal({ titolo, siblings = [], onSave, onClose, onDelete, token }) {
  const [form, setForm] = useState({ ...titolo });
  const [saving, setSaving] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const set = k => e => setForm(f => ({ ...f, [k]: e.target.type === "checkbox" ? e.target.checked : e.target.value }));

  const handleDelete = async () => {
    const conferma = window.confirm(`Cancellare definitivamente "${titolo.titolo || titolo.ean}" dalla cedola? L'operazione non è reversibile.`);
    if (!conferma) return;
    setDeleting(true);
    const ok = await sbDeleteTitolo(titolo.id, token);
    setDeleting(false);
    if (!ok) { alert("Errore nella cancellazione su database."); return; }
    onDelete && onDelete(titolo.id);
    onClose();
  };

  const handleSave = async () => {
    setSaving(true);

    // Sequenza per editore (stessa cedola + stesso editore): se la posizione richiesta cambia, riordina i titoli "fratelli"
    let formFinal = form;
    const posOriginale = titolo.posizione ?? null;
    const posRichiesta = form.posizione === "" || form.posizione == null ? null : parseInt(form.posizione, 10);
    if (posRichiesta != null && posRichiesta !== posOriginale) {
      const gruppo = siblings
        .filter(t => t.id !== form.id && t.giro_label === form.giro_label && t.n_cedola === form.n_cedola && t.editore_nome === form.editore_nome)
        .sort((a, b) => (a.posizione || 0) - (b.posizione || 0));
      const posClamp = Math.max(1, Math.min(posRichiesta, gruppo.length + 1));
      gruppo.splice(posClamp - 1, 0, { id: form.id, posizione: posClamp });
      for (let idx = 0; idx < gruppo.length; idx++) {
        const nuovaPos = idx + 1;
        if (gruppo[idx].id !== form.id && gruppo[idx].posizione !== nuovaPos) {
          const ok = await sbUpdateTitolo(gruppo[idx].id, { posizione: nuovaPos }, token);
          if (ok) onSave({ ...gruppo[idx], posizione: nuovaPos });
        }
      }
      formFinal = { ...form, posizione: String(posClamp) };
    }

    // Prepara l'oggetto con solo i campi modificabili
    const payload = {};
    const editableFields = [
      "titolo","autore","editore_nome","ean","prezzo","uscita","formato","eta",
      "account_editore","promozione","obiettivo_assegnato","obiettivo_raggiunto","posizione","ranking_editore",
      "n_cedola",
      "il_triangolo","top_100","ean_gemello_1","titolo_gemello_1","ean_gemello_2",
      "titolo_gemello_2","ean_gemello_3","titolo_gemello_3","note_comunicazione","note"
    ];
    const numFields = ["prezzo","obiettivo_assegnato","obiettivo_raggiunto","posizione","ranking_editore"];
    editableFields.forEach(k => {
      let valForm = formFinal[k];
      let valOrig = titolo[k];
      // Normalizza numerici per confronto corretto (input restituisce stringhe)
      if (numFields.includes(k)) {
        valForm = valForm === "" || valForm == null ? null : Number(valForm);
        valOrig = valOrig == null ? null : Number(valOrig);
      }
      if (valForm !== valOrig) {
        payload[k] = valForm;
      }
    });

    if (Object.keys(payload).length > 0 && token) {
      const ok = await sbUpdateTitolo(formFinal.id, payload, token);
      if (!ok) { alert("Errore nel salvataggio su database."); setSaving(false); return; }
    }
    // Normalizza i tipi numerici prima di aggiornare lo state React
    const formNorm = { ...formFinal };
    ["prezzo","obiettivo_assegnato","obiettivo_raggiunto","posizione","ranking_editore"].forEach(k => {
      if (formNorm[k] !== "" && formNorm[k] != null) formNorm[k] = Number(formNorm[k]);
    });
    onSave(formNorm);
    setSaving(false);
    onClose();
  };

  return (
    <div style={{ position: "fixed", inset: 0, background: "#000a", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center" }} onClick={onClose}>
      <div style={{ background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 12, padding: 24, width: 640, maxHeight: "85vh", overflowY: "auto" }} onClick={e => e.stopPropagation()}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
          <span style={{ color: T.accent, fontWeight: "700", fontSize: "13px" }}>MODIFICA TITOLO</span>
          <button style={css.btn()} onClick={onClose}>✕</button>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
          {[["titolo","Titolo","full"],["autore","Autore"],["editore_nome","Editore"],["ean","EAN"],["n_cedola","N° Cedola"],["prezzo","Prezzo"],["uscita","Uscita"],["formato","Formato"],["eta","Età"],["posizione","Posizione per editore"],["ranking_editore","Ranking editore"],["account_editore","Account"],["promozione","Promozione"],["obiettivo_assegnato","Obiettivo assegnato"],["obiettivo_raggiunto","Obiettivo raggiunto"]].map(([k, label, span]) => (
            <div key={k} style={span === "full" ? { gridColumn: "1/-1" } : {}}>
              <label style={{ color: T.textMid, fontSize: "10px", letterSpacing: "0.08em", textTransform: "uppercase", display: "block", marginBottom: 4 }}>{label}</label>
              <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form[k] ?? ""} onChange={set(k)} />
            </div>
          ))}
        </div>
        <div style={{ marginTop: 16, display: "flex", gap: 12 }}>
          {["il_triangolo","top_100"].map(k => (
            <label key={k} style={{ display: "flex", alignItems: "center", gap: 6, cursor: "pointer", color: T.textMid, fontSize: "12px" }}>
              <input type="checkbox" checked={!!form[k]} onChange={set(k)} style={{ accentColor: T.accent }} />
              {k === "il_triangolo" ? "▲ Il Triangolo" : "★ Top 100"}
            </label>
          ))}
        </div>
        <div style={{ marginTop: 16 }}>
          <div style={{ color: T.textMid, fontSize: "10px", letterSpacing: "0.08em", textTransform: "uppercase", marginBottom: 8 }}>GEMELLI</div>
          {[1,2,3].map(n => (
            <div key={n} style={{ display: "grid", gridTemplateColumns: "1fr 2fr", gap: 8, marginBottom: 8 }}>
              <input style={css.input} placeholder={`EAN gemello ${n}`} value={form[`ean_gemello_${n}`] ?? ""} onChange={set(`ean_gemello_${n}`)} />
              <input style={css.input} placeholder={`Titolo gemello ${n}`} value={form[`titolo_gemello_${n}`] ?? ""} onChange={set(`titolo_gemello_${n}`)} />
            </div>
          ))}
        </div>
        <div style={{ marginTop: 16 }}>
          <label style={{ color: T.textMid, fontSize: "10px", letterSpacing: "0.08em", textTransform: "uppercase", display: "block", marginBottom: 4 }}>NOTE BY COMUNICAZIONE</label>
          <textarea style={{ ...css.input, width: "100%", boxSizing: "border-box", height: 60, resize: "vertical" }} value={form.note_comunicazione ?? ""} onChange={set("note_comunicazione")} />
        </div>
        <div style={{ marginTop: 10 }}>
          <label style={{ color: T.textMid, fontSize: "10px", letterSpacing: "0.08em", textTransform: "uppercase", display: "block", marginBottom: 4 }}>NOTE INTERNE</label>
          <textarea style={{ ...css.input, width: "100%", boxSizing: "border-box", height: 60, resize: "vertical" }} value={form.note ?? ""} onChange={set("note")} />
        </div>
        <div style={{ marginTop: 20, display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8 }}>
          <button style={{ ...css.btn(), color: T.red, borderColor: T.red }} onClick={handleDelete} disabled={saving || deleting}>
            {deleting ? "Cancellazione..." : "🗑 Cancella riga"}
          </button>
          <div style={{ display: "flex", gap: 8 }}>
            <button style={css.btn()} onClick={onClose} disabled={deleting}>Annulla</button>
            <button style={css.btn("accent")} onClick={handleSave} disabled={saving || deleting}>
              {saving ? "Salvataggio..." : "Salva"}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── Grafici dashboard ──────────────────────────────────────────────────────
// Colori dei gruppi di canali: palette categoriale validata (daltonismo e contrasto) sullo sfondo
// delle card in tema scuro (#212d54) e chiaro (#ffffff); ordine fisso, il colore segue il gruppo.
const VIZ = {
  serie1: cv("#3987e5", "#2a78d6"),
  traccia: cv("#3d4f82", "#d3d9e6"),
};
const VIZ_GRUPPI = {
  RETE: cv("#3987e5", "#2a78d6"),
  CATENE: cv("#d95926", "#eb6834"),
  GROSSISTI: cv("#199e70", "#1baf7a"),
  ONLINE: cv("#c98500", "#eda100"),
};
const compatto = (n) => {
  const v = Number(n) || 0;
  if (Math.abs(v) >= 1e6) return `${(v / 1e6).toLocaleString("it-IT", { maximumFractionDigits: 1 })} Mln`;
  if (Math.abs(v) >= 1e3) return `${(v / 1e3).toLocaleString("it-IT", { maximumFractionDigits: 0 })} mila`;
  return v.toLocaleString("it-IT");
};
function RiquadroKpi({ etichetta, valore, nota }) {
  return (
    <div style={{ background: T.surface, border: `1px solid ${T.border}`, borderRadius: 14, padding: "18px 20px", minWidth: 0, boxShadow: OMBRA_CARD }}>
      <div style={{ color: T.textMid, fontSize: "11px", fontWeight: 600, letterSpacing: "0.03em", textTransform: "uppercase", marginBottom: 10 }}>{etichetta}</div>
      <div style={{ color: T.text, fontSize: "28px", fontWeight: 800, lineHeight: 1 }}>{valore}</div>
      {nota && <div style={{ color: T.textMid, fontSize: "11px", marginTop: 8 }}>{nota}</div>}
    </div>
  );
}
// Anello di avanzamento: traccia = obiettivo, arco = prenotato (oltre il 100% l'anello resta pieno)
function AnelloAvanzamento({ pct, size = 112, spessore = 12 }) {
  const r = (size - spessore) / 2, circ = 2 * Math.PI * r;
  const quota = Math.max(0, Math.min(1, (pct || 0) / 100));
  return (
    <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`} style={{ flexShrink: 0 }} role="img" aria-label={`Avanzamento ${pct}%`}>
      <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke={VIZ.traccia} strokeWidth={spessore} />
      {quota > 0 && <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke={VIZ.serie1} strokeWidth={spessore} strokeLinecap="round"
        strokeDasharray={`${circ * quota} ${circ}`} transform={`rotate(-90 ${size / 2} ${size / 2})`} />}
    </svg>
  );
}
// Riga "bullet": traccia chiara + tacca = obiettivo, barra piena = prenotato (scala comune al grafico)
const fmtN = (n) => (n || 0).toLocaleString("it-IT");
const pctDi = (a, b) => (b > 0 ? Math.round(a / b * 100) : null);
function RigaBullet({ etichetta, pren, obj, scala, colore, tipTitolo, larghezzaEtichetta = 150, onTip }) {
  const [sopra, setSopra] = useState(false);
  const pct = pctDi(pren, obj);
  const wObj = obj > 0 ? Math.min(100, (obj / scala) * 100) : 0;
  const wPren = Math.min(100, (pren / scala) * 100);
  return (
    <div onMouseMove={e => onTip(e, tipTitolo || etichetta, [["Prenotato", fmtN(pren)], ["Obiettivo", obj > 0 ? fmtN(obj) : "—"], ["Avanzamento", pct != null ? `${pct}%` : "—"]])}
      onMouseEnter={() => setSopra(true)} onMouseLeave={e => { setSopra(false); onTip(e, null); }}
      style={{ display: "grid", gridTemplateColumns: `${larghezzaEtichetta}px 1fr 150px 44px`, alignItems: "center", gap: 12, padding: "6px 4px", borderRadius: 9, background: sopra ? T.border + "55" : "transparent" }}>
      <div style={{ color: T.text, fontSize: "12px", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }} title={etichetta}>{etichetta}</div>
      <div style={{ position: "relative", height: 14 }}>
        {wObj > 0 && <div style={{ position: "absolute", left: 0, top: 3, height: 8, width: `${wObj}%`, background: VIZ.traccia, borderRadius: "0 4px 4px 0" }} />}
        <div style={{ position: "absolute", left: 0, top: 0, height: 14, width: `${wPren}%`, minWidth: pren > 0 ? 2 : 0, background: colore, borderRadius: "0 4px 4px 0" }} />
        {wObj > 0 && <div style={{ position: "absolute", left: `calc(${wObj}% - 1px)`, top: -2, height: 18, width: 2, background: T.textMid, borderRadius: 1 }} />}
      </div>
      <div style={{ textAlign: "right", fontSize: "12px", fontVariantNumeric: "tabular-nums", whiteSpace: "nowrap" }}>
        <span style={{ color: T.text, fontWeight: 600 }}>{pren > 0 ? fmtN(pren) : "—"}</span>
        <span style={{ color: T.textMid }}> / {obj > 0 ? fmtN(obj) : "—"}</span>
      </div>
      <div style={{ textAlign: "right", fontSize: "12px", fontWeight: 600, color: T.text, fontVariantNumeric: "tabular-nums" }}>{pct != null ? `${pct}%` : ""}</div>
    </div>
  );
}
// Ciambella di composizione: fette separate da 2px di sfondo, passaggio del mouse per il dettaglio
function Ciambella({ fette, totale, onHover, size = 168, spessore = 26 }) {
  const r = (size - spessore) / 2, c = size / 2, circ = 2 * Math.PI * r;
  const gap = totale > 0 && fette.filter(f => f.valore > 0).length > 1 ? 2 : 0;
  let inizio = 0;
  return (
    <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`} style={{ flexShrink: 0 }} role="img" aria-label="Prenotato per gruppo di canali">
      <circle cx={c} cy={c} r={r} fill="none" stroke={VIZ.traccia} strokeWidth={spessore} />
      {totale > 0 && fette.map(f => {
        const lung = (f.valore / totale) * circ;
        const el = f.valore > 0 && (
          <circle key={f.id} cx={c} cy={c} r={r} fill="none" stroke={f.colore} strokeWidth={spessore}
            strokeDasharray={`${Math.max(0, lung - gap)} ${circ}`} strokeDashoffset={-inizio} transform={`rotate(-90 ${c} ${c})`}
            style={{ cursor: "default" }} onMouseMove={e => onHover(e, f)} onMouseLeave={e => onHover(e, null)} />
        );
        inizio += lung;
        return el;
      })}
      <text x={c} y={c - 4} textAnchor="middle" style={{ fill: T.text, fontSize: "18px", fontWeight: 700 }}>{compatto(totale)}</text>
      <text x={c} y={c + 14} textAnchor="middle" style={{ fill: T.textMid, fontSize: "11px" }}>copie prenotate</text>
    </svg>
  );
}

// Uscita prevista: prenotato totale >= 2000 copie → martedì, sotto → venerdì.
// In Fine Giro si può forzare a mano (titoli.uscita_giorno_override); Lanci settimanali la ripropone.
const SOGLIA_USCITA_MARTEDI = 2000;
const giornoDaSoglia = tot => tot >= SOGLIA_USCITA_MARTEDI ? "martedì" : "venerdì";

// Preseleziona (una sola volta, appena i titoli sono caricati) l'anno più alto tra i giri esistenti:
// anniDisp è ordinato decrescente, quindi il primo è l'anno dell'ultimo giro creato.
function useAnnoUltimoGiro(anniDisp, setAnno) {
  const fatto = useRef(false);
  useEffect(() => {
    if (fatto.current || anniDisp.length === 0) return;
    fatto.current = true;
    setAnno([anniDisp[0]]);
  }, [anniDisp]);
}

function ModuloDashboard({ titoli, prenotato, canali, spalmatura, ruolo }) {
  const anniDisp = useMemo(() => {
    const s = new Set();
    titoli.forEach(t => { if (t.giro_label) { const yr = Number(t.giro_label.split(" ")[1]); if (yr >= 2020) s.add(yr); } });
    return [...s].sort((a, b) => b - a);
  }, [titoli]);
  // Si parte dall'anno dell'ultimo giro (anche se è l'anno successivo: il Giro 1 parte già in autunno)
  const [filterAnno, setFilterAnno] = useState([]);
  useAnnoUltimoGiro(anniDisp, setFilterAnno);

  const giriLabel = useMemo(() => {
    return [...new Set(titoli.map(t => t.giro_label).filter(Boolean))]
      .filter(g => filterAnno.length === 0 || filterAnno.includes(Number(g.split(" ")[1])))
      .sort((a, b) => {
        const [na, ya] = a.split(" "); const [nb, yb] = b.split(" ");
        return Number(yb || 0) - Number(ya || 0) || Number(nb || 0) - Number(na || 0);
      });
  }, [titoli, filterAnno]);

  const [giriSel, setGiriSel] = useState([]);
  useEffect(() => { if (giriLabel.length > 0 && giriSel.length === 0) setGiriSel([giriLabel[0]]); }, [giriLabel]);

  const titoliGiro = useMemo(() => giriSel.length > 0 ? titoli.filter(t => giriSel.includes(t.giro_label)) : [], [titoli, giriSel]);
  const prenotatoGiro = useMemo(() => { const ids = new Set(titoliGiro.map(t => t.id)); return prenotato.filter(p => ids.has(p.titolo_id)); }, [prenotato, titoliGiro]);
  const totPrenotatoGiro = useMemo(() => prenotatoGiro.reduce((s, p) => s + p.quantita, 0), [prenotatoGiro]);

  const kpiGiro = useMemo(() => {
    const totObj = titoliGiro.reduce((s, t) => s + (t.obiettivo_assegnato || 0), 0);
    const valObj = titoliGiro.reduce((s, t) => s + (t.prezzo || 0) * (t.obiettivo_assegnato || 0), 0);
    const totTriangolo = titoliGiro.filter(t => t.il_triangolo === true).length;
    const totTop100 = titoliGiro.filter(t => t.top_100 === true).length;
    return { totObj, valObj, totTriangolo, totTop100, count: titoliGiro.length, pct: totObj > 0 ? Math.round(totPrenotatoGiro / totObj * 100) : 0 };
  }, [titoliGiro, totPrenotatoGiro]);

  const cedole = useMemo(() => {
    const prenMap = {};
    prenotatoGiro.forEach(p => { const t = titoliGiro.find(t => t.id === p.titolo_id); if (!t) return; const c = t.n_cedola || "—"; prenMap[c] = (prenMap[c] || 0) + p.quantita; });
    const map = {};
    titoliGiro.forEach(t => { const c = t.n_cedola || "—"; if (!map[c]) map[c] = { label: c, totObj: 0, totRag: 0, count: 0 }; map[c].totObj += t.obiettivo_assegnato || 0; map[c].totRag = prenMap[c] || 0; map[c].count++; });
    return Object.values(map).sort((a, b) => a.label.localeCompare(b.label));
  }, [titoliGiro, prenotatoGiro]);

  const prenotatoPerCanale = useMemo(() => {
    const map = {};
    const CANALI_VIS_AGENTE = [...CANALI_RETE, "FASTBOOK", "CENTROLIBRI", "GROSSISTI"];
    prenotatoGiro.forEach(p => { const c = canali.find(c => c.id === p.canale_id); if (!c) return; if (ruolo === "agente" && !CANALI_VIS_AGENTE.includes(c.codice)) return; map[c.codice] = (map[c.codice] || 0) + p.quantita; });
    return map;
  }, [prenotatoGiro, canali, ruolo]);

  const macrogruppiVis = ruolo === "agente" ? MACROGRUPPI.filter(mg => mg.id === "RETE" || mg.id === "GROSSISTI") : MACROGRUPPI;
  const totMacro = useMemo(() => { const map = {}; macrogruppiVis.forEach(mg => { map[mg.id] = mg.canali.reduce((s, cod) => s + (prenotatoPerCanale[cod] || 0), 0); }); return map; }, [prenotatoPerCanale, macrogruppiVis]);

  // Obiettivo per canale (via spalmatura) integrato nella sezione unica
  const obiPerCanale = useMemo(() => {
    const map = {};
    canali.forEach(c => { map[c.codice] = { assegnato: 0 }; });
    titoliGiro.forEach(t => {
      Object.entries(objPerCanale(t, spalmatura) || {}).forEach(([cod, n]) => { if (map[cod]) map[cod].assegnato += n; });
    });
    return map;
  }, [titoliGiro, canali, spalmatura]);

  // ─── Grafici ───────────────────────────────────────────────────────────────
  const [tip, setTip] = useState(null); // { x, y, titolo, righe: [[etichetta, valore]] }
  const onTip = useCallback((e, titolo, righe) => setTip(titolo ? { x: e.clientX, y: e.clientY, titolo, righe } : null), []);

  const maxObjCedola = Math.max(1, ...cedole.map(c => Math.max(c.totObj, c.totRag)));
  const gruppi = macrogruppiVis.map(mg => {
    const righe = mg.canali.map(cod => {
      const c = canali.find(x => x.codice === cod);
      return c ? { codice: cod, nome: getCanaleDisplayName(c), pren: prenotatoPerCanale[cod] || 0, obj: obiPerCanale[cod]?.assegnato || 0 } : null;
    }).filter(Boolean);
    const pren = righe.reduce((s, r) => s + r.pren, 0), obj = righe.reduce((s, r) => s + r.obj, 0);
    return { ...mg, colore: VIZ_GRUPPI[mg.id] || VIZ_GRUPPI.RETE, righe, pren, obj, scala: Math.max(1, ...righe.map(r => Math.max(r.obj, r.pren))) };
  });
  const totPrenGruppi = gruppi.reduce((s, g) => s + g.pren, 0);

  const card = { background: T.surface, border: `1px solid ${T.border}`, borderRadius: 14, padding: "18px 22px", minWidth: 0, boxShadow: OMBRA_CARD };
  const titoloCard = { color: T.text, fontSize: "16px", fontWeight: 700, marginBottom: 2 };
  const sottoCard = { color: T.textMid, fontSize: "12.5px", marginBottom: 16 };

  return (
    <div style={{ flex: 1, overflowY: "auto", padding: 20 }}>
      <div style={{ display: "flex", gap: 12, alignItems: "center", marginBottom: 20, flexWrap: "wrap" }}>
        <SearchableMultiSelect values={filterAnno.map(String)} onChange={v => { setFilterAnno(v.map(Number)); setGiriSel([]); }} options={anniDisp.map(String)} renderOption={v => v} placeholder="Anno" width={120} />
        <SearchableMultiSelect values={giriSel} onChange={setGiriSel} options={giriLabel} renderOption={g => `Giro ${g}`} placeholder="Seleziona giro" width={180} />
      </div>

      {giriSel.length === 0 ? (
        <div style={{ ...card, color: T.textMid, fontSize: "13px" }}>Seleziona un giro per vedere l'andamento.</div>
      ) : <>
        {/* KPI: avanzamento in evidenza + riquadri */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(145px, 1fr))", gap: 12, marginBottom: 16 }}>
          <div style={{ ...card, gridColumn: "span 2", display: "flex", alignItems: "center", gap: 22 }}>
            <AnelloAvanzamento pct={kpiGiro.pct} />
            <div style={{ minWidth: 0 }}>
              <div style={{ color: T.textMid, fontSize: "11px", marginBottom: 6 }}>Avanzamento obiettivo · {giriSel.map(g => `Giro ${g}`).join(", ")}</div>
              <div style={{ color: T.text, fontSize: "48px", fontWeight: 700, lineHeight: 1 }}>{kpiGiro.pct}%</div>
              <div style={{ color: T.textMid, fontSize: "12px", marginTop: 8 }}>
                <span style={{ color: T.text, fontWeight: 600 }}>{fmtN(totPrenotatoGiro)}</span> copie prenotate su {fmtN(kpiGiro.totObj)}
              </div>
            </div>
          </div>
          <RiquadroKpi etichetta="Titoli" valore={fmtN(kpiGiro.count)} />
          <RiquadroKpi etichetta="Valore obiettivo" valore={`€ ${compatto(kpiGiro.valObj)}`} nota={`€ ${fmtN(Math.round(kpiGiro.valObj))}`} />
          <RiquadroKpi etichetta="★ Top 100" valore={fmtN(kpiGiro.totTop100)} nota={kpiGiro.count ? `${Math.round(kpiGiro.totTop100 / kpiGiro.count * 100)}% dei titoli` : ""} />
          <RiquadroKpi etichetta="▲ Triangolo" valore={fmtN(kpiGiro.totTriangolo)} />
        </div>

        {/* Cedole + composizione per gruppo di canali */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(440px, 1fr))", gap: 16, marginBottom: 16 }}>
          <div style={card}>
            <div style={titoloCard}>Avanzamento per cedola</div>
            <div style={sottoCard}>Barra piena = prenotato · barra chiara e tacca = obiettivo</div>
            {cedole.map(c => (
              <RigaBullet key={c.label} etichetta={c.label} pren={c.totRag} obj={c.totObj} scala={maxObjCedola} colore={VIZ.serie1}
                tipTitolo={`${c.label} · ${c.count} titoli`} larghezzaEtichetta={150} onTip={onTip} />
            ))}
          </div>

          <div style={card}>
            <div style={titoloCard}>Prenotato per gruppo di canali</div>
            <div style={sottoCard}>Quota sul prenotato totale e avanzamento sull'obiettivo del gruppo</div>
            <div style={{ display: "flex", alignItems: "center", gap: 24, flexWrap: "wrap" }}>
              <Ciambella fette={gruppi.map(g => ({ id: g.id, valore: g.pren, colore: g.colore, etichetta: g.label }))} totale={totPrenGruppi}
                onHover={(e, f) => onTip(e, f ? f.etichetta : null, f ? [["Prenotato", fmtN(f.valore)], ["Quota", `${pctDi(f.valore, totPrenGruppi) ?? 0}%`]] : null)} />
              <div style={{ flex: 1, minWidth: 220 }}>
                {gruppi.map(g => (
                  <div key={g.id} style={{ display: "grid", gridTemplateColumns: "12px 1fr auto 44px", gap: 10, alignItems: "center", padding: "7px 0", borderBottom: `1px solid ${T.border}55` }}>
                    <span style={{ width: 12, height: 12, borderRadius: 3, background: g.colore }} />
                    <span style={{ color: T.text, fontSize: "12px" }}>{g.label}<span style={{ color: T.textMid }}> · {pctDi(g.pren, totPrenGruppi) ?? 0}%</span></span>
                    <span style={{ fontSize: "12px", fontVariantNumeric: "tabular-nums", whiteSpace: "nowrap" }}><span style={{ color: T.text, fontWeight: 600 }}>{fmtN(g.pren)}</span><span style={{ color: T.textMid }}> / {g.obj ? fmtN(g.obj) : "—"}</span></span>
                    <span style={{ color: T.text, fontSize: "12px", fontWeight: 600, textAlign: "right" }}>{g.obj ? `${pctDi(g.pren, g.obj)}%` : ""}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>

        {/* Dettaglio canali, un pannello per gruppo */}
        <div style={card}>
          <div style={titoloCard}>Canali: prenotato su obiettivo</div>
          <div style={sottoCard}>Ogni gruppo ha la sua scala · passa sopra una riga per il dettaglio</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(520px, 1fr))", gap: "8px 40px" }}>
            {gruppi.map(g => (
              <div key={g.id} style={{ marginBottom: 10, minWidth: 0 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 4px", borderBottom: `1px solid ${T.border}`, marginBottom: 4 }}>
                  <span style={{ width: 10, height: 10, borderRadius: 3, background: g.colore }} />
                  <span style={{ color: T.text, fontSize: "12px", fontWeight: 700 }}>{g.label}</span>
                  <span style={{ marginLeft: "auto", fontSize: "12px", fontVariantNumeric: "tabular-nums" }}>
                    <span style={{ color: T.text, fontWeight: 600 }}>{fmtN(g.pren)}</span><span style={{ color: T.textMid }}> / {g.obj ? fmtN(g.obj) : "—"}</span>
                    {g.obj > 0 && <span style={{ color: T.text, fontWeight: 700, marginLeft: 10 }}>{pctDi(g.pren, g.obj)}%</span>}
                  </span>
                </div>
                {g.righe.map(r => (
                  <RigaBullet key={r.codice} etichetta={r.nome} pren={r.pren} obj={r.obj} scala={g.scala} colore={g.colore}
                    tipTitolo={`${r.nome} · ${g.label}`} larghezzaEtichetta={140} onTip={onTip} />
                ))}
              </div>
            ))}
          </div>
        </div>
      </>}

      {tip && (
        <div style={{ position: "fixed", left: Math.min(tip.x + 14, window.innerWidth - 240), top: Math.min(tip.y + 14, window.innerHeight - 110), zIndex: 500, pointerEvents: "none", background: cv("#0f1530", "#ffffff"), border: `1px solid ${T.borderHi}`, borderRadius: 12, padding: "8px 12px", boxShadow: "0 6px 24px #0006", minWidth: 190 }}>
          <div style={{ color: T.text, fontSize: "12px", fontWeight: 700, marginBottom: 6 }}>{tip.titolo}</div>
          {tip.righe.map(([k, v]) => (
            <div key={k} style={{ display: "flex", justifyContent: "space-between", gap: 16, fontSize: "12px", lineHeight: 1.6 }}>
              <span style={{ color: T.textMid }}>{k}</span><span style={{ color: T.text, fontWeight: 600, fontVariantNumeric: "tabular-nums" }}>{v}</span>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ===== MODULO CALENDARIO GIRI =====
const MESI_LABELS = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", "Luglio", "Agosto", "Settembre", "Strenne", "Ottobre", "Novembre", "Dicembre"];

// Ricostruisce l'elenco dei mesi selezionati a partire dal testo salvato (case/separatori variabili)
function parseMesiSelezionati(testo) {
  if (!testo) return [];
  const norm = s => s.toLowerCase().replace(/[^a-zàèéìòù]/g, "");
  const trovati = testo.split(/[,\s]+/).map(norm).filter(Boolean);
  return MESI_LABELS.filter(m => trovati.includes(norm(m)));
}

function fmtDataIt(iso) {
  if (!iso) return "—";
  const [y, m, d] = iso.split("-");
  if (!y || !m || !d) return iso;
  return `${d}/${m}/${y}`;
}

// Formatta un timestamp ISO (es. importato_at) come "gg/mm/aaaa hh:mm" in orario Europe/Rome.
function fmtDataOraIt(iso) {
  if (!iso) return null;
  const d = new Date(iso);
  if (isNaN(d)) return null;
  const data = d.toLocaleDateString("it-IT", { day: "2-digit", month: "2-digit", year: "numeric", timeZone: "Europe/Rome" });
  const ora = d.toLocaleTimeString("it-IT", { hour: "2-digit", minute: "2-digit", timeZone: "Europe/Rome" });
  return `${data} ${ora}`;
}

const CAL_GIRI_EMPTY_FORM = { id: null, anno: null, giro: "", mesi: [], consegna_materiali: "", riunioni: "", inizio_giro: "", fine_giro: "", dati_a_editori: "" };

function Modulocalendariogiri({ token, ruolo }) {
  const [righe, setRighe] = useState([]);
  const [loading, setLoading] = useState(true);
  const [anno, setAnno] = useState(new Date().getFullYear());
  const [toast, setToast] = useState(null);
  const [form, setForm] = useState({ ...CAL_GIRI_EMPTY_FORM, anno: new Date().getFullYear() });
  const [saving, setSaving] = useState(false);

  const showToast = (msg, type = "ok") => { setToast({ msg, type }); setTimeout(() => setToast(null), 2500); };

  const load = useCallback(() => {
    setLoading(true);
    sbFetch("calendario_giri?select=*&order=anno.asc,giro.asc", token).then(data => {
      setRighe(Array.isArray(data) ? data : []);
      setLoading(false);
    });
  }, [token]);

  useEffect(() => { load(); }, [load]);

  const anniDisponibili = useMemo(() => {
    const set = new Set([new Date().getFullYear()]);
    righe.forEach(r => { if (r.anno != null) set.add(r.anno); });
    set.add(anno);
    return [...set].sort((a, b) => a - b);
  }, [righe, anno]);

  // Anno assegnato manualmente riga per riga: nessuna logica automatica sulle date,
  // decide tutto Alberto in fase di compilazione.
  const righeAnno = useMemo(() => righe.filter(r => r.anno === anno).sort((a, b) => (a.giro || 0) - (b.giro || 0)), [righe, anno]);

  const resetForm = () => setForm({ ...CAL_GIRI_EMPTY_FORM, anno });
  useEffect(() => { if (form.id === null) setForm(f => ({ ...f, anno })); }, [anno]);

  const startEdit = (riga) => {
    setForm({
      id: riga.id,
      anno: riga.anno ?? anno,
      giro: riga.giro ?? "",
      mesi: parseMesiSelezionati(riga.mese_uscita),
      consegna_materiali: riga.consegna_materiali ?? "",
      riunioni: riga.riunioni ?? "",
      inizio_giro: riga.inizio_giro ?? "",
      fine_giro: riga.fine_giro ?? "",
      dati_a_editori: riga.dati_a_editori ?? "",
    });
    window.scrollTo({ top: 0, behavior: "smooth" });
  };

  const toggleMese = (mese) => setForm(f => ({ ...f, mesi: f.mesi.includes(mese) ? f.mesi.filter(m => m !== mese) : [...f.mesi, mese] }));

  const salvaForm = async () => {
    if (!form.anno) { showToast("Anno obbligatorio", "err"); return; }
    setSaving(true);
    const payload = {
      anno: Number(form.anno),
      giro: form.giro === "" ? null : Number(form.giro),
      mese_uscita: form.mesi.length > 0 ? form.mesi.join(", ") : null,
      consegna_materiali: form.consegna_materiali || null,
      riunioni: form.riunioni || null,
      inizio_giro: form.inizio_giro || null,
      fine_giro: form.fine_giro || null,
      dati_a_editori: form.dati_a_editori || null,
      updated_at: new Date().toISOString(),
    };
    if (form.id) {
      const r = await fetch(`${SUPABASE_URL}/rest/v1/calendario_giri?id=eq.${form.id}`, {
        method: "PATCH",
        headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=representation" },
        body: JSON.stringify(payload),
      });
      const data = await r.json();
      if (r.ok && data?.[0]) { setRighe(prev => prev.map(x => x.id === form.id ? data[0] : x)); showToast("Riga aggiornata"); resetForm(); }
      else showToast(data?.code === "23505" ? `Il giro ${payload.giro} ${payload.anno} esiste già` : "Errore salvataggio", "err");
    } else {
      const r = await fetch(`${SUPABASE_URL}/rest/v1/calendario_giri`, {
        method: "POST",
        headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=representation" },
        body: JSON.stringify({ ...payload, ordine: righe.length }),
      });
      const data = await r.json();
      if (r.ok && data?.[0]) { setRighe(prev => [...prev, data[0]]); showToast("Giro aggiunto"); resetForm(); }
      else showToast(data?.code === "23505" ? `Il giro ${payload.giro} ${payload.anno} esiste già: modifica la riga esistente` : "Errore creazione riga", "err");
    }
    setSaving(false);
  };

  const eliminaRiga = async (id) => {
    if (!confirm("Eliminare questa riga del calendario?")) return;
    const r = await fetch(`${SUPABASE_URL}/rest/v1/calendario_giri?id=eq.${id}`, {
      method: "DELETE",
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}` },
    });
    if (r.ok) { setRighe(prev => prev.filter(x => x.id !== id)); if (form.id === id) resetForm(); showToast("Riga eliminata"); }
    else showToast("Errore eliminazione", "err");
  };

  if (loading) return <div style={{ padding: 40, color: T.textMid, fontSize: "13px" }}>Caricamento calendario...</div>;

  const campo = (label, children) => (
    <div>
      <label style={{ color: T.textMid, fontSize: "10px", letterSpacing: "0.08em", textTransform: "uppercase", display: "block", marginBottom: 4 }}>{label}</label>
      {children}
    </div>
  );

  return (
    <div style={{ flex: 1, overflow: "auto", padding: 20 }}>
      {/* FORM DI INSERIMENTO / MODIFICA */}
      <div style={{ background: T.surface, border: `1px solid ${form.id ? T.accent : T.border}`, borderRadius: 12, padding: 20, marginBottom: 24 }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16 }}>
          <span style={{ color: T.accent, fontWeight: "700", fontSize: "13px" }}>{form.id ? "✎ MODIFICA GIRO" : "+ NUOVO GIRO"}</span>
          {form.id && <button style={{ ...css.btn(), fontSize: "11px", padding: "3px 10px" }} onClick={resetForm}>Annulla modifica</button>}
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "80px 80px 1fr 1fr 1fr", gap: 12, marginBottom: 14 }}>
          {campo("Anno", <input type="number" style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.anno ?? ""} onChange={e => setForm(f => ({ ...f, anno: e.target.value === "" ? null : Number(e.target.value) }))} />)}
          {campo("Giro", <input type="number" style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.giro} onChange={e => setForm(f => ({ ...f, giro: e.target.value }))} placeholder="es. 1" />)}
          {campo("Consegna materiali", <input type="date" style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.consegna_materiali} onChange={e => setForm(f => ({ ...f, consegna_materiali: e.target.value }))} />)}
          {campo("Inizio giro", <input type="date" style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.inizio_giro} onChange={e => setForm(f => ({ ...f, inizio_giro: e.target.value }))} />)}
          {campo("Fine giro", <input type="date" style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.fine_giro} onChange={e => setForm(f => ({ ...f, fine_giro: e.target.value }))} />)}
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 12, marginBottom: 14 }}>
          {campo("Riunioni", <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.riunioni} onChange={e => setForm(f => ({ ...f, riunioni: e.target.value }))} placeholder="es. 29-30 settembre + 1-3 ottobre" />)}
          {campo("Dati a editori", <input type="date" style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.dati_a_editori} onChange={e => setForm(f => ({ ...f, dati_a_editori: e.target.value }))} />)}
        </div>
        <div style={{ marginBottom: 16 }}>
          <label style={{ color: T.textMid, fontSize: "10px", letterSpacing: "0.08em", textTransform: "uppercase", display: "block", marginBottom: 6 }}>Mese uscita</label>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
            {MESI_LABELS.map(m => (
              <label key={m} style={{ display: "flex", alignItems: "center", gap: 5, cursor: "pointer", padding: "4px 10px", borderRadius: 9, border: `1px solid ${form.mesi.includes(m) ? T.accent : T.border}`, background: form.mesi.includes(m) ? T.accent + "18" : "transparent" }}>
                <input type="checkbox" checked={form.mesi.includes(m)} onChange={() => toggleMese(m)} style={{ accentColor: T.accent }} />
                <span style={{ fontSize: "12px", color: form.mesi.includes(m) ? T.accent : T.textMid }}>{m}</span>
              </label>
            ))}
          </div>
        </div>
        <div style={{ display: "flex", justifyContent: "flex-end", gap: 8 }}>
          <button style={css.btn("accent")} onClick={salvaForm} disabled={saving}>{saving ? "Salvataggio..." : form.id ? "💾 Salva modifiche" : "+ Aggiungi Giro"}</button>
        </div>
      </div>

      {/* TABELLA DI CONSULTAZIONE */}
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 12 }}>
        <span style={{ color: T.textMid, fontSize: "11px", letterSpacing: "0.08em", textTransform: "uppercase" }}>Anno</span>
        <select style={{ ...css.input, width: 110 }} value={anno} onChange={e => setAnno(Number(e.target.value))}>
          {anniDisponibili.map(y => <option key={y} value={y}>{y}</option>)}
        </select>
        <button style={css.btn()} onClick={() => setAnno(a => a - 1)}>← {anno - 1}</button>
        <button style={css.btn()} onClick={() => setAnno(a => a + 1)}>{anno + 1} →</button>
        <div style={{ flex: 1 }} />
        <span style={{ color: T.textDim, fontSize: "11px" }}>{righeAnno.length} giri</span>
      </div>

      <table style={css.table}>
        <thead>
          <tr>
            <th style={{ ...css.th, width: 60 }}>Giro</th>
            <th style={css.th}>Mese uscita</th>
            <th style={css.th}>Consegna materiali</th>
            <th style={css.th}>Riunioni</th>
            <th style={css.th}>Inizio giro</th>
            <th style={css.th}>Fine giro</th>
            <th style={css.th}>Dati a editori</th>
            <th style={{ ...css.th, width: 60 }}></th>
          </tr>
        </thead>
        <tbody>
          {righeAnno.map(riga => (
            <tr key={riga.id}>
              <td style={{ ...css.td, fontWeight: "600", color: T.accent }}>{riga.giro ?? "—"}</td>
              <td style={css.td}>{riga.mese_uscita || "—"}</td>
              <td style={css.td}>{fmtDataIt(riga.consegna_materiali)}</td>
              <td style={css.td}>{riga.riunioni || "—"}</td>
              <td style={css.td}>{fmtDataIt(riga.inizio_giro)}</td>
              <td style={css.td}>{fmtDataIt(riga.fine_giro)}</td>
              <td style={css.td}>{fmtDataIt(riga.dati_a_editori)}</td>
              <td style={{ ...css.td, textAlign: "center", whiteSpace: "nowrap" }}>
                <button title="Modifica riga" style={{ ...css.btn(), padding: "2px 6px", fontSize: "11px", marginRight: 4 }} onClick={() => startEdit(riga)}>✎</button>
                <button title="Elimina riga" style={{ ...css.btn(), padding: "2px 6px", fontSize: "11px", color: T.red, borderColor: T.red }} onClick={() => eliminaRiga(riga.id)}>✕</button>
              </td>
            </tr>
          ))}
          {righeAnno.length === 0 && (
            <tr><td colSpan={8} style={{ ...css.td, textAlign: "center", color: T.textMid, padding: 30 }}>Nessun giro per il {anno}. Usa il form sopra per aggiungerne uno.</td></tr>
          )}
        </tbody>
      </table>

      {toast && (
        <div style={{ position: "fixed", bottom: 24, left: "50%", transform: "translateX(-50%)", background: toast.type === "err" ? cv("#4a1a2a", "#fdecec") : cv("#1a3a2a", "#e7f6ee"), border: `1px solid ${toast.type === "err" ? T.red : T.green}`, color: toast.type === "err" ? T.red : T.green, borderRadius: 12, padding: "8px 20px", fontSize: "12px", zIndex: 999, boxShadow: OMBRA_POPUP }}>
          {toast.msg}
        </div>
      )}
    </div>
  );
}

// Dropdown con ricerca testuale — selezione singola
function SearchableSelect({ value, onChange, options, placeholder = "Tutti", labelKey = null, valueKey = null, width = 180 }) {
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState("");
  const filtered = options.filter(o => {
    const label = labelKey ? o[labelKey] : o;
    return String(label).toLowerCase().includes(search.toLowerCase());
  });
  const currentLabel = value === "tutti" || value === null
    ? placeholder
    : (labelKey ? (options.find(o => o[valueKey] === value)?.[labelKey] || value) : value);
  return (
    <div style={{ position: "relative" }}>
      <button style={{ ...css.btn(value !== "tutti" && value !== null ? "attivo" : "default"), minWidth: width, display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8 }} onClick={() => setOpen(o => !o)}>
        <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: width - 30 }}>{currentLabel}</span>
        <span>▾</span>
      </button>
      {open && (
        <div style={{ position: "absolute", top: "100%", left: 0, zIndex: 50, background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 9, minWidth: width, maxHeight: 300, display: "flex", flexDirection: "column", marginTop: 4, boxShadow: OMBRA_POPUP }}>
          <div style={{ padding: "8px 10px", borderBottom: `1px solid ${T.border}`, flexShrink: 0 }}>
            <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} placeholder="Cerca..." value={search} onChange={e => setSearch(e.target.value)} autoFocus />
          </div>
          <div style={{ overflowY: "auto", flex: 1 }}>
            <div style={{ padding: "7px 12px", cursor: "pointer", fontSize: "12px", color: value === "tutti" || value === null ? T.accent : T.textMid, borderBottom: `1px solid ${T.border}22` }}
              onClick={() => { onChange("tutti"); setOpen(false); setSearch(""); }}>{placeholder}</div>
            {filtered.map((o, i) => {
              const val = valueKey ? o[valueKey] : o;
              const label = labelKey ? o[labelKey] : o;
              const selected = value === val;
              return (
                <div key={i} style={{ padding: "7px 12px", cursor: "pointer", fontSize: "12px", color: selected ? T.accent : T.text, background: selected ? T.accent + "18" : "transparent", borderBottom: `1px solid ${T.border}22` }}
                  onClick={() => { onChange(val); setOpen(false); setSearch(""); }}>{label}</div>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}

// Dropdown con ricerca testuale — selezione multipla
function SearchableMultiSelect({ values, onChange, options, placeholder = "Tutti", width = 180, renderOption }) {
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState("");
  const label = (o) => renderOption ? renderOption(o) : o;
  const filtered = options.filter(o => label(o).toLowerCase().includes(search.toLowerCase()));
  return (
    <div style={{ position: "relative" }}>
      <button style={{ ...css.btn(values.length > 0 ? "attivo" : "default"), minWidth: width, display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8 }} onClick={() => setOpen(o => !o)}>
        <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: width - 30 }}>
          {values.length === 0 ? placeholder : renderOption ? values.map(renderOption).join(", ") : `${values.length} selezionati`}
        </span>
        <span>▾</span>
      </button>
      {open && (
        <div style={{ position: "absolute", top: "100%", left: 0, zIndex: 50, background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 9, minWidth: width, maxHeight: 320, display: "flex", flexDirection: "column", marginTop: 4, boxShadow: OMBRA_POPUP }}>
          <div style={{ padding: "8px 10px", borderBottom: `1px solid ${T.border}`, flexShrink: 0 }}>
            <input style={{ ...css.input, width: "100%", boxSizing: "border-box", marginBottom: 6 }} placeholder="Cerca..." value={search} onChange={e => setSearch(e.target.value)} autoFocus />
            <div style={{ display: "flex", justifyContent: "space-between" }}>
              <span style={{ color: T.textMid, fontSize: "11px" }}>{filtered.length} voci</span>
              <span style={{ color: T.accent, fontSize: "11px", cursor: "pointer" }} onClick={() => onChange([])}>Deseleziona tutti</span>
            </div>
          </div>
          <div style={{ overflowY: "auto", flex: 1 }}>
            {filtered.map((o, i) => (
              <label key={i} style={{ display: "flex", alignItems: "center", gap: 8, padding: "7px 12px", cursor: "pointer", borderBottom: `1px solid ${T.border}22`, background: values.includes(o) ? T.accent + "18" : "transparent" }}>
                <input type="checkbox" checked={values.includes(o)} onChange={() => onChange(values.includes(o) ? values.filter(x => x !== o) : [...values, o])} style={{ accentColor: T.accent }} />
                <span style={{ fontSize: "12px", color: values.includes(o) ? T.accent : T.text }}>{label(o)}</span>
              </label>
            ))}
          </div>
          <div style={{ padding: 8, borderTop: `1px solid ${T.border}`, flexShrink: 0 }}>
            <button style={{ ...css.btn("accent"), width: "100%" }} onClick={() => { setOpen(false); setSearch(""); }}>Applica</button>
          </div>
        </div>
      )}
    </div>
  );
}

// Tendina ricercabile per Giri Vendita / Extragiri / Campagne nella schermata principale di
// Giri e Cedole e Fine Giro: appena aperta mostra già tutti i giri/cedole presenti (niente
// da digitare per vederli), permette di cercare per nome o per EAN (mostra solo i giri/cedole
// in cui compare quell'EAN), e affianca a ciascuna voce un tastino per ingrigire (chiudere) o
// riaprire la riga senza toccare i titoli. Aperti in ordine alfabetico, poi i chiusi sotto.
function TendinaGiroCedola({ items, eanIndex, statoMap, onToggleChiuso, selected, onSelect, placeholder, accentColor = T.accent, ruolo, width = 260 }) {
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState("");
  const [eanSearch, setEanSearch] = useState("");

  const filtratiPerEan = useMemo(() => {
    const q = eanSearch.trim();
    if (!q) return items;
    return items.filter(it => (eanIndex[it] || []).some(ean => ean.includes(q)));
  }, [items, eanSearch, eanIndex]);

  const ordinati = useMemo(() => {
    const aperti = filtratiPerEan.filter(it => !statoMap[it]).sort((a, b) => a.localeCompare(b, "it", { sensitivity: "base" }));
    const chiusi = filtratiPerEan.filter(it => statoMap[it]).sort((a, b) => a.localeCompare(b, "it", { sensitivity: "base" }));
    return [...aperti, ...chiusi];
  }, [filtratiPerEan, statoMap]);

  const visibili = useMemo(() => ordinati.filter(it => it.toLowerCase().includes(search.toLowerCase())), [ordinati, search]);

  const chiudiTendina = () => { setOpen(false); setSearch(""); setEanSearch(""); };

  return (
    <div style={{ position: "relative", width }}>
      <button
        style={{ ...css.btn(selected ? "attivo" : "default"), width: "100%", display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8, borderColor: selected ? accentColor : T.border, color: selected ? accentColor : T.text }}
        onClick={() => setOpen(o => !o)}
      >
        <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{selected || placeholder}</span>
        <span>▾</span>
      </button>
      {open && (
        <div style={{ position: "absolute", top: "100%", left: 0, zIndex: 60, background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 9, width: Math.max(width, 280), maxHeight: 380, display: "flex", flexDirection: "column", marginTop: 4, boxShadow: OMBRA_POPUP }}>
          <div style={{ padding: "8px 10px", borderBottom: `1px solid ${T.border}`, flexShrink: 0, display: "flex", flexDirection: "column", gap: 6 }}>
            <input autoFocus placeholder="Cerca nome..." value={search} onChange={e => setSearch(e.target.value)} style={{ ...css.input, width: "100%", boxSizing: "border-box" }} />
            <input placeholder="Cerca per EAN..." value={eanSearch} onChange={e => setEanSearch(e.target.value)} style={{ ...css.input, width: "100%", boxSizing: "border-box" }} />
          </div>
          <div style={{ overflowY: "auto", flex: 1 }}>
            {visibili.length === 0 && <div style={{ padding: "12px", fontSize: "11px", color: T.textMid, textAlign: "center" }}>Nessun risultato</div>}
            {visibili.map(it => {
              const chiusoFlag = !!statoMap[it];
              const isSel = selected === it;
              return (
                <div key={it} style={{ display: "flex", alignItems: "center", gap: 6, padding: "6px 8px 6px 12px", borderBottom: `1px solid ${T.border}22`, background: isSel ? accentColor + "18" : "transparent", opacity: chiusoFlag ? 0.55 : 1 }}>
                  <div
                    style={{ flex: 1, cursor: "pointer", fontSize: "12px", color: chiusoFlag ? T.textMid : (isSel ? accentColor : T.text), textDecoration: chiusoFlag ? "line-through" : "none" }}
                    onClick={() => { onSelect(it); chiudiTendina(); }}
                  >
                    {it}
                  </div>
                  {ruolo !== "agente" && (
                    <button
                      title={chiusoFlag ? "Riapri" : "Segna come chiuso"}
                      onClick={() => onToggleChiuso(it)}
                      style={{ ...css.btn(), padding: "2px 7px", fontSize: "10px", flexShrink: 0 }}
                    >
                      {chiusoFlag ? "↺ Riapri" : "⏹ Chiudi"}
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}

// ─── Fine Giro: "Agenti per editore e titolo" (sezione richiudibile) ────────
// Pivot editore → titoli × agenti delle copie prenotate per i titoli visibili (stessa associazione
// cliente→agente del riquadro sulle celle: terne, terne editori nuovi, dedotta per gli editori nuovi).
// Un cliente seguito da più agenti conta per ciascuno, quindi la somma degli agenti può superare il totale.
const BLOCCO_AGENTI_TITOLI = 150;
// Canali in cui lavorano gli agenti: rete (Libraccio, Religiose, Coop, Indipendenti) + Grossisti.
// Fastbook + GD e Centrolibri li inserisce la sede: esclusi.
const CANALI_AGENTI = ["LIBRACCIO", "LIB_RELIGIOSE", "LIB_COOP", "INDIPENDENTI_ALTRE_CATENE", "GROSSISTI"];
function SezioneAgentiTitoli({ titoli, token, clienteSel, canaliIds }) {
  const [aperta, setAperta] = useState(false);
  const [stato, setStato] = useState({ caricamento: false, errore: null, righe: null, agenti: {} });
  const [espansi, setEspansi] = useState(() => new Set());
  const ids = useMemo(() => titoli.map(t => t.id).sort((a, b) => a - b), [titoli]);
  const chiave = `${ids.join(",")}|${clienteSel || ""}|${(canaliIds || []).join(",")}`;

  useEffect(() => {
    if (!aperta || !ids.length) return;
    let vivo = true;
    const timer = setTimeout(async () => {
      setStato(s => ({ ...s, caricamento: true, errore: null }));
      try {
        const righe = [], agenti = {};
        for (let i = 0; i < ids.length; i += BLOCCO_AGENTI_TITOLI) {
          const r = await fetch(`${SUPABASE_URL}/rest/v1/rpc/fine_giro_agenti_titoli`, {
            method: "POST",
            headers: { apikey: SUPABASE_KEY, Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
            body: JSON.stringify({ p_titoli: ids.slice(i, i + BLOCCO_AGENTI_TITOLI), p_cliente: clienteSel || null, p_canali: canaliIds?.length ? canaliIds : null }),
          });
          const d = await r.json();
          if (!r.ok) throw new Error(d?.message || `Errore ${r.status}`);
          righe.push(...d.righe); Object.assign(agenti, d.agenti);
          if (!vivo) return;
        }
        if (vivo) setStato({ caricamento: false, errore: null, righe, agenti });
      } catch (e) { if (vivo) setStato(s => ({ ...s, caricamento: false, errore: e.message })); }
    }, 500);
    return () => { vivo = false; clearTimeout(timer); };
  }, [aperta, chiave]); // eslint-disable-line react-hooks/exhaustive-deps

  const pivot = useMemo(() => {
    if (!stato.righe) return null;
    const perTitolo = {}, totAgente = {};
    stato.righe.forEach(([tid, ag, q]) => {
      const k = ag || "__SENZA__";
      (perTitolo[tid] = perTitolo[tid] || {})[k] = (perTitolo[tid][k] || 0) + q;
      if (ag) totAgente[ag] = (totAgente[ag] || 0) + q;
    });
    const agenti = Object.keys(totAgente).sort((a, b) => totAgente[b] - totAgente[a]);
    const editori = {};
    titoli.forEach(t => {
      const v = perTitolo[t.id];
      if (!v) return;
      const ed = t.editore_nome || "—";
      const e = editori[ed] || (editori[ed] = { nome: ed, valori: {}, titoli: [] });
      const tot = t._tot || 0; // prenotato del titolo (come in tabella): la somma degli agenti conta due volte i clienti condivisi
      e.titoli.push({ t, valori: v, tot });
      Object.entries(v).forEach(([k, q]) => { e.valori[k] = (e.valori[k] || 0) + q; });
    });
    const lista = Object.values(editori).map(e => ({ ...e, tot: e.titoli.reduce((s, x) => s + x.tot, 0), titoli: e.titoli.sort((a, b) => b.tot - a.tot) }))
      .sort((a, b) => b.tot - a.tot);
    const senza = lista.reduce((s, e) => s + (e.valori.__SENZA__ || 0), 0);
    return { agenti, totAgente, lista, senza };
  }, [stato.righe, titoli]);

  const nomeAgente = (c) => stato.agenti[c] || c;
  const toggle = (ed) => setEspansi(s => { const n = new Set(s); n.has(ed) ? n.delete(ed) : n.add(ed); return n; });

  const esporta = () => {
    if (!pivot) return;
    const XLSX = window.XLSX;
    const intest = ["EDITORE", "EAN", "TITOLO", "PRENOTATO", ...pivot.agenti.map(nomeAgente), "SENZA AGENTE"];
    const rows = [];
    pivot.lista.forEach(e => {
      rows.push([e.nome, "", "TOTALE EDITORE", e.tot, ...pivot.agenti.map(a => e.valori[a] || 0), e.valori.__SENZA__ || 0]);
      e.titoli.forEach(x => rows.push([e.nome, x.t.ean, x.t.titolo, x.tot, ...pivot.agenti.map(a => x.valori[a] || 0), x.valori.__SENZA__ || 0]));
    });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([intest, ...rows]), "AGENTI");
    XLSX.writeFile(wb, `AGENTI_PER_EDITORE_TITOLO${clienteSel ? "_" + clienteSel : ""}.xlsx`);
  };

  const cellaNum = (q, forte) => (
    <td style={{ ...css.td, padding: "5px 10px", textAlign: "right", fontVariantNumeric: "tabular-nums", color: q ? T.text : T.textDim, fontWeight: forte ? 700 : 400 }}>{q ? q.toLocaleString("it") : "·"}</td>
  );
  const th = { ...css.th, padding: "6px 10px", textAlign: "right", position: "sticky", top: 0, background: T.surface, zIndex: 1 };
  const thPrima = { ...th, textAlign: "left", left: 0, zIndex: 2, minWidth: 280 };
  const tdPrima = (sfondo) => ({ ...css.td, padding: "5px 10px", position: "sticky", left: 0, background: sfondo, zIndex: 1, maxWidth: 340, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" });

  return (
    <div style={{ borderBottom: `1px solid ${T.border}`, background: T.surface, flexShrink: 0 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 12, padding: "8px 20px", cursor: "pointer", userSelect: "none" }} onClick={() => setAperta(a => !a)}>
        <span style={{ color: T.textMid, fontSize: "11px", width: 10 }}>{aperta ? "▾" : "▸"}</span>
        <span style={{ color: T.accent, fontWeight: 700, fontSize: "12px", letterSpacing: "0.06em" }}>AGENTI PER EDITORE E TITOLO</span>
        <span style={{ color: T.textDim, fontSize: "11px" }}>Libraccio · Religiose · Coop · Indipendenti · Grossisti</span>
        <span style={{ color: T.textMid, fontSize: "12px" }}>
          {!aperta ? `${ids.length} titoli visibili` : stato.caricamento ? "Calcolo in corso…" : pivot ? `${pivot.agenti.length} agenti · ${pivot.lista.length} editori${pivot.senza ? ` · ${pivot.senza.toLocaleString("it")} copie senza agente` : ""}${clienteSel ? ` · cliente ${clienteSel}` : ""}` : ""}
        </span>
        {aperta && pivot && (
          <span style={{ marginLeft: "auto", display: "flex", gap: 8 }} onClick={e => e.stopPropagation()}>
            <button style={{ ...css.btn(), padding: "3px 10px", fontSize: "11px" }} onClick={() => setEspansi(new Set(pivot.lista.map(e => e.nome)))}>Apri tutti</button>
            <button style={{ ...css.btn(), padding: "3px 10px", fontSize: "11px" }} onClick={() => setEspansi(new Set())}>Chiudi tutti</button>
            <button style={{ ...css.btn("accent"), padding: "3px 10px", fontSize: "11px" }} onClick={esporta}>↓ Excel</button>
          </span>
        )}
      </div>
      {aperta && (
        <div style={{ padding: "0 20px 12px" }}>
          {stato.errore && <div style={{ color: T.red, fontSize: "12px", marginBottom: 8 }}>✕ {stato.errore}</div>}
          {!ids.length && <div style={{ color: T.textMid, fontSize: "12px" }}>Nessun titolo con i filtri attuali.</div>}
          {pivot && (
            <div style={{ maxHeight: "45vh", overflow: "auto", border: `1px solid ${T.border}`, borderRadius: 9, opacity: stato.caricamento ? 0.5 : 1 }}>
              <table style={{ borderCollapse: "separate", borderSpacing: 0, minWidth: "100%" }}>
                <thead>
                  <tr>
                    <th style={thPrima}>Editore / titolo</th>
                    <th style={th}>Prenotato</th>
                    {pivot.agenti.map(a => <th key={a} style={{ ...th, whiteSpace: "nowrap" }} title={a}>{nomeAgente(a)}</th>)}
                    <th style={th}>Senza agente</th>
                  </tr>
                </thead>
                <tbody>
                  {pivot.lista.map(e => {
                    const aperto = espansi.has(e.nome);
                    return (
                      <Fragment key={e.nome}>
                        <tr style={{ cursor: "pointer" }} onClick={() => toggle(e.nome)}>
                          <td style={{ ...tdPrima(T.surface), fontWeight: 700, color: T.accent }}>
                            <span style={{ color: T.textMid, display: "inline-block", width: 14 }}>{aperto ? "▾" : "▸"}</span>{e.nome}
                            <span style={{ color: T.textMid, fontWeight: 400, fontSize: "11px" }}> · {e.titoli.length} {e.titoli.length === 1 ? "titolo" : "titoli"}</span>
                          </td>
                          {cellaNum(e.tot, true)}
                          {pivot.agenti.map(a => <Fragment key={a}>{cellaNum(e.valori[a], true)}</Fragment>)}
                          {cellaNum(e.valori.__SENZA__, true)}
                        </tr>
                        {aperto && e.titoli.map(x => (
                          <tr key={x.t.id}>
                            <td style={{ ...tdPrima(cv("#1c2648", "#f6f8fd")), paddingLeft: 30, color: T.text }} title={`${x.t.ean} · ${x.t.titolo}`}>
                              <span style={{ color: T.textMid, fontSize: "10px", fontFamily: "monospace", marginRight: 8 }}>{x.t.ean}</span>{x.t.titolo}
                            </td>
                            {cellaNum(x.tot)}
                            {pivot.agenti.map(a => <Fragment key={a}>{cellaNum(x.valori[a])}</Fragment>)}
                            {cellaNum(x.valori.__SENZA__)}
                          </tr>
                        ))}
                      </Fragment>
                    );
                  })}
                  <tr>
                    <td style={{ ...tdPrima(T.surface), fontWeight: 700, borderTop: `1px solid ${T.borderHi}` }}>Totale agenti</td>
                    <td style={{ ...css.td, borderTop: `1px solid ${T.borderHi}` }}></td>
                    {pivot.agenti.map(a => <td key={a} style={{ ...css.td, padding: "5px 10px", textAlign: "right", fontWeight: 700, borderTop: `1px solid ${T.borderHi}`, fontVariantNumeric: "tabular-nums" }}>{pivot.totAgente[a].toLocaleString("it")}</td>)}
                    <td style={{ ...css.td, padding: "5px 10px", textAlign: "right", fontWeight: 700, borderTop: `1px solid ${T.borderHi}` }}>{pivot.senza ? pivot.senza.toLocaleString("it") : "·"}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// ─── Checklist "Editori del giro" (Giri e cedole) ──────────────────────────
// Tutti gli editori attivi dell'anagrafica (ranking_editori) in ordine di ranking: chi ha già
// titoli nel giro selezionato viene depennato, chi manca resta in evidenza. Il tasto "Escludi"
// toglie un editore dai mancanti per quel solo giro (tabella giro_editori_esclusi).
const AMBRA = "#e0a84c";
const normNomeEd = (s) => String(s ?? "").replace(/\s+/g, " ").trim().toUpperCase();
function PannelloEditoriGiro({ titoli, giroLabel, token }) {
  const [aperto, setAperto] = useState(false); // all'apertura della pagina parte sempre chiuso
  const [anagrafica, setAnagrafica] = useState([]);
  const [esclusi, setEsclusi] = useState(new Set());
  const [vista, setVista] = useState("tutti");
  const [cerca, setCerca] = useState("");
  const [errore, setErrore] = useState("");
  const [inCorso, setInCorso] = useState(null);
  const hdr = { apikey: SUPABASE_KEY, Authorization: `Bearer ${token}` };

  const toggleAperto = () => setAperto(a => !a);

  useEffect(() => {
    sbFetch("ranking_editori?select=editore_nome,codice_editore,ranking,cedola,account_editore,stato_rpn,attivo", token)
      .then(r => setAnagrafica(Array.isArray(r) ? r : [])).catch(e => setErrore(e.message));
  }, [token]);
  useEffect(() => {
    setEsclusi(new Set());
    if (!giroLabel) return;
    sbFetch(`giro_editori_esclusi?select=editore_nome&giro_label=eq.${encodeURIComponent(giroLabel)}`, token)
      .then(r => setEsclusi(new Set((Array.isArray(r) ? r : []).map(x => x.editore_nome)))).catch(e => setErrore(e.message));
  }, [token, giroLabel]);

  const { righe, extra, conteggi } = useMemo(() => {
    const titoliGiro = giroLabel ? titoli.filter(t => t.giro_label === giroLabel) : [];
    const perNome = {}, perCodice = {};
    titoliGiro.forEach(t => {
      const n = normNomeEd(t.editore_nome); if (n) perNome[n] = (perNome[n] || 0) + 1;
      const c = String(t.codice_editore ?? "").trim(); if (c) perCodice[c] = (perCodice[c] || 0) + 1;
    });
    const nomiAnag = new Set();
    const righe = anagrafica
      .filter(a => a.attivo !== false && a.editore_nome)
      .sort((a, b) => (a.ranking ?? 9999) - (b.ranking ?? 9999) || a.editore_nome.localeCompare(b.editore_nome))
      .map(a => {
        const n = normNomeEd(a.editore_nome); nomiAnag.add(n);
        const nTitoli = perNome[n] || (a.codice_editore ? perCodice[String(a.codice_editore).trim()] : 0) || 0;
        const stato = nTitoli > 0 ? "presente" : esclusi.has(a.editore_nome) ? "escluso" : "mancante";
        return { ...a, nTitoli, stato };
      });
    const codiciAnag = new Set(anagrafica.map(a => String(a.codice_editore ?? "").trim()).filter(Boolean));
    const extra = [...new Set(titoliGiro.filter(t => !nomiAnag.has(normNomeEd(t.editore_nome)) && !codiciAnag.has(String(t.codice_editore ?? "").trim())).map(t => t.editore_nome).filter(Boolean))].sort();
    const conteggi = { tutti: righe.length, presente: 0, mancante: 0, escluso: 0 };
    righe.forEach(r => { conteggi[r.stato]++; });
    return { righe, extra, conteggi };
  }, [titoli, giroLabel, anagrafica, esclusi]);

  const visibili = righe.filter(r => (vista === "tutti" || r.stato === vista) && (!cerca || r.editore_nome.toLowerCase().includes(cerca.toLowerCase())));

  const cambiaEsclusione = async (nome, escludi) => {
    setInCorso(nome); setErrore("");
    try {
      const r = escludi
        ? await fetch(`${SUPABASE_URL}/rest/v1/giro_editori_esclusi`, { method: "POST", headers: { ...hdr, "Content-Type": "application/json", Prefer: "resolution=ignore-duplicates,return=minimal" }, body: JSON.stringify({ giro_label: giroLabel, editore_nome: nome }) })
        : await fetch(`${SUPABASE_URL}/rest/v1/giro_editori_esclusi?giro_label=eq.${encodeURIComponent(giroLabel)}&editore_nome=eq.${encodeURIComponent(nome)}`, { method: "DELETE", headers: hdr });
      if (!r.ok) throw new Error((await r.json().catch(() => ({}))).message || `Errore ${r.status}`);
      setEsclusi(prev => { const s = new Set(prev); escludi ? s.add(nome) : s.delete(nome); return s; });
    } catch (e) { setErrore(e.message); } finally { setInCorso(null); }
  };

  const cella = { padding: "5px 10px", borderBottom: `1px solid ${T.border}55`, fontSize: "12px", display: "flex", alignItems: "center", minWidth: 0 };
  const colonne = "56px minmax(220px, 2fr) 60px minmax(120px, 1fr) 70px 110px 110px";
  const filtri = [["tutti", "Tutti", T.text], ["mancante", "Mancanti", AMBRA], ["presente", "Presenti", T.green], ["escluso", "Esclusi", T.textMid]];

  return (
    <div style={{ borderBottom: `1px solid ${T.border}`, background: T.surface, flexShrink: 0 }}>
      <div onClick={toggleAperto} style={{ padding: "8px 20px", display: "flex", alignItems: "center", gap: 12, cursor: "pointer", userSelect: "none" }}>
        <span style={{ color: T.textMid, fontSize: "11px", width: 10 }}>{aperto ? "▾" : "▸"}</span>
        <span style={{ color: T.accent, fontWeight: 700, fontSize: "12px", letterSpacing: "0.06em" }}>EDITORI DEL GIRO</span>
        {giroLabel ? (
          <span style={{ color: T.textMid, fontSize: "12px" }}>
            Giro {giroLabel} · <span style={{ color: T.green }}>{conteggi.presente} presenti</span> · <span style={{ color: conteggi.mancante ? AMBRA : T.green, fontWeight: 700 }}>{conteggi.mancante} mancanti</span>
            {conteggi.escluso > 0 && <> · {conteggi.escluso} esclusi</>} · su {conteggi.tutti} in anagrafica
          </span>
        ) : <span style={{ color: T.textMid, fontSize: "12px" }}>seleziona un solo giro per vedere quali editori mancano</span>}
        {giroLabel && (
          <button onClick={e => { e.stopPropagation(); toggleAperto(); }} style={{ ...css.btn(aperto ? "default" : "accent"), marginLeft: "auto", padding: "4px 12px" }}>
            {aperto ? "▲ Chiudi elenco" : "▼ Apri elenco"}
          </button>
        )}
      </div>
      {aperto && giroLabel && (
        <div style={{ padding: "0 20px 12px" }}>
          <div style={{ display: "flex", gap: 8, alignItems: "center", marginBottom: 8, flexWrap: "wrap" }}>
            {filtri.map(([k, label, col]) => (
              <button key={k} onClick={() => setVista(k)} style={{ ...css.btn(vista === k ? "attivo" : "default"), padding: "4px 10px", ...(vista !== k ? { color: col } : {}) }}>
                {label} ({k === "tutti" ? conteggi.tutti : conteggi[k]})
              </button>
            ))}
            <input style={{ ...css.input, width: 200 }} placeholder="Cerca editore…" value={cerca} onChange={e => setCerca(e.target.value)} />
            {errore && <span style={{ color: T.red, fontSize: "11px" }}>{errore}</span>}
          </div>
          <div style={{ maxHeight: "38vh", overflowY: "auto", border: `1px solid ${T.border}`, borderRadius: 9 }}>
            <div style={{ display: "grid", gridTemplateColumns: colonne }}>
              {["Rank", "Editore", "Cat.", "Account", "Titoli", "Stato", ""].map((h, i) => (
                <div key={i} style={{ ...cella, position: "sticky", top: 0, zIndex: 1, background: T.surface, color: T.textMid, fontSize: "10px", letterSpacing: "0.08em", textTransform: "uppercase", borderBottom: `1px solid ${T.border}` }}>{h}</div>
              ))}
              {visibili.map(r => {
                const presente = r.stato === "presente", escluso = r.stato === "escluso", manca = r.stato === "mancante";
                const sfondo = manca ? AMBRA + "1f" : "transparent";
                const testo = presente || escluso ? T.textMid : T.text;
                const c = { ...cella, background: sfondo, color: testo };
                return (
                  <Fragment key={r.editore_nome}>
                    <div style={{ ...c, fontVariantNumeric: "tabular-nums" }}>{r.ranking ?? "—"}</div>
                    <div style={{ ...c, fontWeight: manca ? 700 : 400, textDecoration: presente ? "line-through" : "none", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={r.editore_nome}>
                      {r.editore_nome}{r.stato_rpn === "in_arrivo" && <span style={{ ...css.tag(T.purple), marginLeft: 8 }}>in arrivo</span>}
                    </div>
                    <div style={c}>{r.cedola || "—"}</div>
                    <div style={{ ...c, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.account_editore || "—"}</div>
                    <div style={{ ...c, fontVariantNumeric: "tabular-nums" }}>{r.nTitoli || ""}</div>
                    <div style={c}>
                      {presente && <span style={{ color: T.green, fontWeight: 700 }}>✓ presente</span>}
                      {manca && <span style={{ color: AMBRA, fontWeight: 700 }}>● manca</span>}
                      {escluso && <span style={{ color: T.textMid }}>⊘ escluso</span>}
                    </div>
                    <div style={c}>
                      {!presente && (
                        <button disabled={inCorso === r.editore_nome} onClick={() => cambiaEsclusione(r.editore_nome, !escluso)}
                          style={{ ...css.btn(), padding: "2px 8px", fontSize: "11px", color: escluso ? T.green : T.textMid }}
                          title={escluso ? "Rimetti tra gli editori attesi in questo giro" : "Questo editore non partecipa a questo giro"}>
                          {escluso ? "↺ Includi" : "⊘ Escludi"}
                        </button>
                      )}
                    </div>
                  </Fragment>
                );
              })}
            </div>
            {!visibili.length && <div style={{ padding: 12, color: T.textMid, fontSize: "12px" }}>Nessun editore in questa vista.</div>}
          </div>
          {extra.length > 0 && (
            <div style={{ marginTop: 8, color: AMBRA, fontSize: "11px" }}>
              Nel giro ma non in anagrafica editori: {extra.join(" · ")}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// ─── Avviso nuovi editori nei giri ─────────────────────────────────────────
// All'accesso, in tempo reale a ogni salvataggio di titoli (e comunque ogni 5 minuti) legge dal
// database gli editori presenti in ciascun giro
// (anno corrente e due successivi, cedole extra escluse) e li confronta con quelli già notificati
// all'utente (utente_editori_visti). Le novità compaiono in un popup da chiudere, una volta sola:
// lo snapshot si aggiorna appena il popup compare. Non conta chi ha inserito l'editore.
// Al primo accesso in assoluto si registra la situazione senza avvisare.
const giroOrdine = (g) => { const [n, a] = String(g).split(" "); return Number(a || 0) * 100 + Number(n || 0); };
const AVVISO_EDITORI_OGNI_MS = 5 * 60 * 1000;
function AvvisoEditoriNuovi({ token, userId }) {
  const [novita, setNovita] = useState(null);
  const popupAperto = useRef(false);
  const inCorso = useRef(false);

  const controlla = useCallback(async () => {
    if (!userId || popupAperto.current || inCorso.current) return;
    inCorso.current = true;
    try {
      const anno = new Date().getFullYear();
      const anni = [anno, anno + 1, anno + 2].map(a => `giro_label.like.*%20${a}`).join(",");
      const righe = await sbFetch(`titoli?select=giro_label,editore_nome,ranking_editore&or=(${anni})`, token);
      if (!Array.isArray(righe) || !righe.length) return;
      const attuale = {}, rank = {};
      righe.forEach(t => {
        const g = t.giro_label, e = t.editore_nome?.trim();
        if (!g || g === "EXTRA" || !e) return;
        (attuale[g] = attuale[g] || new Set()).add(e);
        rank[e] = Math.min(rank[e] ?? 9999, t.ranking_editore ?? 9999);
      });
      const snapshot = Object.fromEntries(Object.keys(attuale).sort().map(g => [g, [...attuale[g]].sort()]));
      const salva = () => fetch(`${SUPABASE_URL}/rest/v1/utente_editori_visti`, {
        method: "POST",
        headers: { apikey: SUPABASE_KEY, Authorization: `Bearer ${token}`, "Content-Type": "application/json", Prefer: "resolution=merge-duplicates,return=minimal" },
        body: JSON.stringify({ user_id: userId, snapshot, updated_at: new Date().toISOString() }),
      }).catch(() => {});
      const rows = await sbFetch(`utente_editori_visti?select=snapshot&user_id=eq.${userId}`, token);
      if (!Array.isArray(rows)) return;
      if (!rows.length) { await salva(); return; } // primo accesso: nessun avviso
      const visti = rows[0].snapshot || {};
      const nuovi = Object.keys(attuale).sort((a, b) => giroOrdine(a) - giroOrdine(b))
        .map(g => ({ giro: g, editori: [...attuale[g]].filter(e => !(visti[g] || []).includes(e)).sort((a, b) => rank[a] - rank[b] || a.localeCompare(b)) }))
        .filter(x => x.editori.length);
      if (nuovi.length) { popupAperto.current = true; setNovita(nuovi); }
      const canon = (o) => JSON.stringify(Object.keys(o).sort().map(k => [k, [...(o[k] || [])].sort()]));
      if (canon(visti) !== canon(snapshot)) await salva();
    } catch { /* riprova al prossimo giro */ } finally { inCorso.current = false; }
  }, [token, userId]);

  // Tempo reale: il database manda un segnale vuoto ("giro-editori") a ogni salvataggio di titoli;
  // si ricontrolla dopo 3s (un import fa più salvataggi di fila). Il controllo ogni 5 minuti
  // resta come rete di sicurezza se la connessione in tempo reale cade.
  const daRicontrollare = useRef(false);
  useEffect(() => {
    controlla();
    const id = setInterval(controlla, AVVISO_EDITORI_OGNI_MS);
    let attesa = null;
    const client = createClient(SUPABASE_URL, SUPABASE_KEY, { auth: { persistSession: false, autoRefreshToken: false } });
    const canale = client.channel("giro-editori")
      .on("broadcast", { event: "titoli_cambiati" }, () => {
        clearTimeout(attesa);
        attesa = setTimeout(() => { if (popupAperto.current) daRicontrollare.current = true; else controlla(); }, 3000);
      })
      .subscribe();
    return () => { clearInterval(id); clearTimeout(attesa); client.removeChannel(canale); };
  }, [controlla]);

  const chiudi = () => {
    popupAperto.current = false; setNovita(null);
    if (daRicontrollare.current) { daRicontrollare.current = false; setTimeout(controlla, 500); }
  };

  if (!novita) return null;
  const totale = novita.reduce((s, x) => s + x.editori.length, 0);
  return (
    <div style={{ position: "fixed", inset: 0, background: "#000a", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center" }} onClick={chiudi}>
      <div style={{ background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 12, padding: 24, width: 520, maxWidth: "92vw", maxHeight: "80vh", display: "flex", flexDirection: "column" }} onClick={e => e.stopPropagation()}>
        <div style={{ color: T.accent, fontWeight: 700, fontSize: "13px", letterSpacing: "0.06em", marginBottom: 4 }}>🆕 NUOVI EDITORI NEI GIRI</div>
        <div style={{ color: T.textMid, fontSize: "12px", marginBottom: 14 }}>Dall'ultimo avviso {totale === 1 ? "è stato aggiunto 1 editore" : `sono stati aggiunti ${totale} editori`}:</div>
        <div style={{ overflowY: "auto", flex: 1 }}>
          {novita.map(({ giro, editori }) => (
            <div key={giro} style={{ marginBottom: 14 }}>
              <div style={{ color: T.text, fontWeight: 700, fontSize: "12px", marginBottom: 6 }}>Giro {giro} <span style={{ color: T.textMid, fontWeight: 400 }}>· {editori.length}</span></div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "4px 16px" }}>
                {editori.map(e => <div key={e} style={{ color: T.green, fontSize: "12px" }}>+ {e}</div>)}
              </div>
            </div>
          ))}
        </div>
        <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 12 }}>
          <button style={css.btn("accent")} onClick={chiudi}>Ho capito</button>
        </div>
      </div>
    </div>
  );
}

function ModuloCedola({ titoli, giriList, onUpdateTitolo, onDeleteTitolo, spalmatura, canali = [], prenotato, ruolo, token, onTitoliChange, userAccount, statoChiusure, onToggleChiusura, onPubblicaRpn }) {
  const [giroLabelSel, setGiroLabelSel] = useState([]);
  const [extraSel, setExtraSel] = useState([]);
  const [giroSel, setGiroSel] = useState([]);
  const [search, setSearch] = useState("");
  const [filterFlag, setFilterFlag] = useState("tutti");
  const [filterEditori, setFilterEditori] = useState([]);
  const [filterAccount, setFilterAccount] = useState([]);
  useEffect(() => { if (ruolo === 'agente' && userAccount) { setFilterAccount(prev => prev.length > 0 ? prev : [userAccount]); } }, [ruolo, userAccount]);
  const [editingId, setEditingId] = useState(null);
  const [sortKey, setSortKey] = useState("n_cedola");
  const [showNuovoGiro, setShowNuovoGiro] = useState(false);
  const [showNuovoTitolo, setShowNuovoTitolo] = useState(false);
  const [showCaricoSemplice, setShowCaricoSemplice] = useState(false);
  const [toastCedola, setToastCedola] = useState(null);
  const showToastCedola = (msg, type = "ok") => { setToastCedola({ msg, type }); setTimeout(() => setToastCedola(null), 3000); };

  // Edit inline obiettivo assegnato (matitina in tabella, senza apertura modale completa)
  const [editingObjId, setEditingObjId] = useState(null);
  const [objInputValue, setObjInputValue] = useState("");
  const [savingObjId, setSavingObjId] = useState(null);
  const [savingTop100Id, setSavingTop100Id] = useState(null);

  const toggleTop100 = async (t) => {
    setSavingTop100Id(t.id);
    const nuovoValore = !t.top_100;
    const ok = await sbUpdateTitolo(t.id, { top_100: nuovoValore }, token);
    setSavingTop100Id(null);
    if (!ok) { showToastCedola("Errore nell'aggiornamento Top 100", "err"); return; }
    onUpdateTitolo({ ...t, top_100: nuovoValore });
    showToastCedola(nuovoValore ? "Aggiunto a Top 100" : "Rimosso da Top 100");
  };

  const startEditObj = (t) => { setEditingObjId(t.id); setObjInputValue(t.obiettivo_assegnato ?? ""); };
  const cancelEditObj = () => { setEditingObjId(null); setObjInputValue(""); };

  const saveEditObj = async (t) => {
    const nuovoValore = objInputValue === "" ? null : parseInt(objInputValue, 10);
    if (objInputValue !== "" && (isNaN(nuovoValore) || nuovoValore < 0)) {
      showToastCedola("Valore obiettivo non valido", "err");
      return;
    }
    if (nuovoValore === (t.obiettivo_assegnato ?? null)) { cancelEditObj(); return; }
    setSavingObjId(t.id);
    const ok = await sbUpdateTitolo(t.id, { obiettivo_assegnato: nuovoValore }, token);
    setSavingObjId(null);
    if (!ok) { showToastCedola("Errore nel salvataggio dell'obiettivo", "err"); return; }
    onUpdateTitolo({ ...t, obiettivo_assegnato: nuovoValore });
    showToastCedola("Obiettivo aggiornato");
    setEditingObjId(null);
    setObjInputValue("");
  };


  // Form nuovo giro
  const emptyGiro = { numero: "", anno: new Date().getFullYear(), descrizione: "" };
  const [formGiro, setFormGiro] = useState(emptyGiro);
  const [savingGiro, setSavingGiro] = useState(false);

  const saveNuovoGiro = async () => {
    if (!formGiro.numero || !formGiro.anno) { showToastCedola("Numero e anno obbligatori", "err"); return; }
    setSavingGiro(true);
    const r = await fetch(`${SUPABASE_URL}/rest/v1/giri`, {
      method: "POST",
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
      body: JSON.stringify([{ numero: parseInt(formGiro.numero), anno: parseInt(formGiro.anno), descrizione: formGiro.descrizione || null }]),
    });
    if (r.ok) {
      showToastCedola(`Giro ${formGiro.numero} ${formGiro.anno} creato`);
      setShowNuovoGiro(false);
      setFormGiro(emptyGiro);
      if (onTitoliChange) onTitoliChange();
    } else {
      const err = await r.text();
      showToastCedola(`Errore: ${err}`, "err");
    }
    setSavingGiro(false);
  };

  // Form nuovo titolo manuale
  const emptyTitolo = { ean: "", titolo: "", autore: "", editore_nome: "", codice_editore: "", prezzo: "", uscita: "", formato: "Cover", n_cedola: "", giro_label: "", posizione: "", obiettivo_assegnato: "", account_editore: "", note_comunicazione: "", note: "" };
  const [formTitolo, setFormTitolo] = useState(emptyTitolo);
  const [savingTitolo, setSavingTitolo] = useState(false);
  const [inserisciDopo, setInserisciDopo] = useState(null); // titolo sotto cui inserire (tasto "+ sotto")

  // "+ sotto" su una riga: nuovo titolo nella stessa cedola, subito dopo quella riga.
  // L'ordine in cedola (e su RPN) è ranking editore → editore → posizione: il nuovo titolo
  // prende l'editore della riga e la posizione successiva, i titoli seguenti scendono di un posto.
  const apriInserisciSotto = (t) => {
    setInserisciDopo(t);
    setFormTitolo({
      ...emptyTitolo,
      giro_label: t.giro_label || "", n_cedola: t.n_cedola || "",
      editore_nome: t.editore_nome || "", codice_editore: t.codice_editore || "",
      account_editore: t.account_editore || "", formato: t.formato || "Cover",
      posizione: String((t.posizione || 0) + 1),
    });
    setShowNuovoTitolo(true);
  };
  // "+ Titolo" dalla barra: se è aperta una sola cedola, giro e cedola sono già compilati.
  const apriNuovoTitolo = () => {
    setInserisciDopo(null);
    const giri = [...new Set(filtered.map(t => t.giro_label).filter(Boolean))];
    setFormTitolo({ ...emptyTitolo, giro_label: giri.length === 1 ? giri[0] : "", n_cedola: cedolaUnica || "" });
    setShowNuovoTitolo(true);
  };
  const giriLabelAll = useMemo(() => [...new Set(titoli.map(t => t.giro_label).filter(Boolean))].sort((a, b) => { const [na, ya] = a.split(" "); const [nb, yb] = b.split(" "); return Number(yb) - Number(ya) || Number(nb) - Number(na); }), [titoli]);

  const saveNuovoTitolo = async () => {
    const mancanti = [];
    if (!formTitolo.ean?.trim()) mancanti.push("EAN");
    if (!formTitolo.titolo?.trim()) mancanti.push("Titolo");
    if (!formTitolo.n_cedola?.trim()) mancanti.push("N° Cedola");
    if (!formTitolo.giro_label) mancanti.push("Giro");
    if (mancanti.length > 0) {
      showToastCedola(`Campo obbligatorio mancante: ${mancanti.join(", ")}`, "err"); return;
    }
    setSavingTitolo(true);

    // Eredita il ranking_editore dai titoli già esistenti dello stesso editore.
    // ATTENZIONE: lo stesso codice_editore può essere condiviso da imprint diversi con ranking diversi
    // (es. "A94" = sia ADELPHI che ADELPHI RAGAZZI). Quindi il nome editore è più affidabile del codice
    // per identificare l'imprint corretto: 1) codice+nome insieme, 2) nome da solo, 3) codice da solo.
    let candidati = titoli.filter(t => t.ranking_editore != null && formTitolo.codice_editore && formTitolo.editore_nome && t.codice_editore === formTitolo.codice_editore && t.editore_nome === formTitolo.editore_nome);
    if (candidati.length === 0 && formTitolo.editore_nome) {
      candidati = titoli.filter(t => t.ranking_editore != null && t.editore_nome === formTitolo.editore_nome);
    }
    if (candidati.length === 0 && formTitolo.codice_editore) {
      candidati = titoli.filter(t => t.ranking_editore != null && t.codice_editore === formTitolo.codice_editore);
    }
    let rankingEditoreEredita = null;
    if (candidati.length > 0) {
      const conteggio = {};
      candidati.forEach(t => { conteggio[t.ranking_editore] = (conteggio[t.ranking_editore] || 0) + 1; });
      const [valorePiuFrequente] = Object.entries(conteggio).sort((a, b) => b[1] - a[1] || Number(a[0]) - Number(b[0]))[0];
      rankingEditoreEredita = Number(valorePiuFrequente);
    }

    // Sequenza per editore: i titoli dello stesso editore nella stessa cedola condividono la numerazione "posizione" (es. 1..15 Adelphi, 1..20 Harper).
    // nelle cedole con "Segui la sequenza del file" la posizione è unica per tutta la cedola
    const ordineFileCed = titoli.some(t => t.n_cedola === formTitolo.n_cedola && t.ordine_file);
    const gruppoCedola = titoli.filter(t => t.giro_label === formTitolo.giro_label && t.n_cedola === formTitolo.n_cedola && (ordineFileCed || t.editore_nome === formTitolo.editore_nome));
    const maxPos = gruppoCedola.reduce((m, t) => Math.max(m, t.posizione || 0), 0);
    const posRichiesta = formTitolo.posizione ? parseInt(formTitolo.posizione, 10) : null;
    // Se non indicata o fuori range, il titolo va in fondo alla cedola
    const posizioneFinale = (posRichiesta && posRichiesta >= 1 && posRichiesta <= maxPos + 1) ? posRichiesta : maxPos + 1;
    if (posizioneFinale <= maxPos) {
      // Spinge giù di un posto tutti i titoli della cedola da quella posizione in poi
      const daSpostare = gruppoCedola.filter(t => (t.posizione || 0) >= posizioneFinale);
      await Promise.all(daSpostare.map(async t => {
        const nuovaPos = (t.posizione || 0) + 1;
        const ok = await sbUpdateTitolo(t.id, { posizione: nuovaPos }, token);
        if (ok) onUpdateTitolo({ ...t, posizione: nuovaPos });
      }));
    }

    const payload = {
      ean: formTitolo.ean.trim(),
      titolo: formTitolo.titolo,
      autore: formTitolo.autore || null,
      editore_nome: formTitolo.editore_nome || null,
      codice_editore: formTitolo.codice_editore || null,
      ranking_editore: rankingEditoreEredita,
      prezzo: parseFloat(String(formTitolo.prezzo).replace(",", ".")) || null,
      uscita: formTitolo.uscita || null,
      formato: formTitolo.formato || "Cover",
      n_cedola: formTitolo.n_cedola,
      giro_label: formTitolo.giro_label,
      posizione: posizioneFinale,
      obiettivo_assegnato: parseInt(formTitolo.obiettivo_assegnato) || null,
      account_editore: formTitolo.account_editore || null,
      note_comunicazione: formTitolo.note_comunicazione || null,
      note: formTitolo.note || null,
    };
    const r = await fetch(`${SUPABASE_URL}/rest/v1/titoli`, {
      method: "POST",
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=representation" },
      body: JSON.stringify([payload]),
    });
    if (r.ok) {
      const data = await r.json();
      showToastCedola(`"${formTitolo.titolo}" aggiunto in posizione ${posizioneFinale}`);
      setShowNuovoTitolo(false);
      setInserisciDopo(null);
      setFormTitolo(emptyTitolo);
      if (onTitoliChange) onTitoliChange();
      if (data?.[0]) onUpdateTitolo(ordineFileCed ? { ...data[0], ordine_file: true } : data[0]);
    } else {
      const err = await r.text();
      showToastCedola(`Errore: ${err}`, "err");
    }
    setSavingTitolo(false);
  };

  const anniDispCedola = useMemo(() => {
    const s = new Set();
    titoli.forEach(t => { if (t.giro_label) { const yr = Number(t.giro_label.split(" ")[1]); if (yr >= 2020) s.add(yr); } });
    return [...s].sort((a, b) => b - a);
  }, [titoli]);
  const [filterAnnoCedola, setFilterAnnoCedola] = useState([]);
  useAnnoUltimoGiro(anniDispCedola, setFilterAnnoCedola);

  const giriLabel = useMemo(() => [...new Set(titoli.filter(t => t.giro_label !== "EXTRA").map(t => t.giro_label).filter(Boolean))]
    .filter(g => filterAnnoCedola.length === 0 || filterAnnoCedola.includes(Number(g.split(" ")[1])))
    .sort((a, b) => { const [na, ya] = a.split(" "); const [nb, yb] = b.split(" "); return Number(yb || 0) - Number(ya || 0) || Number(nb || 0) - Number(na || 0); }), [titoli, filterAnnoCedola]);

  // Anno dedicato alla colonna Extragiri (indipendente dall'anno dei Giri Vendita)
  const anniDispExtraCedola = useMemo(() => {
    const s = new Set([new Date().getFullYear()]);
    titoli.forEach(t => { if (t.giro_label === "EXTRA") { const yr = annoCedolaExtra(t); if (yr !== null && yr >= 2020) s.add(yr); } });
    return [...s].sort((a, b) => b - a);
  }, [titoli]);
  const [filterAnnoExtraCedola, setFilterAnnoExtraCedola] = useState([new Date().getFullYear()]);

  // Cedole extra in ordine alfabetico, filtrate per anno (dal nome della cedola, altrimenti dalla data di uscita del titolo).
  // Le cedole senza data di uscita restano sempre visibili, per non perderle.
  const cedoleExtra = useMemo(() => {
    const anniSel = new Set(filterAnnoExtraCedola);
    const cods = new Set();
    titoli.forEach(t => {
      if (t.giro_label !== "EXTRA" || !t.n_cedola) return;
      if (anniSel.size === 0) { cods.add(t.n_cedola); return; }
      const yr = annoCedolaExtra(t);
      if (yr === null || anniSel.has(yr)) cods.add(t.n_cedola);
    });
    return [...cods].sort((a, b) => a.localeCompare(b, "it", { sensitivity: "base" }));
  }, [titoli, filterAnnoExtraCedola]);

  // Le cedole il cui nome contiene "campagna"/"campagne" vanno nella colonna CAMPAGNE a parte,
  // separate dalle altre cedole extra (solo visualizzazione, nessuna modifica al dato).
  const cedoleExtraPlain = useMemo(() => cedoleExtra.filter(c => !/campagn[ae]/i.test(c)), [cedoleExtra]);
  const cedoleCampagne = useMemo(() => cedoleExtra.filter(c => /campagn[ae]/i.test(c)), [cedoleExtra]);

  // Indici EAN → giro/cedola per la ricerca "in quali giri/cedole compare questo EAN" nelle tendine.
  const eanIndexGiri = useMemo(() => {
    const idx = {};
    titoli.forEach(t => {
      if (!t.giro_label || t.giro_label === "EXTRA" || !t.ean) return;
      if (!idx[t.giro_label]) idx[t.giro_label] = [];
      idx[t.giro_label].push(t.ean);
    });
    return idx;
  }, [titoli]);
  const eanIndexExtra = useMemo(() => {
    const idx = {};
    titoli.forEach(t => {
      if (t.giro_label !== "EXTRA" || !t.n_cedola || !t.ean) return;
      if (!idx[t.n_cedola]) idx[t.n_cedola] = [];
      idx[t.n_cedola].push(t.ean);
    });
    return idx;
  }, [titoli]);
  const statoGiro = statoChiusure?.giro || {};
  const statoExtra = statoChiusure?.extra || {};

  const cedole = useMemo(() => { const t = giroLabelSel.length === 0 ? titoli.filter(t => filterAnnoCedola.length === 0 || filterAnnoCedola.includes(Number((t.giro_label||"").split(" ")[1]))) : titoli.filter(t => giroLabelSel.includes(t.giro_label)); return [...new Set(t.map(t => t.n_cedola).filter(Boolean))].sort(); }, [titoli, giroLabelSel, filterAnnoCedola]);
  const accounts = useMemo(() => { const t = giroSel.length === 0 ? (giroLabelSel.length === 0 ? titoli : titoli.filter(t => giroLabelSel.includes(t.giro_label))) : titoli.filter(t => giroSel.includes(t.n_cedola)); return [...new Set(t.map(t => t.account_editore).filter(Boolean))].sort(); }, [titoli, giroLabelSel, giroSel]);
  const editori = useMemo(() => { const t = giroSel.length === 0 ? (giroLabelSel.length === 0 ? titoli : titoli.filter(t => giroLabelSel.includes(t.giro_label))) : titoli.filter(t => giroSel.includes(t.n_cedola)); return [...new Set(t.map(t => t.editore_nome).filter(Boolean))].sort(); }, [titoli, giroLabelSel, giroSel]);

  const resetSelezione = () => { setGiroLabelSel([]); setExtraSel([]); setGiroSel([]); setFilterEditori([]); setFilterAccount([]); setSearch(""); setFilterFlag("tutti"); };

  const filtered = useMemo(() => titoli
    .filter(t => extraSel.length > 0 ? (t.giro_label === "EXTRA" && extraSel.includes(t.n_cedola)) : (giroLabelSel.length === 0 || giroLabelSel.includes(t.giro_label)))
    .filter(t => giroSel.length === 0 || giroSel.includes(t.n_cedola))
    .filter(t => filterEditori.length === 0 || filterEditori.includes(t.editore_nome))
    .filter(t => filterAccount.length === 0 || filterAccount.includes(t.account_editore))
    .filter(t => { if (!search) return true; const q = search.toLowerCase(); return t.titolo?.toLowerCase().includes(q) || t.autore?.toLowerCase().includes(q) || t.editore_nome?.toLowerCase().includes(q) || t.ean?.includes(q); })
    .filter(t => { if (filterFlag === "triangolo") return t.il_triangolo; if (filterFlag === "top100") return t.top_100; if (filterFlag === "gemelli") return t.ean_gemello_1; return true; })
    .sort((a, b) => { if (sortKey === "n_cedola") return ordinaInCedola(a, b); if (sortKey === "editore") return ((a.ranking_editore ?? 99) - (b.ranking_editore ?? 99)) || (a.editore_nome ?? "").localeCompare(b.editore_nome ?? "") || (a.posizione ?? 0) - (b.posizione ?? 0); if (sortKey === "prezzo") return (b.prezzo ?? 0) - (a.prezzo ?? 0); return 0; }),
  [titoli, giroLabelSel, extraSel, giroSel, search, filterFlag, filterEditori, filterAccount, sortKey]);

  const editingTitolo = titoli.find(t => t.id === editingId);
  // Cedola unica visualizzata (serve per "Pubblica su RPN" e per precompilare "+ Titolo")
  const cedolaUnica = useMemo(() => { const s = new Set(filtered.map(t => t.n_cedola).filter(Boolean)); return s.size === 1 ? [...s][0] : null; }, [filtered]);

  const getObjCanale = (titolo, canale_codice) => objPerCanale(titolo, spalmatura)?.[canale_codice] || 0;

  // Costruisce un foglio nello stesso formato del template ufficiale di import:
  // riga 1 = titolo (merge), riga 2 = legenda (merge), riga 3 = intestazioni, dati da riga 4.
  // Replica ESATTAMENTE la struttura del template ufficiale di import (4 righe prima dei dati:
  // titolo, legenda, intestazioni, riga vuota di separazione) — ModuloImport legge i dati da riga 5
  // (data.slice(4)), quindi questa riga vuota è obbligatoria o la prima riga di dati viene scartata.
  const buildTemplateSheet = (XLSX, title, legend, headers, rows) => {
    const blankRow = headers.map(() => "");
    const ws = XLSX.utils.aoa_to_sheet([[title], [legend], headers, blankRow, ...rows]);
    ws["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: headers.length - 1 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: headers.length - 1 } },
    ];
    ws["!cols"] = headers.map(h => ({ wch: Math.max(12, Math.min(32, h.length + 4)) }));
    ws["!rows"] = [{ hpt: 22 }, { hpt: 16 }, { hpt: 26 }];
    return ws;
  };

  // Numera editori e titoli in sequenza seguendo l'ordine già presente nell'elenco (rispetta
  // ranking_editore/posizione già impostati quando presenti). Non lascia mai vuoto: se il ranking
  // editore non è valorizzato in anagrafica, lo si deduce dall'ordine di comparsa in questo export.
  const computeRanking = (lista) => {
    const rankEditoreMap = new Map();
    const rankTitoloMap = new Map();
    const contatoriTitolo = {};
    let prossimoRankEditore = 1;
    const editoreToRank = {};
    lista.forEach(t => {
      const chiave = t.editore_nome || t.codice_editore || "—";
      if (!(chiave in editoreToRank)) {
        editoreToRank[chiave] = t.ranking_editore ?? prossimoRankEditore;
        prossimoRankEditore = Math.max(prossimoRankEditore, editoreToRank[chiave] + 1);
      }
      rankEditoreMap.set(t.id, editoreToRank[chiave]);
      contatoriTitolo[chiave] = (contatoriTitolo[chiave] || 0) + 1;
      rankTitoloMap.set(t.id, contatoriTitolo[chiave]);
    });
    return { rankEditoreMap, rankTitoloMap };
  };

  const exportAgenti = () => {
    const XLSX = window.XLSX;
    const { rankEditoreMap, rankTitoloMap } = computeRanking(filtered);
    const headers = ["N° CEDOLA","RANK.EDITORE","RANK.TITOLO","EAN","TITOLO","AUTORE","COD.EDITORE","EDITORE","TOP 100","PREZZO","USCITA","NOTE","EAN GEM 1","TITOLO GEM 1","EAN GEM 2","TITOLO GEM 2","EAN GEM 3","TITOLO GEM 3","OBJ INDIPENDENTI & ALTRE CATENE"];
    const rows = filtered.map(t => [t.n_cedola, rankEditoreMap.get(t.id), rankTitoloMap.get(t.id), t.ean, t.titolo, t.autore, t.codice_editore, t.editore_nome, t.top_100 ? "SI" : "", t.prezzo, meseUscita(t), t.note_comunicazione || t.note, t.ean_gemello_1, t.titolo_gemello_1, t.ean_gemello_2, t.titolo_gemello_2, t.ean_gemello_3, t.titolo_gemello_3, getObjCanale(t, 'INDIPENDENTI_ALTRE_CATENE')]);
    const ws = buildTemplateSheet(XLSX, "CEDOLA AGENTI — GIRO " + (giroLabelSel.length === 0 ? "TUTTI" : giroLabelSel.join(", ")), "Esportazione dati cedola per la rete agenti", headers, rows);
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "CEDOLA AGENTI");
    XLSX.writeFile(wb, `CEDOLA_AGENTI_${giroLabelSel.length === 0 ? "TUTTI" : giroLabelSel.join("-")}.xlsx`);
  };

  const exportDirezionale = () => {
    const XLSX = window.XLSX;
    // Colonne = tutti i canali che hanno un peso in spalmatura (ordine per macrogruppo, poi gli altri),
    // così la somma dei canali torna sempre con l'OBJ TOTALE
    const codiciSp = new Set(spalmatura.filter(s => Number(s.percentuale) > 0).map(s => s.canale_codice));
    const ordine = MACROGRUPPI.flatMap(mg => mg.canali);
    const nomeCanale = cod => getCanaleDisplayName(canali.find(c => c.codice === cod) || { codice: cod, nome: cod });
    const canaliDir = [...ordine.filter(c => codiciSp.has(c)), ...[...codiciSp].filter(c => !ordine.includes(c)).sort()]
      .map(codice => ({ codice, label: nomeCanale(codice) }));
    const giroLabelStr = giroLabelSel.length === 0 ? "TUTTI" : giroLabelSel.join(", ");
    const { rankEditoreMap, rankTitoloMap } = computeRanking(filtered);
    const headersCedola = ["N° CEDOLA","RANK.EDITORE","RANK.TITOLO","EAN","TITOLO","AUTORE","COD.EDITORE","EDITORE","TOP 100","PREZZO","USCITA","OBJ TOTALE","NOTE","EAN GEM 1","TITOLO GEM 1","EAN GEM 2","TITOLO GEM 2","EAN GEM 3","TITOLO GEM 3"];
    const rowsCedola = filtered.map(t => [t.n_cedola, rankEditoreMap.get(t.id), rankTitoloMap.get(t.id), t.ean, t.titolo, t.autore, t.codice_editore, t.editore_nome, t.top_100 ? "SI" : "", t.prezzo, meseUscita(t), t.obiettivo_assegnato || 0, t.note_comunicazione || t.note, t.ean_gemello_1, t.titolo_gemello_1, t.ean_gemello_2, t.titolo_gemello_2, t.ean_gemello_3, t.titolo_gemello_3]);
    const wsCedola = buildTemplateSheet(XLSX, "CEDOLA DIREZIONALE — GIRO " + giroLabelStr, "Esportazione dati cedola per la direzione", headersCedola, rowsCedola);
    const headersObj = ["N° CEDOLA","EAN","TITOLO","AUTORE","COD.EDITORE","EDITORE","PREZZO","USCITA","OBJ TOTALE",...canaliDir.map(c => c.label),"SOMMA CANALI","CONTROLLO"];
    const rowsObj = filtered.map(t => {
      const perCanale = objPerCanale(t, spalmatura);
      const valori = canaliDir.map(c => perCanale?.[c.codice] || 0);
      const somma = valori.reduce((s, v) => s + v, 0);
      const controllo = (t.obiettivo_assegnato || 0) > 0 && !perCanale ? `MANCANO PESI SPALMATURA (${t.editore_nome} · ${t.formato || "Cover"})` : "";
      return [t.n_cedola, t.ean, t.titolo, t.autore, t.codice_editore, t.editore_nome, t.prezzo, meseUscita(t), t.obiettivo_assegnato || 0, ...valori, somma, controllo];
    });
    const wsObj = buildTemplateSheet(XLSX, "OBIETTIVI PER CANALE — GIRO " + giroLabelStr, "Ripartizione obiettivi per canale di vendita", headersObj, rowsObj);
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, wsCedola, "CEDOLA"); XLSX.utils.book_append_sheet(wb, wsObj, "OBIETTIVI");
    XLSX.writeFile(wb, `CEDOLA_DIREZIONALE_${giroLabelSel.length === 0 ? "TUTTI" : giroLabelSel.join("-")}.xlsx`);
  };

  // Export nello stesso identico formato del template di import (foglio "CEDOLA", colonne nell'ordine
  // atteso da ModuloImport/COL_MAP), così il file scaricato può essere modificato e ricaricato direttamente.
  const exportTemplateRicaricabile = () => {
    const XLSX = window.XLSX;
    const headers = ["GIRO","EAN","TITOLO","AUTORE","EDITORE","PREZZO","USCITA","OBIETTIVO","TOP 100","PROMOZIONE","NOTE","EAN GEMELLO 1","TITOLO GEMELLO 1","EAN GEMELLO 2","TITOLO GEMELLO 2","EAN GEMELLO 3","TITOLO GEMELLO 3"];
    const rows = filtered.map(t => [
      t.giro_label === "EXTRA" ? "" : t.giro_label,
      t.ean, t.titolo, t.autore, t.editore_nome, t.prezzo, meseUscita(t),
      t.obiettivo_assegnato || "", t.top_100 ? "SI" : "", t.promozione || "", t.note_comunicazione || t.note || "",
      t.ean_gemello_1, t.titolo_gemello_1, t.ean_gemello_2, t.titolo_gemello_2, t.ean_gemello_3, t.titolo_gemello_3,
    ]);
    const ws = buildTemplateSheet(XLSX, "TEMPLATE CEDOLA GIRO — NON MODIFICARE LE INTESTAZIONI", "Colonne obbligatorie: GIRO, EAN, TITOLO, EDITORE, PREZZO • file ricaricabile da \"Carica con Template\"", headers, rows);
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "CEDOLA");
    XLSX.writeFile(wb, `TEMPLATE_CEDOLA_${giroLabelSel.length === 0 ? "TUTTI" : giroLabelSel.join("-")}.xlsx`);
  };

  if (giroLabelSel.length === 0 && extraSel.length === 0) {
    return (
      <div style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "flex-start", gap: 28, padding: "48px 20px", overflowY: "auto" }}>
        <div style={{ color: T.textMid, fontSize: "14px" }}>Seleziona un giro o una cedola extra</div>
        <div style={{ display: "flex", gap: 48, alignItems: "flex-start", justifyContent: "center", flexWrap: "wrap" }}>

          {/* Colonna GIRI VENDITA */}
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 14, width: 260 }}>
            <div style={{ color: T.text, fontSize: "12px", fontWeight: 700, letterSpacing: "0.5px", textTransform: "uppercase" }}>Giri Vendita</div>
            <SearchableMultiSelect values={filterAnnoCedola.map(String)} onChange={v => setFilterAnnoCedola(v.map(Number))} options={anniDispCedola.map(String)} renderOption={v => v} placeholder="Anno" width={140} />
            <TendinaGiroCedola
              items={giriLabel}
              eanIndex={eanIndexGiri}
              statoMap={statoGiro}
              onToggleChiuso={chiave => onToggleChiusura && onToggleChiusura("giro", chiave)}
              selected={null}
              onSelect={g => setGiroLabelSel([g])}
              placeholder="Seleziona un giro..."
              accentColor={T.accent}
              ruolo={ruolo}
              width={260}
            />
          </div>

          {/* Colonna EXTRAGIRI */}
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 14, width: 260 }}>
            <div style={{ color: T.text, fontSize: "12px", fontWeight: 700, letterSpacing: "0.5px", textTransform: "uppercase" }}>Extragiri</div>
            <SearchableMultiSelect values={filterAnnoExtraCedola.map(String)} onChange={v => setFilterAnnoExtraCedola(v.map(Number))} options={anniDispExtraCedola.map(String)} renderOption={v => v} placeholder="Anno" width={140} />
            <TendinaGiroCedola
              items={cedoleExtraPlain}
              eanIndex={eanIndexExtra}
              statoMap={statoExtra}
              onToggleChiuso={chiave => onToggleChiusura && onToggleChiusura("extra", chiave)}
              selected={null}
              onSelect={c => setExtraSel([c])}
              placeholder="Seleziona una cedola extra..."
              accentColor={T.accent}
              ruolo={ruolo}
              width={260}
            />
          </div>

          {/* Colonna CAMPAGNE */}
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 14, width: 260 }}>
            <div style={{ color: T.text, fontSize: "12px", fontWeight: 700, letterSpacing: "0.5px", textTransform: "uppercase" }}>Campagne</div>
            <SearchableMultiSelect values={filterAnnoExtraCedola.map(String)} onChange={v => setFilterAnnoExtraCedola(v.map(Number))} options={anniDispExtraCedola.map(String)} renderOption={v => v} placeholder="Anno" width={140} />
            <TendinaGiroCedola
              items={cedoleCampagne}
              eanIndex={eanIndexExtra}
              statoMap={statoExtra}
              onToggleChiuso={chiave => onToggleChiusura && onToggleChiusura("extra", chiave)}
              selected={null}
              onSelect={c => setExtraSel([c])}
              placeholder="Seleziona una campagna..."
              accentColor={T.purple}
              ruolo={ruolo}
              width={260}
            />
          </div>

        </div>
      </div>
    );
  }


  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100%", overflow: "hidden" }}>
      {editingTitolo && (
        <EditModal
          titolo={editingTitolo}
          siblings={titoli}
          onSave={onUpdateTitolo}
          onDelete={id => { onDeleteTitolo && onDeleteTitolo(id); showToastCedola("Riga cancellata"); if (onTitoliChange) onTitoliChange(); }}
          onClose={() => setEditingId(null)}
          token={token}
        />
      )}

      {/* MODAL NUOVO GIRO */}
      {showNuovoGiro && (
        <div style={{ position: "fixed", inset: 0, background: "#000a", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center" }} onClick={() => setShowNuovoGiro(false)}>
          <div style={{ background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 12, padding: 28, width: 380 }} onClick={e => e.stopPropagation()}>
            <div style={{ color: T.accent, fontWeight: "700", fontSize: "13px", marginBottom: 20 }}>NUOVO GIRO</div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12, marginBottom: 12 }}>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Numero *</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} type="number" value={formGiro.numero} onChange={e => setFormGiro(f => ({ ...f, numero: e.target.value }))} placeholder="es. 1" />
              </div>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Anno *</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} type="number" value={formGiro.anno} onChange={e => setFormGiro(f => ({ ...f, anno: e.target.value }))} />
              </div>
            </div>
            <div style={{ marginBottom: 20 }}>
              <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Descrizione</label>
              <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={formGiro.descrizione} onChange={e => setFormGiro(f => ({ ...f, descrizione: e.target.value }))} placeholder="opzionale" />
            </div>
            <div style={{ display: "flex", justifyContent: "flex-end", gap: 8 }}>
              <button style={css.btn()} onClick={() => setShowNuovoGiro(false)}>Annulla</button>
              <button style={css.btn("accent")} onClick={saveNuovoGiro} disabled={savingGiro}>{savingGiro ? "Salvataggio..." : "Crea Giro"}</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL NUOVO TITOLO */}
      {showNuovoTitolo && (
        <div style={{ position: "fixed", inset: 0, background: "#000a", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center" }} onClick={() => setShowNuovoTitolo(false)}>
          <div style={{ background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 12, padding: 28, width: 640, maxHeight: "85vh", overflowY: "auto" }} onClick={e => e.stopPropagation()}>
            <div style={{ color: T.accent, fontWeight: "700", fontSize: "13px", marginBottom: inserisciDopo ? 6 : 20 }}>NUOVO TITOLO</div>
            {inserisciDopo && (
              <div style={{ color: T.textMid, fontSize: "11px", marginBottom: 16, lineHeight: 1.5 }}>
                Sotto <b style={{ color: T.text }}>{inserisciDopo.titolo}</b> ({inserisciDopo.editore_nome || "—"}, pos. {inserisciDopo.posizione ?? "—"}) in cedola <b style={{ color: T.text }}>{inserisciDopo.n_cedola}</b>.
                In cedola i titoli sono in ordine di editore e poi di posizione: se cambi editore, la posizione vale tra i titoli del nuovo editore.
              </div>
            )}
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              {[
                ["ean", "EAN *", "full"], ["titolo", "Titolo *", "full"],
                ["autore", "Autore"], ["editore_nome", "Editore *"],
                ["codice_editore", "Cod. Editore"], ["prezzo", "Prezzo"],
                ["uscita", "Uscita (es. 15/04/2026)"], ["formato", "Formato"],
                ["account_editore", "Account editore"], ["obiettivo_assegnato", "Obiettivo assegnato"],
              ].map(([k, label, span]) => (
                <div key={k} style={span === "full" ? { gridColumn: "1/-1" } : {}}>
                  <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>{label}</label>
                  <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={formTitolo[k]} onChange={e => setFormTitolo(f => ({ ...f, [k]: e.target.value }))} />
                </div>
              ))}
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Giro *</label>
                <select style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={formTitolo.giro_label} onChange={e => setFormTitolo(f => ({ ...f, giro_label: e.target.value }))}>
                  <option value="">— Seleziona —</option>
                  {giriLabelAll.map(g => <option key={g} value={g}>Giro {g}</option>)}
                </select>
              </div>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>N° Cedola *</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={formTitolo.n_cedola} onChange={e => setFormTitolo(f => ({ ...f, n_cedola: e.target.value }))} placeholder="es. 1A 2026" />
              </div>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Posizione per editore</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} type="number" min="1" value={formTitolo.posizione} onChange={e => setFormTitolo(f => ({ ...f, posizione: e.target.value }))} placeholder={(() => {
                  const n = titoli.filter(t => t.giro_label === formTitolo.giro_label && t.n_cedola === formTitolo.n_cedola && t.editore_nome === formTitolo.editore_nome).length;
                  return n > 0 ? `vuoto = in fondo (pos. ${n + 1})` : "vuoto = pos. 1";
                })()} />
              </div>
            </div>
            <div style={{ marginTop: 12 }}>
              <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Note comunicazione</label>
              <textarea style={{ ...css.input, width: "100%", boxSizing: "border-box", height: 50, resize: "vertical" }} value={formTitolo.note_comunicazione} onChange={e => setFormTitolo(f => ({ ...f, note_comunicazione: e.target.value }))} />
            </div>
            <div style={{ marginTop: 10 }}>
              <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Note interne</label>
              <textarea style={{ ...css.input, width: "100%", boxSizing: "border-box", height: 50, resize: "vertical" }} value={formTitolo.note} onChange={e => setFormTitolo(f => ({ ...f, note: e.target.value }))} />
            </div>
            <div style={{ display: "flex", justifyContent: "flex-end", gap: 8, marginTop: 20 }}>
              <button style={css.btn()} onClick={() => setShowNuovoTitolo(false)}>Annulla</button>
              <button style={css.btn("accent")} onClick={saveNuovoTitolo} disabled={savingTitolo}>{savingTitolo ? "Salvataggio..." : "Aggiungi Titolo"}</button>
            </div>
          </div>
        </div>
      )}

      {/* MODALE CARICO SEMPLICE */}
      {showCaricoSemplice && (
        <ModuloCaricoSemplice
          giriList={giriList}
          titoliEsistenti={titoli}
          token={token}
          onClose={() => setShowCaricoSemplice(false)}
          onImportDone={() => { onTitoliChange && onTitoliChange(); showToastCedola("Carico completato"); }}
        />
      )}

      {/* TOAST LOCALE */}
      {toastCedola && (
        <div style={{ position: "fixed", bottom: 24, left: "50%", transform: "translateX(-50%)", background: toastCedola.type === "err" ? cv("#4a1a2a", "#fdecec") : cv("#1a3a2a", "#e7f6ee"), border: `1px solid ${toastCedola.type === "err" ? T.red : T.green}`, color: toastCedola.type === "err" ? T.red : T.green, borderRadius: 12, padding: "8px 20px", fontSize: "12px", zIndex: 999, boxShadow: OMBRA_POPUP }}>
          {toastCedola.msg}
        </div>
      )}
      <div style={{ padding: "12px 20px", borderBottom: `1px solid ${T.border}`, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
        <SearchableMultiSelect values={filterAnnoCedola.map(String)} onChange={v => { setFilterAnnoCedola(v.map(Number)); setGiroLabelSel([]); setExtraSel([]); setGiroSel([]); setFilterEditori([]); }} options={anniDispCedola.map(String)} renderOption={v => v} placeholder="Anno" width={110} />
        <SearchableMultiSelect values={giroLabelSel} onChange={v => { setGiroLabelSel(v); setExtraSel([]); setGiroSel([]); setFilterEditori([]); }} options={giriLabel} renderOption={g => `Giro ${g}`} placeholder="Tutti i giri" width={170} />
        {cedoleExtra.length > 0 && (
          <SearchableMultiSelect values={extraSel} onChange={v => { setExtraSel(v); setGiroLabelSel([]); setGiroSel([]); setFilterEditori([]); }} options={cedoleExtra} placeholder="Cedole Extra" width={170} />
        )}
        <SearchableMultiSelect values={giroSel} onChange={v => { setGiroSel(v); setFilterEditori([]); }} options={cedole} placeholder="Tutte le cedole" width={160} />
        <SearchableMultiSelect values={filterEditori} onChange={setFilterEditori} options={editori} placeholder="Tutti gli editori" width={190} />
        <SearchableMultiSelect values={filterAccount} onChange={setFilterAccount} options={accounts} placeholder="Tutti gli account" width={160} />
        <input style={{ ...css.input, width: 180 }} placeholder="Cerca..." value={search} onChange={e => setSearch(e.target.value)} />
        {["tutti","triangolo","top100","gemelli"].map(f => (
          <button key={f} style={{ ...css.btn(filterFlag === f ? "attivo" : "default"), padding: "5px 10px" }} onClick={() => setFilterFlag(f)}>
            {f === "tutti" ? "Tutti" : f === "triangolo" ? "▲" : f === "top100" ? "★" : "Gem."}
          </button>
        ))}
        <button style={css.btn()} onClick={resetSelezione}>↺ Cambia giro</button>
        <div style={{ marginLeft: "auto", color: T.textMid, fontSize: "11px" }}><span style={{ color: T.text }}>{filtered.length}</span> titoli</div>
        {ruolo !== "agente" && <>
          <button style={{ ...css.btn(), borderColor: T.green, color: T.green }} onClick={() => setShowNuovoGiro(true)}>+ Giro</button>
          <button style={{ ...css.btn(), borderColor: T.green, color: T.green }} onClick={apriNuovoTitolo}>+ Titolo</button>
          <button style={{ ...css.btn(), borderColor: T.blue, color: T.blue }} onClick={() => setShowCaricoSemplice(true)} title="Carica più titoli da file Excel — supporta anche cedole EXTRA">+ Carico</button>
        </>}
        <button style={css.btn("accent")} onClick={exportAgenti}>↓ Download Agenti</button>
        {ruolo !== "agente" && <button style={css.btn("accent")} onClick={exportDirezionale}>↓ Download Direzionali</button>}
        {ruolo !== "agente" && onPubblicaRpn && (
          <button style={{ ...css.btn(), borderColor: "#6366f1", color: "#6366f1" }} disabled={!cedolaUnica}
            title={cedolaUnica ? `Apre "${cedolaUnica}" in Crea cedola su RPN: vedi cosa cambia e pubblichi titoli, ordine e obiettivi` : "Scegli una sola cedola (tendina \"Tutte le cedole\") per pubblicarla su RPN"}
            onClick={() => onPubblicaRpn(cedolaUnica)}>⇪ Pubblica su RPN</button>
        )}
        {ruolo !== "agente" && <button style={{ ...css.btn(), borderColor: T.blue, color: T.blue }} onClick={exportTemplateRicaricabile} title="Genera un file nello stesso formato del template di import, ricaricabile direttamente">↓ Template ricaricabile</button>}
        <a href="https://lafeltrinelli.sharepoint.com/:f:/s/PDE/IgD7OJj1nZrhTKrDAVfuqOc3AQQaTrH4gMuXZT7Ob6Fbm2w?e=mEDMdm" target="_blank" rel="noopener noreferrer" style={{ ...css.btn(), borderColor: "#9c6fcf", color: "#9c6fcf", textDecoration: "none" }}>📄 PDF & Materiali</a>
      </div>
      {ruolo !== "agente" && extraSel.length === 0 && (
        <PannelloEditoriGiro titoli={titoli} giroLabel={giroLabelSel.length === 1 ? giroLabelSel[0] : null} token={token} />
      )}
      <div style={{ flex: 1, overflowY: "auto" }}>
        <table style={css.table}>
          <thead>
            <tr>
              <th style={css.th} onClick={() => setSortKey("n_cedola")}>Cedola{sortKey === "n_cedola" ? " ↓" : ""}</th>
              <th style={{ ...css.th, textAlign: "center" }}>Pos.</th>
              <th style={css.th}>EAN</th><th style={css.th}>Titolo</th><th style={css.th}>Autore</th><th style={css.th}>Cod.Ed.</th>
              <th style={css.th} onClick={() => setSortKey("editore")}>Editore{sortKey === "editore" ? " ↓" : ""}</th>
              <th style={css.th} onClick={() => setSortKey("prezzo")}>€{sortKey === "prezzo" ? " ↓" : ""}</th>
              <th style={css.th}>Uscita</th>
              <th style={css.th}>Obj</th><th style={css.th}>Top 100</th><th style={css.th}>Gemelli</th><th style={css.th}>Note</th><th style={css.th}></th>
            </tr>
          </thead>
          <tbody>
            {filtered.map((t, i) => (
              <tr key={t.id} style={{ background: i % 2 === 0 ? "transparent" : T.surface + "66" }}>
                <td style={{ ...css.td, color: T.textMid, fontSize: "10px", whiteSpace: "nowrap" }}>{t.n_cedola}</td>
                <td style={{ ...css.td, color: T.textMid, fontSize: "11px", textAlign: "center" }}>{t.posizione ?? "—"}</td>
                <td style={{ ...css.td, color: T.textDim, fontFamily: "monospace", fontSize: "11px" }}>{t.ean}</td>
                <td style={{ ...css.td, maxWidth: 260 }}><div style={{ fontWeight: "600", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{t.titolo}</div></td>
                <td style={{ ...css.td, color: T.textMid }}>{t.autore}</td>
                <td style={{ ...css.td, color: T.textMid, fontSize: "11px" }}>{t.codice_editore}</td>
                <td style={{ ...css.td, color: T.accent, fontWeight: "600", whiteSpace: "nowrap" }}>{t.editore_nome}</td>
                <td style={{ ...css.td, whiteSpace: "nowrap" }}>€ {t.prezzo?.toFixed(2)}</td>
                <td style={{ ...css.td, color: T.textMid, fontSize: "11px", whiteSpace: "nowrap" }}>{meseUscita(t) || "—"}</td>
                <td style={{ ...css.td, whiteSpace: "nowrap", minWidth: 130 }}>
                  {(() => {
                    const pren = prenotato.filter(p => p.titolo_id === t.id).reduce((s,p) => s+p.quantita, 0);
                    if (editingObjId === t.id) {
                      return (
                        <div style={{ display: "flex", alignItems: "center", gap: 4 }}>
                          <input
                            autoFocus
                            type="number"
                            min="0"
                            style={{ ...css.input, width: 64, padding: "3px 6px", fontSize: "11px" }}
                            value={objInputValue}
                            onChange={e => setObjInputValue(e.target.value)}
                            onKeyDown={e => { if (e.key === "Enter") saveEditObj(t); if (e.key === "Escape") cancelEditObj(); }}
                            disabled={savingObjId === t.id}
                          />
                          <button title="Salva" style={{ ...css.btn(), padding: "2px 6px", fontSize: "11px", color: T.green, borderColor: T.green }} onClick={() => saveEditObj(t)} disabled={savingObjId === t.id}>✓</button>
                          <button title="Annulla" style={{ ...css.btn(), padding: "2px 6px", fontSize: "11px" }} onClick={cancelEditObj} disabled={savingObjId === t.id}>✕</button>
                        </div>
                      );
                    }
                    return (
                      <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                        <div style={{ flex: 1 }}>
                          <div style={{ fontSize: "11px", marginBottom: 4 }}>{pren.toLocaleString("it")} / {(t.obiettivo_assegnato||0).toLocaleString("it")}</div>
                          <ProgressBar value={pren} total={t.obiettivo_assegnato} />
                        </div>
                        {ruolo !== "agente" && (
                          <button title="Modifica obiettivo" style={{ background: "none", border: "none", cursor: "pointer", color: T.textMid, fontSize: "12px", padding: 2 }} onClick={() => startEditObj(t)}>✎</button>
                        )}
                      </div>
                    );
                  })()}
                </td>

                <td style={css.td}>
                  <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                    {t.il_triangolo && <Badge label="▲" color={T.purple} />}
                    {ruolo !== "agente" ? (
                      <button
                        title={t.top_100 ? "Rimuovi da Top 100" : "Aggiungi a Top 100"}
                        onClick={() => toggleTop100(t)}
                        disabled={savingTop100Id === t.id}
                        style={{
                          background: t.top_100 ? T.accent + "22" : "transparent",
                          border: `1px solid ${t.top_100 ? T.accent : T.border}`,
                          borderRadius: 9,
                          color: t.top_100 ? T.accent : T.textMid,
                          cursor: savingTop100Id === t.id ? "default" : "pointer",
                          fontSize: "11px",
                          padding: "2px 7px",
                          display: "flex",
                          alignItems: "center",
                          gap: 4,
                          opacity: savingTop100Id === t.id ? 0.6 : 1,
                        }}
                      >
                        {t.top_100 ? "★" : "☆"} {savingTop100Id === t.id ? "..." : ""}
                      </button>
                    ) : (
                      t.top_100 && <Badge label="★" color={T.accent} />
                    )}
                  </div>
                </td>
                <td style={css.td}>{t.ean_gemello_1 && <div style={{ fontSize: "10px", color: T.textMid }}><div>{t.ean_gemello_1}</div>{t.ean_gemello_2 && <div>{t.ean_gemello_2}</div>}{t.ean_gemello_3 && <div>{t.ean_gemello_3}</div>}</div>}</td>
                <td style={{ ...css.td, maxWidth: 160 }}>{(t.note || t.note_comunicazione) && <div style={{ fontSize: "11px", color: T.textMid, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: 150 }} title={t.note_comunicazione || t.note}>{t.note_comunicazione || t.note}</div>}</td>
                <td style={{ ...css.td, whiteSpace: "nowrap" }}>
                  <button style={{ ...css.btn(), padding: "3px 9px", fontSize: "11px" }} onClick={() => setEditingId(t.id)}>Edit</button>
                  {ruolo !== "agente" && <button title="Inserisci un nuovo titolo subito sotto questo" style={{ ...css.btn(), padding: "3px 9px", fontSize: "11px", marginLeft: 4, borderColor: T.green, color: T.green }} onClick={() => apriInserisciSotto(t)}>+ sotto</button>}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function ModuloFineGiro({ titoli, prenotato, canali, token, ruolo, spalmatura, userAccount, onPrenotatoUpdated, statoChiusure, onToggleChiusura, onUpdateTitolo }) {
  const anniDispFineGiro = useMemo(() => {
    const s = new Set();
    titoli.forEach(t => { if (t.giro_label && t.giro_label !== "EXTRA") { const yr = Number(t.giro_label.split(" ")[1]); if (yr >= 2020) s.add(yr); } });
    return [...s].sort((a, b) => b - a);
  }, [titoli]);
  // Anno dell'ultimo giro creato: il Giro 1 dell'anno dopo parte già in autunno (es. Giro 1 2027 da ottobre 2026)
  const [filterAnnoFineGiro, setFilterAnnoFineGiro] = useState([]);
  useAnnoUltimoGiro(anniDispFineGiro, setFilterAnnoFineGiro);

  const giriLabel = useMemo(() => [...new Set(titoli.filter(t => t.giro_label !== "EXTRA").map(t => t.giro_label).filter(Boolean))]
    .filter(g => filterAnnoFineGiro.length === 0 || filterAnnoFineGiro.includes(Number(g.split(" ")[1])))
    .sort((a, b) => {
    const [na, ya] = a.split(" "); const [nb, yb] = b.split(" ");
    return Number(yb || 0) - Number(ya || 0) || Number(nb || 0) - Number(na || 0);
  }), [titoli, filterAnnoFineGiro]);

  // Anno dedicato alla colonna Extragiri (indipendente dall'anno dei Giri Vendita)
  const anniDispExtraFineGiro = useMemo(() => {
    const s = new Set([new Date().getFullYear()]);
    titoli.forEach(t => { if (t.giro_label === "EXTRA") { const yr = annoCedolaExtra(t); if (yr !== null && yr >= 2020) s.add(yr); } });
    return [...s].sort((a, b) => b - a);
  }, [titoli]);
  const [filterAnnoExtraFineGiro, setFilterAnnoExtraFineGiro] = useState([new Date().getFullYear()]);

  // Cedole extra in ordine alfabetico, filtrate per anno (dal nome della cedola, altrimenti dalla data di uscita del titolo).
  // Le cedole senza data di uscita restano sempre visibili, per non perderle.
  const cedoleExtra = useMemo(() => {
    const anniSel = new Set(filterAnnoExtraFineGiro);
    const cods = new Set();
    titoli.forEach(t => {
      if (t.giro_label !== "EXTRA" || !t.n_cedola) return;
      if (anniSel.size === 0) { cods.add(t.n_cedola); return; }
      const yr = annoCedolaExtra(t);
      if (yr === null || anniSel.has(yr)) cods.add(t.n_cedola);
    });
    return [...cods].sort((a, b) => a.localeCompare(b, "it", { sensitivity: "base" }));
  }, [titoli, filterAnnoExtraFineGiro]);

  // Le cedole il cui nome contiene "campagna"/"campagne" vanno nella colonna CAMPAGNE a parte,
  // separate dalle altre cedole extra (solo visualizzazione, nessuna modifica al dato).
  const cedoleExtraPlain = useMemo(() => cedoleExtra.filter(c => !/campagn[ae]/i.test(c)), [cedoleExtra]);
  const cedoleCampagne = useMemo(() => cedoleExtra.filter(c => /campagn[ae]/i.test(c)), [cedoleExtra]);

  // Indici EAN → giro/cedola per la ricerca "in quali giri/cedole compare questo EAN" nelle tendine.
  const eanIndexGiri = useMemo(() => {
    const idx = {};
    titoli.forEach(t => {
      if (!t.giro_label || t.giro_label === "EXTRA" || !t.ean) return;
      if (!idx[t.giro_label]) idx[t.giro_label] = [];
      idx[t.giro_label].push(t.ean);
    });
    return idx;
  }, [titoli]);
  const eanIndexExtra = useMemo(() => {
    const idx = {};
    titoli.forEach(t => {
      if (t.giro_label !== "EXTRA" || !t.n_cedola || !t.ean) return;
      if (!idx[t.n_cedola]) idx[t.n_cedola] = [];
      idx[t.n_cedola].push(t.ean);
    });
    return idx;
  }, [titoli]);
  const statoGiro = statoChiusure?.giro || {};
  const statoExtra = statoChiusure?.extra || {};

  const [giroLabelSel, setGiroLabelSel] = useState([]);
  const [extraSel, setExtraSel] = useState([]);
  const [cedolaSel, setCedolaSel] = useState([]);
  const [filterEditori, setFilterEditori] = useState([]);
  const [filterAccount, setFilterAccount] = useState([]);
  useEffect(() => { if (ruolo === 'agente' && userAccount) { setFilterAccount(prev => prev.length > 0 ? prev : [userAccount]); } }, [ruolo, userAccount]);

  // Bottone "Aggiorna da RPN" della pagina Fine Giro: attivo con un singolo Giro
  // selezionato, OPPURE una singola cedola Extra (le extra su RPN non hanno un giro,
  // si cercano per nome cedola — vedi rpnPrenotatoSync.js).
  const [rpnSync, setRpnSync] = useState({ status: "idle", error: null, preview: null }); // idle | loading | preview | importing | done
  const rpnGiroTarget = giroLabelSel.length === 1 ? giroLabelSel[0] : null;
  const rpnCedolaTarget = giroLabelSel.length === 0 && extraSel.length === 1 ? extraSel[0] : null;
  const rpnTargetLabel = rpnGiroTarget ? `Giro ${rpnGiroTarget}` : rpnCedolaTarget;

  // Data/ora ultimo aggiornamento prenotato per il Giro o la Cedola Extra selezionati
  // (basato su importato_at, valorizzato sia dall'import manuale che da "Aggiorna da RPN").
  const titoliTargetRpn = useMemo(() => {
    if (giroLabelSel.length > 0) return titoli.filter(t => giroLabelSel.includes(t.giro_label));
    if (extraSel.length > 0) return titoli.filter(t => t.giro_label === "EXTRA" && extraSel.includes(t.n_cedola));
    return [];
  }, [titoli, giroLabelSel, extraSel]);

  const ultimoAggiornamentoRpn = useMemo(() => {
    if (titoliTargetRpn.length === 0) return null;
    const idSet = new Set(titoliTargetRpn.map(t => t.id));
    let max = null;
    prenotato.forEach(p => { if (idSet.has(p.titolo_id) && p.importato_at && (!max || p.importato_at > max)) max = p.importato_at; });
    return max;
  }, [titoliTargetRpn, prenotato]);

  const avviaSyncRpn = useCallback(async () => {
    if (!rpnGiroTarget && !rpnCedolaTarget) return;
    setRpnSync({ status: "loading", error: null, preview: null });
    try {
      const arrayBuffer = rpnGiroTarget
        ? await fetchPrenotatoRpn(token, rpnGiroTarget)
        : await fetchPrenotatoRpnCedola(token, rpnCedolaTarget);
      // Bugfix: la ricerca EAN va ristretta ai soli titoli del Giro/Cedola di
      // atterraggio selezionato (titoliTargetRpn), non all'intero catalogo.
      // Con l'intero catalogo, un EAN condiviso con un giro/cedola più recente
      // (ristampa/relancio) faceva atterrare silenziosamente la quantità sul
      // titolo dell'altro giro invece che su quello selezionato qui, senza
      // comparire come "non trovato" nell'anteprima.
      const parsed = parseEaggrega(arrayBuffer, titoliTargetRpn);
      setRpnSync({ status: "preview", error: null, preview: parsed });
    } catch (err) {
      // Cedola extra non presente su RPN ma con titoli di editori nuovi entranti (Nuovi editori):
      // non è un errore, il prenotato arriva dalle prenotazioni manuali salvate su Supabase
      // (già sommate nel Fine Giro dai trigger), quindi da RPN non c'è niente da scaricare.
      if (rpnCedolaTarget && /non trovat/i.test(err.message) && /su RPN/i.test(err.message)) {
        const man = await sbFetch(`titoli_manuali?select=id&n_cedola=eq.${encodeURIComponent(rpnCedolaTarget)}&limit=1`, token).catch(() => []);
        if (Array.isArray(man) && man.length) {
          setRpnSync({ status: "idle", error: null, preview: null, info: `"${rpnCedolaTarget}" non è su RPN: contiene titoli di editori nuovi entranti. Il prenotato arriva dalle prenotazioni raccolte e salvate su Supabase ed è già incluso nel Fine Giro, da RPN non c'è niente da scaricare. Attenzione: BookUp mostra questi titoli agli agenti solo se la cedola esiste su RPN (anche vuota): se non l'hai ancora fatto, creala da "Crea cedola su RPN".` });
          return;
        }
      }
      setRpnSync({ status: "idle", error: err.message, preview: null });
    }
  }, [rpnGiroTarget, rpnCedolaTarget, token, titoliTargetRpn]);

  const confermaImportRpn = useCallback(async () => {
    if (!rpnSync.preview) return;
    setRpnSync(s => ({ ...s, status: "importing" }));
    try {
      await importAggregato(token, rpnSync.preview.aggregato, rpnSync.preview.aggregatoClienti);
      setRpnSync({ status: "done", error: null, preview: rpnSync.preview });
      onPrenotatoUpdated && onPrenotatoUpdated();
    } catch (err) {
      setRpnSync(s => ({ ...s, status: "preview", error: err.message }));
    }
  }, [rpnSync.preview, token, onPrenotatoUpdated]);

  // Mentre lo scarico/import da RPN è in corso, avvisa il browser di mostrare il popup nativo
  // "vuoi lasciare la pagina?" se l'utente prova a chiudere o cambiare pagina/tab.
  useEffect(() => {
    if (rpnSync.status !== "loading" && rpnSync.status !== "importing") return;
    const handler = (e) => { e.preventDefault(); e.returnValue = ""; return ""; };
    window.addEventListener("beforeunload", handler);
    return () => window.removeEventListener("beforeunload", handler);
  }, [rpnSync.status]);

  const [filterPromozione, setFilterPromozione] = useState([]);
  const [filterCanale, setFilterCanale] = useState([]);
  const [search, setSearch] = useState("");
  const [sortPren, setSortPren] = useState(null); // null | "asc" | "desc"
  const [soloPrenotati, setSoloPrenotati] = useState(false);
  const [clienteSearch, setClienteSearch] = useState("");
  const [clienteSel, setClienteSel] = useState(null);
  const [clientiList, setClientiList] = useState([]);
  const [clienteDropdownOpen, setClienteDropdownOpen] = useState(false);
  const [prenotatoCliente, setPrenotatoCliente] = useState([]);
  const [auroraEdit, setAuroraEdit] = useState({});
  const [auroraEditing, setAuroraEditing] = useState(null);

  // Passando il mouse su una quantità di canale: copie per agente (clienti → terne), solo agenti veri.
  // Caricato dopo una breve sosta sulla cella e tenuto in memoria per la sessione.
  const [tipAgenti, setTipAgenti] = useState(null); // { x, y, titolo, canale, chiave, dati?, errore? }
  const cacheAgenti = useRef(new Map());
  const attesaAgenti = useRef(null);
  const apriTipAgenti = (e, t, c) => {
    if (ruolo === "agente") return;
    const { clientX: x, clientY: y } = e;
    const chiave = `${t.id}|${c.id}|${clienteSel || ""}`;
    clearTimeout(attesaAgenti.current);
    attesaAgenti.current = setTimeout(async () => {
      const base = { x, y, titolo: t.titolo, canale: getCanaleDisplayName(c), chiave };
      if (cacheAgenti.current.has(chiave)) { setTipAgenti({ ...base, dati: cacheAgenti.current.get(chiave) }); return; }
      setTipAgenti(base);
      try {
        const r = await fetch(`${SUPABASE_URL}/rest/v1/rpc/fine_giro_agenti_cella`, {
          method: "POST",
          headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json" },
          body: JSON.stringify({ p_titolo: t.id, p_canale: c.id, p_cliente: clienteSel || null }),
        });
        const dati = await r.json();
        if (!r.ok) throw new Error(dati?.message || `Errore ${r.status}`);
        cacheAgenti.current.set(chiave, dati);
        setTipAgenti(prev => (prev?.chiave === chiave ? { ...prev, dati } : prev));
      } catch (err) {
        setTipAgenti(prev => (prev?.chiave === chiave ? { ...prev, errore: err.message } : prev));
      }
    }, 250);
  };
  const muoviTipAgenti = (e) => setTipAgenti(prev => (prev ? { ...prev, x: e.clientX, y: e.clientY } : prev));
  const chiudiTipAgenti = () => { clearTimeout(attesaAgenti.current); setTipAgenti(null); };

  const resetFiltri =() => { setGiroLabelSel([]); setExtraSel([]); setCedolaSel([]); setFilterEditori([]); setFilterAccount([]); setFilterPromozione([]); setFilterCanale([]); setSearch(""); setClienteSel(null); setSoloPrenotati(false); };

  useEffect(() => {
    if (!token) return;
    fetch(`${SUPABASE_URL}/rest/v1/prenotato_clienti?select=codice_cliente,nome_cliente&limit=10000`, {
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}` }
    }).then(r => r.json()).then(data => {
      if (!Array.isArray(data)) return;
      const map = {};
      data.forEach(r => { map[r.codice_cliente] = r.nome_cliente; });
      setClientiList(Object.entries(map).map(([cod, nome]) => ({ cod, nome })).sort((a, b) => a.nome.localeCompare(b.nome)));
    });
  }, [token]);

  useEffect(() => {
    if (!clienteSel || !token) { setPrenotatoCliente([]); return; }
    fetch(`${SUPABASE_URL}/rest/v1/prenotato_clienti?codice_cliente=eq.${encodeURIComponent(clienteSel)}&select=titolo_id,canale_id,quantita&limit=100000`, {
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}` }
    }).then(r => r.json()).then(data => { if (Array.isArray(data)) setPrenotatoCliente(data); });
  }, [clienteSel, token]);

  useEffect(() => {
    if (!token) return;
    const auroraCanale = canali.find(c => c.codice === "AURORA");
    if (!auroraCanale) return;
    fetch(`${SUPABASE_URL}/rest/v1/prenotato?canale_id=eq.${auroraCanale.id}&select=titolo_id,quantita&limit=10000`, {
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}` }
    }).then(r => r.json()).then(data => {
      if (!Array.isArray(data)) return;
      const map = {}; data.forEach(r => { map[r.titolo_id] = r.quantita; }); setAuroraEdit(map);
    });
  }, [token, canali]);

  const saveAurora = async (titoloId, qta) => {
    const auroraCanale = canali.find(c => c.codice === "AURORA");
    if (!auroraCanale) return;
    await fetch(`${SUPABASE_URL}/rest/v1/rpc/upsert_prenotato`, {
      method: "POST",
      headers: { "Content-Type": "application/json", "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}` },
      body: JSON.stringify({ payload: [{ titolo_id: titoloId, canale_id: auroraCanale.id, quantita: parseInt(qta) || 0 }] }),
    });
    setAuroraEdit(prev => ({ ...prev, [titoloId]: parseInt(qta) || 0 }));
    setAuroraEditing(null);
  };

  // Titoli già iscritti a un lancio settimanale (per EAN). num_lancio è salvato ×10 (480 = lancio 48).
  const [filterLanciato, setFilterLanciato] = useState("tutti");
  const [lanciByEan, setLanciByEan] = useState({});
  useEffect(() => {
    if (!token) return;
    sbFetch("lanci_settimanali?select=ean,anno_lancio,num_lancio&order=anno_lancio.desc,num_lancio.desc", token).then(data => {
      if (!Array.isArray(data)) return;
      const map = {};
      data.forEach(r => {
        if (!r.ean) return;
        const etichetta = `${r.num_lancio / 10}/${String(r.anno_lancio).slice(-2)}`;
        if (!map[r.ean]) map[r.ean] = [];
        if (!map[r.ean].includes(etichetta)) map[r.ean].push(etichetta);
      });
      setLanciByEan(map);
    });
  }, [token]);

  // Uscita prevista: soglia sul prenotato TOTALE del titolo (tutti i canali, a prescindere
  // da filtri cliente/agente), salvo scelta manuale salvata sul titolo.
  const [filterUscita, setFilterUscita] = useState("tutti");
  const [uscitaOverride, setUscitaOverride] = useState({});
  useEffect(() => {
    const map = {};
    titoli.forEach(t => { if (t.uscita_giorno_override) map[t.id] = t.uscita_giorno_override; });
    setUscitaOverride(map);
  }, [titoli]);
  const totPrenRealeByTitolo = useMemo(() => {
    const map = {};
    prenotato.forEach(p => { map[p.titolo_id] = (map[p.titolo_id] || 0) + p.quantita; });
    return map;
  }, [prenotato]);
  const uscitaTitolo = useCallback(t => {
    const calcolato = giornoDaSoglia(totPrenRealeByTitolo[t.id] || 0);
    const override = uscitaOverride[t.id] || null;
    return { giorno: override || calcolato, calcolato, forzato: !!override && override !== calcolato };
  }, [totPrenRealeByTitolo, uscitaOverride]);
  const saveUscita = async (t, value) => {
    const nuovo = value === giornoDaSoglia(totPrenRealeByTitolo[t.id] || 0) ? null : value;
    const prima = uscitaOverride[t.id] || null;
    setUscitaOverride(prev => ({ ...prev, [t.id]: nuovo }));
    const ok = await sbUpdateTitolo(t.id, { uscita_giorno_override: nuovo }, token);
    if (!ok) { setUscitaOverride(prev => ({ ...prev, [t.id]: prima })); alert("Errore nel salvataggio dell'uscita prevista"); return; }
    onUpdateTitolo && onUpdateTitolo({ id: t.id, uscita_giorno_override: nuovo });
  };

  const cedole = useMemo(() => { if (giroLabelSel.length === 0) return []; return [...new Set(titoli.filter(t => giroLabelSel.includes(t.giro_label)).map(t => t.n_cedola).filter(Boolean))].sort(); }, [titoli, giroLabelSel]);
  const editori = useMemo(() => { const t = giroLabelSel.length > 0 ? titoli.filter(t => giroLabelSel.includes(t.giro_label)) : extraSel.length > 0 ? titoli.filter(t => t.giro_label === "EXTRA" && extraSel.includes(t.n_cedola)) : []; return [...new Set(t.map(t => t.editore_nome).filter(Boolean))].sort(); }, [titoli, giroLabelSel, extraSel]);
  const accounts = useMemo(() => { const t = giroLabelSel.length > 0 ? titoli.filter(t => giroLabelSel.includes(t.giro_label)) : extraSel.length > 0 ? titoli.filter(t => t.giro_label === "EXTRA" && extraSel.includes(t.n_cedola)) : []; return [...new Set(t.map(t => t.account_editore).filter(Boolean))].sort(); }, [titoli, giroLabelSel, extraSel]);
  const normPromo = p => p ? p.trim().toUpperCase() : p;
  const promozioni = useMemo(() => { const t = giroLabelSel.length > 0 ? titoli.filter(t => giroLabelSel.includes(t.giro_label)) : extraSel.length > 0 ? titoli.filter(t => t.giro_label === "EXTRA" && extraSel.includes(t.n_cedola)) : []; return [...new Set(t.map(t => normPromo(t.promozione)).filter(Boolean))].sort(); }, [titoli, giroLabelSel, extraSel]);

  const titoliSel = useMemo(() => {
    if (giroLabelSel.length === 0 && extraSel.length === 0) return [];
    return titoli
      .filter(t => extraSel.length > 0 ? (t.giro_label === "EXTRA" && extraSel.includes(t.n_cedola)) : giroLabelSel.includes(t.giro_label))
      .filter(t => cedolaSel.length === 0 || cedolaSel.includes(t.n_cedola))
      .filter(t => filterEditori.length === 0 || filterEditori.includes(t.editore_nome))
      .filter(t => filterAccount.length === 0 || filterAccount.includes(t.account_editore))
      .filter(t => filterPromozione.length === 0 || filterPromozione.includes(normPromo(t.promozione)))
      .filter(t => { if (!search) return true; const q = search.toLowerCase(); return t.titolo?.toLowerCase().includes(q) || t.ean?.includes(q); })
      .sort(ordinaInCedola);
  }, [titoli, giroLabelSel, extraSel, cedolaSel, filterEditori, filterAccount, filterPromozione, search]);

  const macrogruppiVis = ruolo === "agente" ? MACROGRUPPI.filter(mg => mg.id === "RETE" || mg.id === "GROSSISTI") : MACROGRUPPI;

  const byCanaleCliente = useMemo(() => {
    if (!clienteSel || prenotatoCliente.length === 0) return null;
    const map = {};
    prenotatoCliente.forEach(p => { const c = canali.find(c => c.id === p.canale_id); if (c) map[c.codice] = (map[c.codice] || 0) + p.quantita; });
    return map;
  }, [clienteSel, prenotatoCliente, canali]);

  const canaliTabella = useMemo(() => {
    const CANALI_AGENTE = [...CANALI_RETE, "FASTBOOK", "CENTROLIBRI", "GROSSISTI"];
    let base = ruolo === "agente" ? canali.filter(c => CANALI_AGENTE.includes(c.codice)) : canali.filter(c => c.codice !== "AURORA" && c.codice !== "GDO");
    // Se c'è un cliente selezionato, mostra solo la colonna del suo canale
    if (clienteSel && byCanaleCliente) {
      const codiciCliente = Object.keys(byCanaleCliente);
      if (codiciCliente.length > 0) base = base.filter(c => codiciCliente.includes(c.codice));
    } else if (filterCanale.length > 0) {
      base = base.filter(c => filterCanale.includes(c.codice));
    }
    // Ordina seguendo l'ordine dei MACROGRUPPI (Rete → Catene → Grossisti → Online)
    const ordine = MACROGRUPPI.flatMap(mg => mg.canali);
    base = [...base].sort((a, b) => {
      const ia = ordine.indexOf(a.codice);
      const ib = ordine.indexOf(b.codice);
      return (ia === -1 ? 999 : ia) - (ib === -1 ? 999 : ib);
    });
    return base;
  }, [canali, ruolo, filterCanale, clienteSel, byCanaleCliente]);

  const prenotatoClienteByTitolo = useMemo(() => {
    if (!clienteSel || prenotatoCliente.length === 0) return null;
    const map = {};
    prenotatoCliente.forEach(p => {
      if (!p.titolo_id) return;
      if (!map[p.titolo_id]) map[p.titolo_id] = {};
      const c = canali.find(c => c.id === p.canale_id);
      if (c) map[p.titolo_id][c.codice] = (map[p.titolo_id][c.codice] || 0) + p.quantita;
    });
    return map;
  }, [clienteSel, prenotatoCliente, canali]);

  // Helper: calcola obiettivo per canale di un singolo titolo via spalmatura
  const getObjCanalePerTitolo = useCallback((t, canale_codice) => objPerCanale(t, spalmatura)?.[canale_codice] || 0, [spalmatura]);

  const righe = useMemo(() => titoliSel.map(t => {
    // Calcola obiettivo per canale per questo titolo
    const byCanaleObj = {};
    canali.forEach(c => { byCanaleObj[c.codice] = getObjCanalePerTitolo(t, c.codice); });

    if (clienteSel && prenotatoClienteByTitolo) {
      const byCanale = prenotatoClienteByTitolo[t.id] || {};
      const totPren = Object.values(byCanale).reduce((s, v) => s + v, 0);
      const dirStampatore = ruolo !== "agente" ? (auroraEdit[t.id] || 0) : 0;
      return { titolo: t, totPren, byCanale, byCanaleObj, dirStampatore };
    }
    const pren = prenotato.filter(p => p.titolo_id === t.id);
    const totPrenBase = pren.reduce((s, p) => s + p.quantita, 0);
    const byCanale = {};
    // AURORA da upload va in byCanale normalmente (dentro Grossisti)
    pren.forEach(p => { const c = canali.find(c => c.id === p.canale_id); if (c) byCanale[c.codice] = p.quantita; });
    // Dir.Stamp./Fuori lancio: valore editabile manuale, separato
    const dirStampatore = ruolo !== "agente" ? (auroraEdit[t.id] || 0) : 0;
    if (ruolo === "agente") {
      const totRete = CANALI_RETE.reduce((s, cod) => s + (byCanale[cod] || 0), 0);
      return { titolo: t, totPren: totRete, byCanale, byCanaleObj, dirStampatore: 0 };
    }
    return { titolo: t, totPren: totPrenBase, byCanale, byCanaleObj, dirStampatore };
  }), [titoliSel, prenotato, canali, auroraEdit, ruolo, clienteSel, prenotatoClienteByTitolo, getObjCanalePerTitolo]);

  const [sortCanale, setSortCanale] = useState(null); // { codice, dir: "asc"|"desc" } o null

  const righeFiltrate = useMemo(() => {
    let result = [...righe];
    // Se soloPrenotati è ON e c'è un filtro canale o cliente attivo, mostra solo titoli con prenotato > 0
    if (soloPrenotati && filterCanale.length > 0) {
      result = result.filter(({ byCanale }) => filterCanale.some(cod => (byCanale[cod] || 0) > 0));
    }
    if (soloPrenotati && clienteSel) {
      result = result.filter(({ totPren }) => totPren > 0);
    }
    if (filterUscita !== "tutti") {
      result = result.filter(({ titolo }) => uscitaTitolo(titolo).giorno === filterUscita);
    }
    if (filterLanciato !== "tutti") {
      result = result.filter(({ titolo }) => !!lanciByEan[titolo.ean] === (filterLanciato === "si"));
    }
    if (sortPren) {
      result = [...result].sort((a, b) => sortPren === "asc" ? a.totPren - b.totPren : b.totPren - a.totPren);
    }
    // Sort per colonna canale specifica
    if (sortCanale) {
      result = [...result].sort((a, b) => {
        const va = a.byCanale[sortCanale.codice] || 0;
        const vb = b.byCanale[sortCanale.codice] || 0;
        return sortCanale.dir === "asc" ? va - vb : vb - va;
      });
    }
    return result;
  }, [righe, filterCanale, sortPren, soloPrenotati, clienteSel, sortCanale, filterUscita, uscitaTitolo, filterLanciato, lanciByEan]);

  // titoli visibili per la sezione "Agenti per editore e titolo" (con il loro prenotato)
  const titoliPerAgenti = useMemo(() => righeFiltrate.map(r => ({ ...r.titolo, _tot: CANALI_AGENTI.reduce((s, cod) => s + (r.byCanale[cod] || 0), 0) })), [righeFiltrate]);
  const canaliAgentiIds = useMemo(() => canali.filter(c => CANALI_AGENTI.includes(c.codice)).map(c => c.id), [canali]);
  const totObj = righeFiltrate.reduce((s, r) => s + (r.titolo.obiettivo_assegnato || 0), 0);
  const totPrenotato = righeFiltrate.reduce((s, r) => s + r.totPren, 0);
  const pctTot = totObj > 0 ? Math.round(totPrenotato / totObj * 100) : 0;

  const prenotatoPerCanale = useMemo(() => {
    const map = {};
    righeFiltrate.forEach(({ byCanale }) => { Object.entries(byCanale).forEach(([cod, qta]) => { map[cod] = (map[cod] || 0) + (qta || 0); }); });
    return map;
  }, [righeFiltrate]);

  const totMacro = useMemo(() => { const map = {}; macrogruppiVis.forEach(mg => { map[mg.id] = mg.canali.reduce((s, cod) => s + (prenotatoPerCanale[cod] || 0), 0); }); return map; }, [prenotatoPerCanale, macrogruppiVis]);

  // MOD 4: Calcolo obiettivi per canale nello scarico (Fine Giro)
  const obiPerCanaleFinGiro = useMemo(() => {
    const assegnati = {};
    righeFiltrate.forEach(({ titolo: t }) => {
      Object.entries(objPerCanale(t, spalmatura) || {}).forEach(([cod, n]) => { assegnati[cod] = (assegnati[cod] || 0) + n; });
    });
    const map = {};
    canali.forEach(c => { map[c.codice] = { assegnato: assegnati[c.codice] || 0, raggiunto: prenotatoPerCanale[c.codice] || 0 }; });
    return map;
  }, [righeFiltrate, canali, spalmatura, prenotatoPerCanale]);

  const clientiFiltrati = useMemo(() => { if (!clienteSearch) return clientiList; const q = clienteSearch.toLowerCase(); return clientiList.filter(c => c.nome.toLowerCase().includes(q) || c.cod.includes(q)); }, [clientiList, clienteSearch]);

  const [exportStato, setExportStato] = useState(null);
  const exportExcel = async () => {
    if (exportStato) return;
    setExportStato("Preparo il file…");
    try { await exportExcelInner(); } finally { setExportStato(null); }
  };
  const exportExcelInner = async () => {
    const XLSX = window.XLSX;
    const colCanali = canaliTabella;
    const dirStampHeaders = ruolo !== "agente" ? ["Dir.Stamp./Fuori lancio"] : [];
    const headers = ["LANCIO","N° CEDOLA","EAN","TITOLO","AUTORE","COD.EDITORE","EDITORE","PREZZO","USCITA","OBJ ASS.","PRENOTATO","USCITA PREVISTA","AVANZ %",...colCanali.map(c => getCanaleDisplayName(c)),...dirStampHeaders];
    const rows = righeFiltrate.map(({ titolo: t, totPren, byCanale, dirStampatore }) => {
      const pct = t.obiettivo_assegnato > 0 ? Math.round(totPren / t.obiettivo_assegnato * 100) : 0;
      const base = [(lanciByEan[t.ean] || []).join(", "), t.n_cedola, t.ean, t.titolo, t.autore, t.codice_editore, t.editore_nome, t.prezzo, meseUscita(t), t.obiettivo_assegnato, totPren, uscitaTitolo(t).giorno, `${pct}%`, ...colCanali.map(c => byCanale[c.codice] ?? 0)];
      if (ruolo !== "agente") base.push(dirStampatore || 0);
      return base;
    });
    const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    // Foglio RIEPILOGO con obiettivi per canale
    const riepilogoRows = [["MACROGRUPPO","CANALE","OBJ ASSEGNATO","PRENOTATO","AVANZ %"]];
    macrogruppiVis.forEach(mg => {
      const totMgAss = mg.canali.reduce((s, cod) => s + (obiPerCanaleFinGiro[cod]?.assegnato || 0), 0);
      const totMgRag = mg.canali.reduce((s, cod) => s + (obiPerCanaleFinGiro[cod]?.raggiunto || 0), 0);
      const pctMg = totMgAss > 0 ? Math.round(totMgRag / totMgAss * 100) : 0;
      riepilogoRows.push([mg.label, "TOTALE", totMgAss, totMgRag, `${pctMg}%`]);
      mg.canali.forEach(cod => {
        const c = canali.find(c => c.codice === cod);
        if (c) {
          const { assegnato, raggiunto } = obiPerCanaleFinGiro[cod] || { assegnato: 0, raggiunto: 0 };
          const pctC = assegnato > 0 ? Math.round(raggiunto / assegnato * 100) : 0;
          riepilogoRows.push(["", getCanaleDisplayName(c), assegnato, raggiunto, assegnato > 0 ? `${pctC}%` : "—"]);
        }
      });
      riepilogoRows.push(["", "", "", "", ""]);
    });
    const wsRiepilogo = XLSX.utils.aoa_to_sheet(riepilogoRows);
    wsRiepilogo["!cols"] = [{ wch: 25 }, { wch: 30 }, { wch: 14 }, { wch: 12 }, { wch: 10 }];

    // Foglio DETTAGLIO PRENOTATO: dettaglio per punto vendita (come il file caricato)
    const titoloIds = righeFiltrate.map(({ titolo: t }) => t.id);
    let dettaglioRows = [["LIBRERIA", "COD. CLIENTE", "EAN", "TITOLO", "CANALE", "QUANTITÀ"]];
    if (titoloIds.length > 0) {
      // Il dettaglio può superare le 100.000 righe sui giri aperti (es. Giro 5 2026):
      // Supabase restituisce max 1000 righe per richiesta e un URL con centinaia di id
      // viene rifiutato. Quindi: blocchi da 25 titoli, paginazione a 1000, 6 richieste in parallelo.
      const PAGE = 1000, CHUNK = 25, PARALLEL = 6;
      const chunks = [];
      for (let i = 0; i < titoloIds.length; i += CHUNK) chunks.push(titoloIds.slice(i, i + CHUNK));
      const fetchChunk = async ids => {
        const out = [];
        for (let offset = 0; ; offset += PAGE) {
          const url = `${SUPABASE_URL}/rest/v1/prenotato_clienti?titolo_id=in.(${ids.join(",")})&quantita=gt.0&select=codice_cliente,nome_cliente,titolo_id,canale_id,quantita&order=titolo_id,id&limit=${PAGE}&offset=${offset}`;
          let data = null;
          for (let tent = 0; tent < 3 && !Array.isArray(data); tent++) {
            const res = await fetch(url, { headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}` } });
            data = res.ok ? await res.json() : null;
          }
          if (!Array.isArray(data)) throw new Error("lettura dettaglio prenotato non riuscita");
          out.push(...data);
          if (data.length < PAGE) return out;
        }
      };
      try {
        setExportStato("Scarico dettaglio prenotato…");
        const data = [];
        let fatti = 0;
        const coda = [...chunks];
        await Promise.all(Array.from({ length: Math.min(PARALLEL, coda.length) }, async () => {
          while (coda.length) {
            const ids = coda.shift();
            data.push(...await fetchChunk(ids));
            fatti++;
            setExportStato(`Scarico dettaglio prenotato… ${Math.round(fatti / chunks.length * 100)}%`);
          }
        }));
        const titoloById = {};
        righeFiltrate.forEach(({ titolo: t }) => { titoloById[t.id] = t; });
        const canaleById = {};
        canali.forEach(c => { canaleById[c.id] = getCanaleDisplayName(c); });
        const righe = data
          .map(r => {
            const t = titoloById[r.titolo_id];
            return [r.nome_cliente || "—", r.codice_cliente, t?.ean || "", t?.titolo || "", canaleById[r.canale_id] || "—", r.quantita];
          })
          .sort((a, b) => a[0].localeCompare(b[0], "it", { sensitivity: "base" }));
        const totQta = righe.reduce((s, r) => s + r[5], 0);
        dettaglioRows = dettaglioRows.concat(righe);
        dettaglioRows.push(["", "", "", "", "TOTALE", totQta]);
      } catch (e) {
        console.error("Errore fetch dettaglio prenotato:", e);
        alert("Non sono riuscito a scaricare il dettaglio per punto vendita: il file esce senza il foglio DETTAGLIO PRENOTATO. Riprova tra poco.");
        dettaglioRows.push(["Dettaglio non disponibile: errore di lettura dal database", "", "", "", "", ""]);
      }
    }
    const wsDettaglio = XLSX.utils.aoa_to_sheet(dettaglioRows);
    wsDettaglio["!cols"] = [{ wch: 35 }, { wch: 14 }, { wch: 15 }, { wch: 40 }, { wch: 20 }, { wch: 12 }];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "FINE GIRO");
    XLSX.utils.book_append_sheet(wb, wsRiepilogo, "RIEPILOGO");
    XLSX.utils.book_append_sheet(wb, wsDettaglio, "DETTAGLIO PRENOTATO");
    XLSX.writeFile(wb, `FINE_GIRO_${giroLabelSel.length > 0 ? giroLabelSel.join("-") : extraSel.length > 0 ? extraSel.join("-") : "EXPORT"}.xlsx`);
  };

  if (giroLabelSel.length === 0 && extraSel.length === 0) {
    return (
      <div style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "flex-start", gap: 28, padding: "48px 20px", overflowY: "auto" }}>
        <div style={{ color: T.textMid, fontSize: "14px" }}>Seleziona un giro o una cedola extra</div>
        <div style={{ display: "flex", gap: 48, alignItems: "flex-start", justifyContent: "center", flexWrap: "wrap" }}>

          {/* Colonna GIRI VENDITA */}
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 14, width: 260 }}>
            <div style={{ color: T.text, fontSize: "12px", fontWeight: 700, letterSpacing: "0.5px", textTransform: "uppercase" }}>Giri Vendita</div>
            <SearchableMultiSelect values={filterAnnoFineGiro.map(String)} onChange={v => setFilterAnnoFineGiro(v.map(Number))} options={anniDispFineGiro.map(String)} renderOption={v => v} placeholder="Anno" width={140} />
            <TendinaGiroCedola
              items={giriLabel}
              eanIndex={eanIndexGiri}
              statoMap={statoGiro}
              onToggleChiuso={chiave => onToggleChiusura && onToggleChiusura("giro", chiave)}
              selected={null}
              onSelect={g => setGiroLabelSel([g])}
              placeholder="Seleziona un giro..."
              accentColor={T.accent}
              ruolo={ruolo}
              width={260}
            />
          </div>

          {/* Colonna EXTRAGIRI */}
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 14, width: 260 }}>
            <div style={{ color: T.text, fontSize: "12px", fontWeight: 700, letterSpacing: "0.5px", textTransform: "uppercase" }}>Extragiri</div>
            <SearchableMultiSelect values={filterAnnoExtraFineGiro.map(String)} onChange={v => setFilterAnnoExtraFineGiro(v.map(Number))} options={anniDispExtraFineGiro.map(String)} renderOption={v => v} placeholder="Anno" width={140} />
            <TendinaGiroCedola
              items={cedoleExtraPlain}
              eanIndex={eanIndexExtra}
              statoMap={statoExtra}
              onToggleChiuso={chiave => onToggleChiusura && onToggleChiusura("extra", chiave)}
              selected={null}
              onSelect={c => setExtraSel([c])}
              placeholder="Seleziona una cedola extra..."
              accentColor={T.accent}
              ruolo={ruolo}
              width={260}
            />
          </div>

          {/* Colonna CAMPAGNE */}
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 14, width: 260 }}>
            <div style={{ color: T.text, fontSize: "12px", fontWeight: 700, letterSpacing: "0.5px", textTransform: "uppercase" }}>Campagne</div>
            <SearchableMultiSelect values={filterAnnoExtraFineGiro.map(String)} onChange={v => setFilterAnnoExtraFineGiro(v.map(Number))} options={anniDispExtraFineGiro.map(String)} renderOption={v => v} placeholder="Anno" width={140} />
            <TendinaGiroCedola
              items={cedoleCampagne}
              eanIndex={eanIndexExtra}
              statoMap={statoExtra}
              onToggleChiuso={chiave => onToggleChiusura && onToggleChiusura("extra", chiave)}
              selected={null}
              onSelect={c => setExtraSel([c])}
              placeholder="Seleziona una campagna..."
              accentColor={T.purple}
              ruolo={ruolo}
              width={260}
            />
          </div>

        </div>
      </div>
    );
  }

  const fmtIt = (n) => (n || 0).toLocaleString("it");
  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100%", overflow: "hidden" }}>
      {tipAgenti && (
        <div style={{ position: "fixed", left: Math.min(tipAgenti.x + 14, window.innerWidth - 300), top: Math.min(tipAgenti.y + 14, window.innerHeight - 320), zIndex: 600, pointerEvents: "none",
          background: cv("#0f1530", "#ffffff"), border: `1px solid ${T.borderHi}`, borderRadius: 12, padding: "10px 12px", boxShadow: "0 8px 28px #0007", width: 280 }}>
          <div style={{ color: T.text, fontSize: "12px", fontWeight: 700 }}>{tipAgenti.canale}</div>
          <div style={{ color: T.textMid, fontSize: "11px", marginBottom: 8, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
            {tipAgenti.titolo}{clienteSel ? ` · cliente ${clienteSel}` : ""}
          </div>
          {tipAgenti.errore ? <div style={{ color: T.red, fontSize: "11px" }}>{tipAgenti.errore}</div>
            : !tipAgenti.dati ? <div style={{ color: T.textMid, fontSize: "11px" }}>Caricamento…</div>
            : <>
              {tipAgenti.dati.agenti.length === 0 && <div style={{ color: T.textMid, fontSize: "11px" }}>Nessun agente sui clienti di questa cella.</div>}
              {tipAgenti.dati.agenti.slice(0, 14).map(a => (
                <div key={a.codice} style={{ display: "flex", justifyContent: "space-between", gap: 10, fontSize: "12px", lineHeight: 1.7 }}>
                  <span style={{ color: T.text, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{a.nome || a.codice}</span>
                  <span style={{ color: T.text, fontWeight: 700, fontVariantNumeric: "tabular-nums", whiteSpace: "nowrap" }}>
                    {fmtIt(a.quantita)} <span style={{ color: T.textMid, fontWeight: 400, fontSize: "10px" }}>· {a.clienti} {a.clienti === 1 ? "cliente" : "clienti"}</span>
                  </span>
                </div>
              ))}
              {tipAgenti.dati.agenti.length > 14 && <div style={{ color: T.textMid, fontSize: "11px" }}>… e altri {tipAgenti.dati.agenti.length - 14} agenti</div>}
              {tipAgenti.dati.senza_agente?.quantita > 0 && (
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: "11px", color: T.textMid, borderTop: `1px solid ${T.border}`, marginTop: 6, paddingTop: 6 }}>
                  <span>Clienti senza agente</span><span>{fmtIt(tipAgenti.dati.senza_agente.quantita)}</span>
                </div>
              )}
              {tipAgenti.dati.editore_nuovo && tipAgenti.dati.clienti_dedotti > 0 && (
                <div style={{ fontSize: "10px", color: T.textMid, marginTop: 6 }}>
                  Editore nuovo entrante: per {tipAgenti.dati.clienti_dedotti} {tipAgenti.dati.clienti_dedotti === 1 ? "libreria" : "librerie"} senza terna caricata, l'agente è quello che la segue sugli altri editori (tra gli abilitati). Carica le terne in Aggiorna Terne per averle esatte.
                </div>
              )}
              {tipAgenti.dati.clienti_condivisi > 0 && (
                <div style={{ fontSize: "10px", color: T.textMid, marginTop: 6 }}>
                  {tipAgenti.dati.clienti_condivisi} {tipAgenti.dati.clienti_condivisi === 1 ? "cliente è seguito" : "clienti sono seguiti"} da più agenti: le copie compaiono sotto ciascuno.
                </div>
              )}
            </>}
        </div>
      )}
      {/* Overlay bloccante durante lo scarico/import da RPN: impedisce di perdere di vista
          l'operazione in corso e ricorda di non chiudere/cambiare pagina. */}
      {(rpnSync.status === "loading" || rpnSync.status === "importing") && (
        <div style={{ position: "fixed", inset: 0, background: "#0a0d1acc", backdropFilter: "blur(2px)", zIndex: 999, display: "flex", alignItems: "center", justifyContent: "center" }}>
          <div style={{ background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 8, padding: "32px 40px", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, maxWidth: 380, textAlign: "center", boxShadow: "0 8px 40px #000a" }}>
            <div style={{ width: 34, height: 34, border: `3px solid ${T.border}`, borderTopColor: T.accent, borderRadius: "50%", animation: "gm-spin 0.8s linear infinite" }} />
            <div style={{ color: T.text, fontWeight: "700", fontSize: "14px" }}>Attendi</div>
            <div style={{ color: T.textMid, fontSize: "12px", lineHeight: 1.5 }}>
              {rpnSync.status === "loading" ? "Scarico i dati da RPN" : "Importo i dati in corso"} — non chiudere né cambiare pagina.
              <br />Se il browser mostra un popup per lasciare la pagina, scegli di restare / annulla.
            </div>
          </div>
        </div>
      )}
      {/* Toolbar filtri */}
      <div style={{ padding: "12px 20px", borderBottom: `1px solid ${T.border}`, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
        <SearchableMultiSelect values={filterAnnoFineGiro.map(String)} onChange={v => { setFilterAnnoFineGiro(v.map(Number)); setGiroLabelSel([]); setExtraSel([]); setCedolaSel([]); setFilterEditori([]); setFilterAccount([]); setFilterPromozione([]); setFilterCanale([]); setSearch(""); setClienteSel(null); setSoloPrenotati(false); }} options={anniDispFineGiro.map(String)} renderOption={v => v} placeholder="Anno" width={110} />
        <SearchableMultiSelect values={giroLabelSel} onChange={v => { setGiroLabelSel(v); setExtraSel([]); setCedolaSel([]); setFilterEditori([]); setFilterAccount([]); setFilterPromozione([]); setFilterCanale([]); setSearch(""); setClienteSel(null); setSoloPrenotati(false); }} options={giriLabel} placeholder="— Giro —" width={160} renderOption={g => `Giro ${g}`} />
        {cedoleExtra.length > 0 && (
          <SearchableMultiSelect values={extraSel} onChange={v => { setExtraSel(v); setGiroLabelSel([]); setCedolaSel([]); setFilterEditori([]); setFilterAccount([]); setFilterPromozione([]); setFilterCanale([]); setSearch(""); setClienteSel(null); setSoloPrenotati(false); }} options={cedoleExtra} placeholder="Cedole Extra" width={170} />
        )}
        {giroLabelSel.length > 0 && (
          <SearchableMultiSelect values={cedolaSel} onChange={setCedolaSel} options={cedole} placeholder="Tutte le cedole" width={160} />
        )}
        <SearchableMultiSelect values={filterEditori} onChange={setFilterEditori} options={editori} placeholder="Tutti gli editori" width={190} />
        <SearchableMultiSelect values={filterAccount} onChange={setFilterAccount} options={accounts} placeholder="Tutti gli account" width={160} />
        <SearchableMultiSelect values={filterPromozione} onChange={setFilterPromozione} options={promozioni} renderOption={p => p === "PDE SERVICE" ? "PDE Service" : p === "0" ? "Nessuna" : "PDE Promozione"} placeholder="Tutte le promozioni" width={170} />
        <SearchableMultiSelect values={filterCanale} onChange={setFilterCanale} options={canali.filter(c => c.codice !== "AURORA" && c.codice !== "GDO").map(c => c.codice)} renderOption={cod => { const c = canali.find(x => x.codice === cod); return c?.nome || cod; }} placeholder="Tutti i canali" width={170} />
        <select style={{ ...css.input, width: 150, color: filterUscita === "martedì" ? T.accent : filterUscita === "venerdì" ? T.green : T.text }} value={filterUscita} onChange={e => setFilterUscita(e.target.value)}>
          <option value="tutti">Tutte le uscite</option>
          <option value="martedì">Uscita martedì</option>
          <option value="venerdì">Uscita venerdì</option>
        </select>
        <select style={{ ...css.input, width: 130, color: filterLanciato === "tutti" ? T.text : T.accent }} value={filterLanciato} onChange={e => setFilterLanciato(e.target.value)}>
          <option value="tutti">Lanciati: tutti</option>
          <option value="si">Lanciati: sì</option>
          <option value="no">Lanciati: no</option>
        </select>
        <input style={{ ...css.input, width: 160 }} placeholder="Cerca EAN / titolo..." value={search} onChange={e => setSearch(e.target.value)} />
        {(filterCanale.length > 0 || clienteSel) && (
          <label style={{ display: "flex", alignItems: "center", gap: 5, cursor: "pointer", fontSize: "11px", color: soloPrenotati ? T.accent : T.textMid, userSelect: "none" }}>
            <input type="checkbox" checked={soloPrenotati} onChange={e => setSoloPrenotati(e.target.checked)} style={{ accentColor: T.accent }} />
            Solo prenotati
          </label>
        )}
        {ruolo !== "agente" && (
          <div style={{ position: "relative" }}>
            <button style={{ ...css.btn(clienteSel ? "attivo" : "default"), minWidth: 160, display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8 }} onClick={() => setClienteDropdownOpen(o => !o)}>
              <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: 130 }}>{clienteSel ? clientiList.find(c => c.cod === clienteSel)?.nome || clienteSel : "Tutti i clienti"}</span>
              <span>▾</span>
            </button>
            {clienteDropdownOpen && (
              <div style={{ position: "absolute", top: "100%", left: 0, zIndex: 50, background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 9, minWidth: 260, maxHeight: 300, overflowY: "auto", marginTop: 4, boxShadow: OMBRA_POPUP }}>
                <div style={{ padding: "8px 12px", borderBottom: `1px solid ${T.border}`, position: "sticky", top: 0, background: T.surface }}>
                  <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} placeholder="Cerca cliente..." value={clienteSearch} onChange={e => setClienteSearch(e.target.value)} autoFocus />
                </div>
                <div style={{ padding: "6px 12px", cursor: "pointer", color: !clienteSel ? T.accent : T.textMid, fontSize: "12px", borderBottom: `1px solid ${T.border}22` }}
                  onClick={() => { setClienteSel(null); setClienteDropdownOpen(false); setClienteSearch(""); }}>Tutti i clienti</div>
                {clientiFiltrati.map(c => (
                  <div key={c.cod} style={{ padding: "6px 12px", cursor: "pointer", fontSize: "12px", color: clienteSel === c.cod ? T.accent : T.text, background: clienteSel === c.cod ? T.accent + "18" : "transparent", borderBottom: `1px solid ${T.border}22` }}
                    onClick={() => { setClienteSel(c.cod); setClienteDropdownOpen(false); setClienteSearch(""); }}>
                    <div style={{ fontWeight: "600" }}>{c.nome}</div>
                    <div style={{ fontSize: "10px", color: T.textMid }}>{c.cod}</div>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}
        <div style={{ color: T.textMid, fontSize: "12px" }}>
          Obj: <span style={{ color: T.accent, fontWeight: "700" }}>{totObj.toLocaleString("it")}</span>
          &nbsp;·&nbsp; Pren: <span style={{ color: T.green, fontWeight: "700" }}>{totPrenotato.toLocaleString("it")}</span>
          &nbsp;·&nbsp; <span style={{ color: pctTot >= 80 ? T.green : pctTot >= 50 ? T.accent : T.red, fontWeight: "700" }}>{pctTot}%</span>
        </div>
        <button style={css.btn()} onClick={resetFiltri}>↺ Reset</button>
        {(rpnGiroTarget || rpnCedolaTarget) && (
          <div style={{ marginLeft: "auto", color: T.textMid, fontSize: "11px", whiteSpace: "nowrap" }}>
            {ultimoAggiornamentoRpn ? <>Ultimo agg.: <span style={{ color: T.text, fontWeight: "600" }}>{fmtDataOraIt(ultimoAggiornamentoRpn)}</span></> : "Mai aggiornato da RPN"}
          </div>
        )}
        <button
          style={{ ...css.btn("accent"), marginLeft: (rpnGiroTarget || rpnCedolaTarget) ? undefined : "auto" }}
          onClick={avviaSyncRpn}
          disabled={(!rpnGiroTarget && !rpnCedolaTarget) || rpnSync.status === "loading"}
          title={(!rpnGiroTarget && !rpnCedolaTarget) ? "Seleziona un solo Giro o una sola Cedola Extra per aggiornare da RPN" : undefined}
        >
          {rpnSync.status === "loading" ? "Scarico da RPN..." : "📡 Aggiorna da RPN"}
        </button>
        <button style={{ ...css.btn("accent"), opacity: exportStato ? 0.6 : 1 }} disabled={!!exportStato} onClick={exportExcel}>{exportStato || "↓ Export Excel"}</button>
      </div>

      {/* Errore sync RPN */}
      {rpnSync.error && (
        <div style={{ padding: "10px 20px", borderBottom: `1px solid ${T.border}`, background: T.red + "18", color: T.red, fontSize: "12px" }}>
          {rpnSync.error}
        </div>
      )}
      {rpnSync.info && (
        <div style={{ padding: "10px 20px", borderBottom: `1px solid ${T.border}`, background: T.accent + "18", color: T.text, fontSize: "12px" }}>
          ℹ {rpnSync.info}
        </div>
      )}

      {/* Riepilogo + conferma import da RPN */}
      {(rpnSync.status === "preview" || rpnSync.status === "importing") && rpnSync.preview && (
        <div style={{ padding: "14px 20px", borderBottom: `1px solid ${T.border}`, background: T.surface }}>
          <div style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.1em", marginBottom: 10 }}>
            Anteprima da RPN — {rpnTargetLabel}
          </div>
          <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginBottom: 12 }}>
            {[
              ["Righe lette", rpnSync.preview.righe.length.toLocaleString("it"), T.text],
              ["Totale copie", rpnSync.preview.totaleAggregato.toLocaleString("it"), T.accent],
              ["Trovati in cedola", rpnSync.preview.totaleFound.toLocaleString("it"), T.green],
              ["Copie non trovate", (rpnSync.preview.totaleAggregato - rpnSync.preview.totaleFound).toLocaleString("it"), T.red],
              ["EAN non trovati", new Set(rpnSync.preview.aggregato.filter(r => !r.found).map(r => r.ean)).size, T.red],
            ].map(([label, val, color]) => (
              <div key={label} style={{ background: T.surface2, border: `1px solid ${T.border}`, borderRadius: 9, padding: "8px 14px" }}>
                <div style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", marginBottom: 2 }}>{label}</div>
                <div style={{ color, fontWeight: "700", fontSize: "16px" }}>{val}</div>
              </div>
            ))}
          </div>
          {/* Elenco EAN presenti nel prenotato RPN ma assenti dal Giro/Cedola selezionato
              (sommati su tutti i canali): serve a capire cosa manca prima di confermare. */}
          {(() => {
            const nf = {};
            rpnSync.preview.aggregato.filter(r => !r.found).forEach(r => { nf[r.ean] = (nf[r.ean] || 0) + r.qta; });
            const righeNf = Object.entries(nf).sort((a, b) => b[1] - a[1]);
            if (!righeNf.length) return null;
            return (
              <details style={{ marginBottom: 12, fontSize: "12px" }}>
                <summary style={{ cursor: "pointer", color: T.red }}>Mostra EAN non trovati ({righeNf.length})</summary>
                <div style={{ maxHeight: 220, overflowY: "auto", marginTop: 6, border: `1px solid ${T.border}`, borderRadius: 9 }}>
                  <table style={{ width: "100%", borderCollapse: "collapse" }}>
                    <tbody>
                      {righeNf.map(([ean, qta]) => (
                        <tr key={ean}><td style={css.td}>{ean}</td><td style={{ ...css.td, textAlign: "right" }}>{qta.toLocaleString("it")}</td></tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <button style={{ ...css.btn(), fontSize: "11px", padding: "3px 10px", marginTop: 6 }}
                  onClick={() => navigator.clipboard?.writeText(righeNf.map(([e, q]) => `${e}\t${q}`).join("\n"))}>
                  Copia elenco
                </button>
              </details>
            );
          })()}
          <div style={{ display: "flex", gap: 8 }}>
            <button style={css.btn()} onClick={() => setRpnSync({ status: "idle", error: null, preview: null })} disabled={rpnSync.status === "importing"}>Annulla</button>
            <button style={css.btn("accent")} onClick={confermaImportRpn} disabled={rpnSync.status === "importing"}>
              {rpnSync.status === "importing" ? "Import in corso..." : `Conferma e importa ${rpnSync.preview.totaleFound.toLocaleString("it")} copie`}
            </button>
          </div>
        </div>
      )}

      {rpnSync.status === "done" && (
        <div style={{ padding: "10px 20px", borderBottom: `1px solid ${T.border}`, background: T.green + "18", color: T.green, fontSize: "12px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <span>✅ Prenotato aggiornato da RPN per {rpnTargetLabel}.</span>
          <button style={{ ...css.btn(), fontSize: "11px", padding: "3px 10px" }} onClick={() => setRpnSync({ status: "idle", error: null, preview: null })}>Chiudi</button>
        </div>
      )}

      {/* Riepilogo cliente */}
      {clienteSel && byCanaleCliente && (
        <div style={{ padding: "10px 20px", borderBottom: `1px solid ${T.border}`, background: T.accent + "11" }}>
          <div style={{ color: T.accent, fontWeight: "700", fontSize: "11px", marginBottom: 6 }}>
            CLIENTE: {clientiList.find(c => c.cod === clienteSel)?.nome || clienteSel}
          </div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 16 }}>
            {Object.entries(byCanaleCliente).sort((a,b) => b[1]-a[1]).map(([cod, qta]) => {
              const c = canali.find(c => c.codice === cod);
              return c ? <div key={cod} style={{ fontSize: "12px" }}><span style={{ color: T.textMid }}>{getCanaleDisplayName(c)}: </span><span style={{ color: T.green, fontWeight: "700" }}>{qta.toLocaleString("it")}</span></div> : null;
            })}
            <div style={{ fontSize: "12px", marginLeft: "auto" }}>
              <span style={{ color: T.textMid }}>Totale: </span>
              <span style={{ color: T.accent, fontWeight: "700" }}>{Object.values(byCanaleCliente).reduce((s,v)=>s+v,0).toLocaleString("it")}</span>
            </div>
          </div>
        </div>
      )}

      {/* Macrogruppi — box compatti */}
      <div style={{ padding: "12px 20px", borderBottom: `1px solid ${T.border}`, display: "flex", gap: 12, flexWrap: "wrap" }}>
        {macrogruppiVis.map(mg => {
          const totMgAss = mg.canali.reduce((s, cod) => s + (obiPerCanaleFinGiro[cod]?.assegnato || 0), 0);
          const totMgRag = mg.canali.reduce((s, cod) => s + (obiPerCanaleFinGiro[cod]?.raggiunto || 0), 0);
          const pctMg = totMgAss > 0 ? Math.round(totMgRag / totMgAss * 100) : 0;
          return (
            <div key={mg.id} style={{ background: T.surface, border: `1px solid ${T.border}`, borderRadius: 9, padding: "10px 14px", minWidth: 180 }}>
              <div style={{ color: T.accent, fontWeight: "700", fontSize: "11px", letterSpacing: "0.08em", textTransform: "uppercase", marginBottom: 4 }}>{mg.label}</div>
              <div style={{ display: "flex", gap: 10, alignItems: "center", marginBottom: 8, paddingBottom: 6, borderBottom: `1px solid ${T.border}44` }}>
                <div style={{ fontSize: "10px", color: T.textMid }}>Ass: <span style={{ color: T.text, fontWeight: "600" }}>{totMgAss.toLocaleString("it")}</span></div>
                <div style={{ fontSize: "10px", color: T.textMid }}>Rag: <span style={{ color: T.green, fontWeight: "600" }}>{totMgRag.toLocaleString("it")}</span></div>
                {totMgAss > 0 && <span style={{ color: pctMg >= 80 ? T.green : pctMg >= 50 ? T.accent : T.red, fontSize: "11px", fontWeight: "700" }}>{pctMg}%</span>}
              </div>
              {mg.canali.map(cod => {
                const c = canali.find(c => c.codice === cod); if (!c) return null;
                const { assegnato, raggiunto } = obiPerCanaleFinGiro[cod] || { assegnato: 0, raggiunto: 0 };
                const qta = prenotatoPerCanale[cod] || 0;
                const pctC = assegnato > 0 ? Math.round(raggiunto / assegnato * 100) : 0;
                return (
                  <div key={cod} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", fontSize: "11px", padding: "3px 0", borderTop: `1px solid ${T.border}22` }}>
                    <span style={{ color: T.textMid, flex: 1 }}>{getCanaleDisplayName(c)}</span>
                    <span style={{ color: T.textDim, fontSize: "10px", width: 50, textAlign: "right" }}>{assegnato > 0 ? assegnato.toLocaleString("it") : "—"}</span>
                    <span style={{ color: qta > 0 ? T.green : T.textDim, fontWeight: qta > 0 ? "600" : "400", width: 50, textAlign: "right" }}>{qta > 0 ? qta.toLocaleString("it") : "—"}</span>
                    <span style={{ color: pctC >= 80 ? T.green : pctC >= 50 ? T.accent : T.red, fontWeight: "700", width: 36, textAlign: "right", fontSize: "10px" }}>{assegnato > 0 ? `${pctC}%` : ""}</span>
                  </div>
                );
              })}
            </div>
          );
        })}
      </div>

      {ruolo !== "agente" && <SezioneAgentiTitoli titoli={titoliPerAgenti} token={token} clienteSel={clienteSel} canaliIds={canaliAgentiIds} />}

      {/* Tabella */}
      <div style={{ flex: 1, overflowY: "auto", overflowX: "auto" }}>
        <table style={css.table}>
          <thead>
            <tr>
              <th style={css.th} title="Titolo iscritto a un lancio settimanale (numero lancio / anno)">Lancio</th>
              <th style={css.th}>Cedola</th><th style={css.th}>EAN</th><th style={css.th}>Titolo</th>
              <th style={css.th}>Autore</th><th style={css.th}>Cod.Ed.</th><th style={css.th}>Editore</th>
              <th style={css.th}>€</th><th style={css.th}>Uscita</th><th style={css.th}>Obj</th><th style={{ ...css.th, cursor: "pointer" }} onClick={() => { setSortPren(s => s === "desc" ? "asc" : s === "asc" ? null : "desc"); setSortCanale(null); }}>Pren.{sortPren === "desc" ? " ↓" : sortPren === "asc" ? " ↑" : ""}</th>
              <th style={{ ...css.th, whiteSpace: "normal", lineHeight: 1.2 }} title={`Prenotato totale ≥ ${SOGLIA_USCITA_MARTEDI.toLocaleString("it")} copie → martedì, sotto → venerdì`}>Uscita prevista</th>
              <th style={css.th}>%</th>
              {canaliTabella.map(c => <th key={c.id} style={{ ...css.th, whiteSpace: "normal", maxWidth: 70, lineHeight: 1.2, cursor: "pointer" }} onClick={() => { setSortCanale(prev => prev?.codice === c.codice ? (prev.dir === "desc" ? { codice: c.codice, dir: "asc" } : null) : { codice: c.codice, dir: "desc" }); setSortPren(null); }}>{getCanaleDisplayName(c)}{sortCanale?.codice === c.codice ? (sortCanale.dir === "desc" ? " ↓" : " ↑") : ""}</th>)}
              {ruolo !== "agente" && <th style={{ ...css.th, color: T.accent }}>Dir.Stamp./Fuori lancio ✎</th>}
            </tr>
          </thead>
          <tbody>
            {righeFiltrate.map(({ titolo: t, totPren, byCanale, byCanaleObj, dirStampatore }, i) => {
              const pct = t.obiettivo_assegnato > 0 ? Math.round(totPren / t.obiettivo_assegnato * 100) : 0;
              const isEditingAurora = auroraEditing === t.id;
              return (
                <tr key={t.id} style={{ background: i % 2 === 0 ? "transparent" : T.surface + "66" }}>
                  <td style={{ ...css.td, whiteSpace: "nowrap", fontSize: "11px" }}>
                    {lanciByEan[t.ean]
                      ? <span style={{ color: T.green, fontWeight: "700" }} title="Iscritto al lancio settimanale">✓ L.{lanciByEan[t.ean].join(", ")}</span>
                      : <span style={{ color: T.textDim }}>—</span>}
                  </td>
                  <td style={{ ...css.td, color: T.textMid, fontSize: "10px", whiteSpace: "nowrap" }}>{t.n_cedola}</td>
                  <td style={{ ...css.td, fontFamily: "monospace", fontSize: "11px", color: T.textMid }}>{t.ean}</td>
                  <td style={{ ...css.td, maxWidth: 200 }}><div style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{t.titolo}</div></td>
                  <td style={{ ...css.td, color: T.textMid }}>{t.autore}</td>
                  <td style={{ ...css.td, color: T.textMid, fontSize: "11px" }}>{t.codice_editore}</td>
                  <td style={{ ...css.td, color: T.accent, fontWeight: "600", maxWidth: 110 }} title={t.editore_nome}><div style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{t.editore_nome}</div></td>
                  <td style={{ ...css.td, whiteSpace: "nowrap" }}>€ {t.prezzo?.toFixed(2)}</td>
                  <td style={{ ...css.td, color: T.textMid, fontSize: "11px", whiteSpace: "nowrap" }}>{meseUscita(t) || "—"}</td>
                  <td style={css.td}>{t.obiettivo_assegnato?.toLocaleString("it")}</td>
                  <td style={{ ...css.td, color: T.green, fontWeight: "600" }}>{totPren > 0 ? totPren.toLocaleString("it") : "—"}</td>
                  {(() => {
                    const u = uscitaTitolo(t);
                    const colore = u.giorno === "martedì" ? T.accent : T.green;
                    const avviso = cv("#e8a838", "#b7791f");
                    const nota = u.forzato ? `Scelta manuale: dalla soglia sarebbe ${u.calcolato}` : `Da soglia ${SOGLIA_USCITA_MARTEDI.toLocaleString("it")} copie`;
                    return (
                      <td style={{ ...css.td, whiteSpace: "nowrap" }} title={nota}>
                        {ruolo === "agente" ? (
                          <span style={{ color: colore, fontWeight: "700", fontSize: "11px" }}>{u.giorno === "martedì" ? "Martedì" : "Venerdì"}</span>
                        ) : (
                          <select value={u.giorno} onChange={e => saveUscita(t, e.target.value)}
                            style={{ ...css.input, width: 90, padding: "3px 6px", fontSize: "11px", fontWeight: "700", color: colore, borderColor: u.forzato ? avviso : T.border }}>
                            <option value="martedì">Martedì</option>
                            <option value="venerdì">Venerdì</option>
                          </select>
                        )}
                        {u.forzato && <span style={{ color: avviso, fontSize: "9px", marginLeft: 4 }}>✎</span>}
                      </td>
                    );
                  })()}
                  <td style={css.td}><span style={{ color: pct >= 80 ? T.green : pct >= 50 ? T.accent : T.red, fontWeight: "700" }}>{pct}%</span></td>
                  {canaliTabella.map(c => {
                    const qta = byCanale[c.codice] || 0;
                    const obj = byCanaleObj?.[c.codice] || 0;
                    const conAgenti = qta > 0 && ruolo !== "agente" && CANALI_AGENTI.includes(c.codice);
                    return (
                      <td key={c.id} style={{ ...css.td, whiteSpace: "nowrap", minWidth: 60, cursor: conAgenti ? "help" : undefined }}
                        onMouseEnter={conAgenti ? e => apriTipAgenti(e, t, c) : undefined}
                        onMouseMove={conAgenti ? muoviTipAgenti : undefined}
                        onMouseLeave={conAgenti ? chiudiTipAgenti : undefined}>
                        {qta > 0 || obj > 0 ? (
                          <div>
                            <span style={{ color: qta > 0 ? T.text : T.textDim, fontWeight: "600", fontSize: "12px" }}>{qta > 0 ? qta.toLocaleString("it") : "0"}</span>
                            {obj > 0 && <span style={{ color: T.textDim, fontSize: "10px" }}> / {obj.toLocaleString("it")}</span>}
                          </div>
                        ) : <span style={{ color: T.textDim }}>—</span>}
                      </td>
                    );
                  })}
                  {ruolo !== "agente" && (
                    <td style={css.td}>
                      {isEditingAurora ? (
                        <div style={{ display: "flex", gap: 4 }}>
                          <input type="number" defaultValue={auroraEdit[t.id] || 0} style={{ ...css.input, width: 70, padding: "2px 6px" }} id={`aurora-${t.id}`} autoFocus
                            onKeyDown={e => { if (e.key === "Enter") saveAurora(t.id, e.target.value); if (e.key === "Escape") setAuroraEditing(null); }} />
                          <button style={{ ...css.btn("accent"), padding: "2px 8px", fontSize: "11px" }} onClick={() => saveAurora(t.id, document.getElementById(`aurora-${t.id}`).value)}>✓</button>
                        </div>
                      ) : (
                        <div style={{ display: "flex", alignItems: "center", gap: 6, cursor: "pointer" }} onClick={() => setAuroraEditing(t.id)}>
                          <span style={{ color: auroraEdit[t.id] ? T.text : T.textDim }}>{auroraEdit[t.id]?.toLocaleString("it") || "—"}</span>
                          <span style={{ color: T.accent, fontSize: "11px" }}>✎</span>
                        </div>
                      )}
                    </td>
                  )}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ────────────────────────────────────────────────────────────────
// MODULO AVANZAMENTO TITOLI NOVITÀ
// ────────────────────────────────────────────────────────────────

// Mesi italiani per parsing date dal CSV Tableau ("10 ottobre 2025")
const MESI_IT = { gennaio:0, febbraio:1, marzo:2, aprile:3, maggio:4, giugno:5, luglio:6, agosto:7, settembre:8, ottobre:9, novembre:10, dicembre:11 };

function parseDataIt(str) {
  if (!str) return null;
  const parts = String(str).trim().split(/\s+/);
  if (parts.length !== 3) return null;
  const [giorno, mese, anno] = parts;
  const m = MESI_IT[mese?.toLowerCase()];
  if (m === undefined) return null;
  return new Date(Number(anno), m, Number(giorno));
}

function fmtDate(d) {
  if (!d) return "—";
  if (typeof d === "string") d = new Date(d);
  if (isNaN(d)) return "—";
  return d.toLocaleDateString("it-IT", { day: "2-digit", month: "short", year: "numeric" });
}

function parseValoreLancio(str) {
  if (typeof str === "number") return str;
  if (!str) return 0;
  // Formato italiano: 2.178.600 € oppure 2.178.600,50 €
  // Rimuovi simbolo € e spazi, poi togli tutti i punti (migliaia), converti virgola in punto decimale
  const s = String(str).replace(/[€\s]/g, "").replace(/\./g, "").replace(",", ".");
  return parseFloat(s) || 0;
}

function parsePrezzo(str) {
  if (typeof str === "number") return str;
  if (!str) return 0;
  return parseFloat(String(str).replace(",", ".")) || 0;
}



function ModuloLanciSettimanali({ token, titoli, prenotato, canali, ruolo, userAccount, onNavigateAnticipi }) {
  const [data, setData] = useState([]);
  const [loading, setLoading] = useState(true);
  const [uploading, setUploading] = useState(false);
  const [uploadMode, setUploadMode] = useState(null);
  const [syncingMessaggerie, setSyncingMessaggerie] = useState(false);
  const [toast, setToast] = useState(null);
  const [filterAnno, setFilterAnno] = useState(null);
  const [filterLancio, setFilterLancio] = useState([]);
  const [filterAccount, setFilterAccount] = useState([]);
  const [filterGiorno, setFilterGiorno] = useState("tutti");
  const [search, setSearch] = useState("");
  const [sortKey, setSortKey] = useState(null);
  const [sortDir, setSortDir] = useState("desc");

  const [editCell, setEditCell] = useState(null); // { id, field, value }
  const [anticipiPopup, setAnticipiPopup] = useState(null); // array di righe novita_fuori_lancio notificate da questo upload

  // Lanci attualmente APERTI per l'iscrizione su Messaggerie (ordinati per numero),
  // per il tasto "+ Aggiungi lancio N": prendiamo il primo non ancora presente in
  // lanci_settimanali. Si ricalcola da solo ogni settimana perché il backend
  // rilegge sempre l'elenco reale da Messaggerie — nessun calcolo di date qui.
  const [lanciAperti, setLanciAperti] = useState([]); // [{ numero_lancio, numero_lancio_db, anno_lancio, termine_iscrizione }]
  const [aggiungendoLancio, setAggiungendoLancio] = useState(false);

  useEffect(() => {
    if (!token) return;
    fetch(`${SUPABASE_URL}/functions/v1/giro-lanci-sync?check=1&anno=${new Date().getFullYear()}`, {
      headers: { Authorization: `Bearer ${token}` },
    })
      .then(r => r.json())
      .then(result => { if (Array.isArray(result.launches)) setLanciAperti(result.launches); })
      .catch(() => {});
  }, [token]);

  // Sempre il primo lancio aperto NON ancora presente in lanci_settimanali (o null se
  // sono già tutti caricati): per questo il tasto, quando c'è, è sempre cliccabile.
  const lancioSettimana = useMemo(() => {
    return lanciAperti.find(l => !data.some(r => r.anno_lancio === l.anno_lancio && r.num_lancio === l.numero_lancio_db)) || null;
  }, [lanciAperti, data]);

  const handleAggiungiLancioSettimana = async () => {
    if (!lancioSettimana) return;
    setAggiungendoLancio(true);
    try {
      const syncUrl = `${SUPABASE_URL}/functions/v1/giro-lanci-sync?numero=${lancioSettimana.numero_lancio}&anno=${lancioSettimana.anno_lancio}`;
      const res = await fetch(syncUrl, { headers: { Authorization: `Bearer ${token}` } });
      const result = await res.json();
      if (!res.ok) throw new Error(result.message || result.error || "Errore sconosciuto");
      showToast(`Lancio ${result.numero_lancio}/${result.anno_lancio} creato: ${result.titoli_sincronizzati} titoli`);
      await loadData();
      setFilterAnno(result.anno_lancio);
      setFilterLancio([result.numero_lancio_db]);
    } catch (err) {
      showToast(err.message, "err");
    }
    setAggiungendoLancio(false);
  };

  // Dopo un upload, controlla se qualche EAN caricato sblocca un anticipo lancio "da_gestire" → "notificato"
  const checkAnticipiNotificati = async (eans) => {
    if (!eans || eans.length === 0 || !token) return;
    const trovati = [];
    for (let i = 0; i < eans.length; i += 150) {
      const batch = eans.slice(i, i + 150);
      const list = batch.map(e => `"${e}"`).join(",");
      const res = await sbFetch(`novita_fuori_lancio?select=*&ean=in.(${list})&stato=eq.notificato`, token);
      if (Array.isArray(res)) trovati.push(...res);
    }
    if (trovati.length > 0) setAnticipiPopup(trovati);
  };

  const showToast = (msg, type = "ok") => { setToast({ msg, type }); setTimeout(() => setToast(null), 4000); };

  const loadData = useCallback(async () => {
    if (!token) return;
    setLoading(true);
    const d = await sbFetch("lanci_settimanali?select=*&order=anno_lancio.desc,num_lancio.desc,editore.asc,titolo.asc", token);
    if (Array.isArray(d)) setData(d);
    setLoading(false);
  }, [token]);

  useEffect(() => { loadData(); }, [loadData]);

  // Anni e lanci
  const anniDisponibili = useMemo(() => [...new Set(data.map(r => r.anno_lancio))].sort((a, b) => b - a), [data]);
  const lanciPerAnno = useMemo(() => {
    const anno = filterAnno || anniDisponibili[0];
    if (!anno) return [];
    return [...new Set(data.filter(r => r.anno_lancio === anno).map(r => r.num_lancio))].sort((a, b) => b - a);
  }, [data, filterAnno, anniDisponibili]);

  useEffect(() => { if (!filterAnno && anniDisponibili.length > 0) setFilterAnno(anniDisponibili[0]); }, [anniDisponibili]);
  useEffect(() => { if (lanciPerAnno.length > 0 && filterLancio.length === 0) setFilterLancio([lanciPerAnno[0]]); }, [lanciPerAnno]);

  // Mappa prenotato per EAN (da fine giro) — per canale
  const prenByEanCanale = useMemo(() => {
    const map = {};
    prenotato.forEach(p => {
      const t = titoli.find(t => t.id === p.titolo_id);
      if (!t || !t.ean) return;
      if (!map[t.ean]) map[t.ean] = {};
      const c = canali.find(c => c.id === p.canale_id);
      if (c) map[t.ean][c.codice] = (map[t.ean][c.codice] || 0) + p.quantita;
    });
    return map;
  }, [prenotato, titoli, canali]);

  // Mappa cedole per EAN (un titolo può avere più cedole)
  const cedoleByEan = useMemo(() => {
    const map = {};
    titoli.forEach(t => {
      if (!t.ean || !t.n_cedola) return;
      if (!map[t.ean]) map[t.ean] = new Set();
      map[t.ean].add(t.n_cedola);
    });
    const result = {};
    Object.entries(map).forEach(([ean, s]) => { result[ean] = [...s].sort(); });
    return result;
  }, [titoli]);

  // Uscita prevista decisa in Fine Giro, per EAN: soglia sul prenotato totale, salvo scelta
  // manuale sul titolo. "forzato" = scelta diversa dalla soglia → va comunicata a Gestione Lancio.
  const uscitaFineGiroByEan = useMemo(() => {
    const totByTitolo = {};
    prenotato.forEach(p => { totByTitolo[p.titolo_id] = (totByTitolo[p.titolo_id] || 0) + p.quantita; });
    const acc = {};
    titoli.forEach(t => {
      if (!t.ean) return;
      const a = acc[t.ean] || (acc[t.ean] = { tot: 0, override: null, overrideId: -1 });
      a.tot += totByTitolo[t.id] || 0;
      if (t.uscita_giorno_override && t.id > a.overrideId) { a.override = t.uscita_giorno_override; a.overrideId = t.id; }
    });
    const result = {};
    Object.entries(acc).forEach(([ean, a]) => {
      const calcolato = giornoDaSoglia(a.tot);
      result[ean] = { giorno: a.override || calcolato, calcolato, forzato: !!a.override && a.override !== calcolato };
    });
    return result;
  }, [titoli, prenotato]);

  // Canale Amazon ID
  const amazonCodice = "AMAZON";

  // Mappa EAN → account_editore e editore_nome → account_editore (da titoli)
  const accountMaps = useMemo(() => {
    const byEan = {};
    const byEditore = {};
    titoli.forEach(t => {
      if (t.account_editore) {
        if (t.ean) byEan[t.ean] = t.account_editore;
        if (t.editore_nome) byEditore[t.editore_nome.trim().toLowerCase()] = t.account_editore;
      }
    });
    return { byEan, byEditore };
  }, [titoli]);

  // Lista account presenti nel lancio corrente
  const accountsDisponibili = useMemo(() => {
    const anno = filterAnno || anniDisponibili[0];
    const rows = data.filter(r => r.anno_lancio === anno && (filterLancio.length === 0 || filterLancio.includes(r.num_lancio)));
    return [...new Set(rows.map(r =>
      accountMaps.byEan[r.ean] || accountMaps.byEditore[r.editore?.trim().toLowerCase()] || null
    ).filter(Boolean))].sort();
  }, [data, filterAnno, filterLancio, anniDisponibili, accountMaps]);

  // Auto-selezione account per agente al cambio lancio
  useEffect(() => {
    if (ruolo === "agente" && userAccount && accountsDisponibili.includes(userAccount)) {
      setFilterAccount([userAccount]);
    }
  }, [ruolo, userAccount, accountsDisponibili]);

  // Arricchisci dati lancio con dati fine giro (live DB → fallback manuale)
  const dataArricchita = useMemo(() => {
    const anno = filterAnno || anniDisponibili[0];
    return data
      .filter(r => r.anno_lancio === anno && (filterLancio.length === 0 || filterLancio.includes(r.num_lancio)))
      .map(r => {
        const prenCanali = prenByEanCanale[r.ean] || {};
        const prenFineGiroLive = Object.entries(prenCanali).reduce((s, [cod, q]) => s + q, 0);
        const prenAmazonLive = prenCanali[amazonCodice] || 0;
        // Diretti da Tipografia (ex AURORA): quantità già in Fine Giro ma non ancora sul Portafoglio Ordini Meli,
        // quindi non incluse nel Teorico. Vanno segnalate separatamente quando generano un FG vs Tot.Teorico negativo.
        const prenStampatoreLive = prenCanali["AURORA"] || 0;
        const cedoleLive = cedoleByEan[r.ean] || [];

        // Usa dati live se disponibili, altrimenti fallback manuale
        const haLiveCedole = cedoleLive.length > 0;
        const haLiveFG = prenFineGiroLive > 0;
        const haLiveAmazon = prenAmazonLive > 0;

        const cedole = haLiveCedole ? cedoleLive : (r.cedole_manual ? r.cedole_manual.split(",").map(s => s.trim()).filter(Boolean) : []);
        const prenFineGiro = haLiveFG ? prenFineGiroLive : (r.pren_fine_giro_manual || 0);
        const prenAmazon = haLiveAmazon ? prenAmazonLive : (r.pren_amazon_manual || 0);
        const cedIntegrativa = r.ced_integrativa_manual || 0; // sempre manuale, si somma sottobanco al Totale F.G.

        const prenSenzaAmazon = prenFineGiro - prenAmazon;
        // Teorico = prenotato trasmesso (o iscritto) + amazon
        const teorico = (r.prenotato_trasmesso ?? r.prenotato_iscrizione ?? 0) + prenAmazon;
        // Proposta: la scelta fatta in Fine Giro; per i titoli non in Fine Giro, soglia sul Teorico
        const uscitaFG = uscitaFineGiroByEan[r.ean] || null;
        const giornoCalcolato = uscitaFG ? uscitaFG.giorno : giornoDaSoglia(teorico);
        const giornoUscita = r.giorno_uscita_override || giornoCalcolato;
        const isOverride = !!r.giorno_uscita_override;

        const deltaPortale = teorico - prenFineGiro;
        // Se il negativo è (in tutto o in parte) spiegato da quantità Diretti da Tipografia
        // non ancora transitate sul Portafoglio Ordini Meli, lo segnaliamo.
        const prenStampatore = haLiveFG ? prenStampatoreLive : 0;
        const deltaSpiegatoDaStampatore = deltaPortale < 0 && prenStampatore > 0;

        return {
          ...r,
          cedole,
          pren_fine_giro: prenFineGiro,
          ced_integrativa: cedIntegrativa,
          ced_integrativa_nota: r.ced_integrativa_nota || "",
          pren_amazon: prenAmazon,
          pren_senza_amazon: prenSenzaAmazon,
          pren_stampatore: prenStampatore,
          delta_spiegato_da_stampatore: deltaSpiegatoDaStampatore,
          teorico,
          giorno_calcolato: giornoCalcolato,
          giorno_uscita: giornoUscita,
          is_override: isOverride,
          uscita_fg_forzata: !!uscitaFG?.forzato,
          // già mandata la mail a Gestione Lancio per questa uscita: non si ripropone
          uscita_comunicata: !!uscitaFG?.forzato && r.uscita_comunicata === giornoCalcolato,
          uscita_fg_soglia: uscitaFG?.calcolato || null,
          delta_portale: deltaPortale,
          account_editore: accountMaps.byEan[r.ean] || accountMaps.byEditore[r.editore?.trim().toLowerCase()] || null,
          // Flag per sapere se i dati vengono dal DB o sono manuali/vuoti
          is_live_cedole: haLiveCedole,
          is_live_fg: haLiveFG,
          is_live_amazon: haLiveAmazon,
          is_manual_cedole: !haLiveCedole && !!r.cedole_manual,
          is_manual_fg: !haLiveFG && r.pren_fine_giro_manual > 0,
          is_manual_amazon: !haLiveAmazon && r.pren_amazon_manual > 0,
        };
      });
  }, [data, filterAnno, filterLancio, anniDisponibili, prenByEanCanale, cedoleByEan, accountMaps, uscitaFineGiroByEan]);

  // Popup: titoli iscritti al lancio con uscita forzata in Fine Giro (diversa dalla soglia).
  // Si mostra una volta per sessione per ogni lancio selezionato.
  const [popupUscitaForzata, setPopupUscitaForzata] = useState(null);
  const popupUscitaVisti = useRef(new Set());
  useEffect(() => {
    if (filterLancio.length === 0) return;
    const chiave = `${filterAnno}|${[...filterLancio].sort().join(",")}`;
    if (popupUscitaVisti.current.has(chiave)) return;
    const forzate = dataArricchita.filter(r => r.uscita_fg_forzata && !r.uscita_comunicata);
    if (forzate.length === 0) return;
    popupUscitaVisti.current.add(chiave);
    setPopupUscitaForzata(forzate);
  }, [dataArricchita, filterAnno, filterLancio]);

  // Mail a Gestione Lancio con i titoli a uscita forzata: testo già nel corpo della mail
  // (mailto accetta solo testo semplice, quindi una riga per titolo invece della tabella).
  const creaMailUscitaForzata = (righe) => {
    const nomeGiorno = g => g === "martedì" ? "Martedì" : "Venerdì";
    const lanci = [...new Set(righe.map(r => r.num_lancio / 10))].sort((a, b) => a - b).join(" - ");
    const subject = `Richiesta variazione uscita titoli al lancio ${lanci}`;
    const firma = (() => { try { return localStorage.getItem("anticipiLancio_firma") || ""; } catch { return ""; } })();
    const elenco = righe.map(r => `- ${r.ean} - ${r.titolo || ""}${r.editore ? ` (${r.editore})` : ""}: uscita ${nomeGiorno(r.giorno_calcolato)}`).join("\n");
    const corpo = `Buongiorno,\n\ndi seguito vi elenchiamo i titoli per cui richiediamo uscita diversa da quella prevista dalla soglia:\n\n${elenco}\n\nGrazie.${firma ? `\n\n${firma}` : ""}`;
    window.location.href = `mailto:gestione.lancio@meli.it?cc=${encodeURIComponent("alberto.simola@pde.it,chiara.piazzolla@pde.it")}&subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(corpo)}`;
    setPopupUscitaForzata(null);
    segnaUscitaComunicata(righe);
  };

  // Flag sulle righe del lancio: uscita comunicata a Gestione Lancio (con il giorno comunicato,
  // così se in Fine Giro la scelta cambia ancora il titolo torna a essere segnalato).
  const segnaUscitaComunicata = async (righe) => {
    const ora = new Date().toISOString();
    const perGiorno = {};
    righe.forEach(r => { if (r.id) (perGiorno[r.giorno_calcolato] ||= []).push(r.id); });
    let ok = true;
    for (const [giorno, ids] of Object.entries(perGiorno)) {
      const resp = await fetch(`${SUPABASE_URL}/rest/v1/lanci_settimanali?id=in.(${ids.join(",")})`, {
        method: "PATCH",
        headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
        body: JSON.stringify({ uscita_comunicata: giorno, uscita_comunicata_il: ora }),
      });
      if (!resp.ok) { ok = false; continue; }
      const set = new Set(ids);
      setData(prev => prev.map(r => set.has(r.id) ? { ...r, uscita_comunicata: giorno, uscita_comunicata_il: ora } : r));
    }
    if (!ok) showToast("Mail aperta, ma non sono riuscito a segnare i titoli come comunicati", "err");
  };

  // Filtro e sort
  const dataFiltrata = useMemo(() => {
    let result = [...dataArricchita];
    if (search) {
      const q = search.toLowerCase();
      result = result.filter(r => r.ean?.toLowerCase().includes(q) || r.titolo?.toLowerCase().includes(q) || r.autore?.toLowerCase().includes(q) || r.editore?.toLowerCase().includes(q));
    }
    if (filterAccount.length > 0) {
      result = result.filter(r => filterAccount.includes(r.account_editore));
    }
    if (filterGiorno !== "tutti") {
      result = result.filter(r => r.giorno_uscita === filterGiorno);
    }
    if (sortKey) {
      result = [...result].sort((a, b) => {
        const va = a[sortKey] ?? 0, vb = b[sortKey] ?? 0;
        return sortDir === "asc" ? (typeof va === "string" ? String(va).localeCompare(String(vb)) : va - vb) : (typeof va === "string" ? String(vb).localeCompare(String(va)) : vb - va);
      });
    }
    return result;
  }, [dataArricchita, search, sortKey, sortDir, filterAccount, filterGiorno]);

  // KPI
  const kpi = useMemo(() => {
    const d = dataFiltrata;
    const tot = d.length;
    const copieLanciate = d.reduce((s, r) => s + (r.prenotato_iscrizione || 0), 0);
    const copieTrasmesse = d.reduce((s, r) => s + (r.prenotato_trasmesso ?? 0), 0);
    const valoreLanciate = d.reduce((s, r) => s + (r.prezzo || 0) * (r.prenotato_iscrizione || 0), 0);
    const valoreTrasmesso = d.reduce((s, r) => s + (r.prezzo || 0) * (r.prenotato_trasmesso ?? 0), 0);
    const haTrasmesso = d.some(r => r.prenotato_trasmesso !== null);
    const totFineGiro = d.reduce((s, r) => s + (r.pren_fine_giro || 0) + (r.ced_integrativa || 0), 0); // F.G. + Ced.Int. sommati sottobanco
    const totAmazon = d.reduce((s, r) => s + (r.pren_amazon || 0), 0);
    const totTeorico = d.reduce((s, r) => s + (r.teorico || 0), 0);
    const valoreFineGiro = d.reduce((s, r) => s + (r.prezzo || 0) * (r.pren_fine_giro || 0), 0);
    const valoreAmazon = d.reduce((s, r) => s + (r.prezzo || 0) * (r.pren_amazon || 0), 0);
    const valoreTeorico = d.reduce((s, r) => s + (r.prezzo || 0) * (r.teorico || 0), 0);
    const martedi = d.filter(r => r.giorno_uscita === "martedì").length;
    const venerdi = d.filter(r => r.giorno_uscita === "venerdì").length;
    const pctTrasmesso = copieLanciate > 0 ? Math.round(copieTrasmesse / copieLanciate * 100) : 0;
    // Per editore
    const byEditore = {};
    d.forEach(r => {
      if (!byEditore[r.editore]) byEditore[r.editore] = { titoli: 0, lanciate: 0, trasmesse: 0, fineGiro: 0, amazon: 0, valore: 0 };
      byEditore[r.editore].titoli++;
      byEditore[r.editore].lanciate += r.prenotato_iscrizione || 0;
      byEditore[r.editore].trasmesse += r.prenotato_trasmesso ?? 0;
      byEditore[r.editore].fineGiro += r.pren_fine_giro || 0;
      byEditore[r.editore].amazon += r.pren_amazon || 0;
      byEditore[r.editore].valore += (r.prezzo || 0) * (r.prenotato_iscrizione || 0);
    });
    return { tot, copieLanciate, copieTrasmesse, valoreLanciate, valoreTrasmesso, haTrasmesso, totFineGiro, totAmazon, totTeorico, valoreFineGiro, valoreAmazon, valoreTeorico, martedi, venerdi, pctTrasmesso, byEditore };
  }, [dataFiltrata]);

  const toggleSort = (key) => {
    if (sortKey === key) setSortDir(d => d === "asc" ? "desc" : "asc");
    else { setSortKey(key); setSortDir("desc"); }
  };
  const sortIcon = (key) => sortKey === key ? (sortDir === "asc" ? " ↑" : " ↓") : "";

  // Salva giorno uscita override
  const saveGiornoUscita = async (id, value) => {
    const payload = { giorno_uscita_override: value || null };
    await fetch(`${SUPABASE_URL}/rest/v1/lanci_settimanali?id=eq.${id}`, {
      method: "PATCH",
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
      body: JSON.stringify(payload),
    });
    setData(prev => prev.map(r => r.id === id ? { ...r, giorno_uscita_override: value || null } : r));
  };

  // Salva valore manuale (cedole, fine giro, amazon, cedole integrative) su DB
  const saveManualCell = async (id, field, value) => {
    const dbField = field === "cedole" ? "cedole_manual" : field === "fg" ? "pren_fine_giro_manual" : field === "cedint" ? "ced_integrativa_manual" : "pren_amazon_manual";
    const dbValue = field === "cedole" ? (value || null) : (parseInt(value) || null);
    await fetch(`${SUPABASE_URL}/rest/v1/lanci_settimanali?id=eq.${id}`, {
      method: "PATCH",
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
      body: JSON.stringify({ [dbField]: dbValue }),
    });
    setData(prev => prev.map(r => r.id === id ? { ...r, [dbField]: dbValue } : r));
    setEditCell(null);
  };

  // Salva nota cedole integrative (letta solo al passaggio del mouse)
  const saveCedIntNota = async (id, notaAttuale) => {
    const nota = window.prompt("Nota cedole integrative:", notaAttuale || "");
    if (nota === null) return; // annullato
    await fetch(`${SUPABASE_URL}/rest/v1/lanci_settimanali?id=eq.${id}`, {
      method: "PATCH",
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
      body: JSON.stringify({ ced_integrativa_nota: nota.trim() || null }),
    });
    setData(prev => prev.map(r => r.id === id ? { ...r, ced_integrativa_nota: nota.trim() || null } : r));
  };

  // Upload handler
  const handleUpload = async (e, mode) => {
    const file = e.target.files?.[0];
    if (!file || !mode) return;
    setUploading(true);
    try {
      const XLSX = window.XLSX;
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });
      let headerIdx = 0;
      for (let i = 0; i < Math.min(rows.length, 10); i++) {
        if (rows[i] && rows[i].some(c => String(c).toLowerCase().includes("ean"))) { headerIdx = i; break; }
      }
      const headers = rows[headerIdx].map(h => String(h || "").trim().toLowerCase());
      const dataRows = rows.slice(headerIdx + 1).filter(r => r && r.length > 2);

      const col = {};
      headers.forEach((h, i) => {
        if (h.includes("anno")) col.anno = i;
        else if (h === "n. lancio" || (h.includes("n.") && h.includes("lancio"))) col.num = i;
        else if (h.includes("ean")) col.ean = i;
        else if (h === "cod. editore" || (h.includes("cod") && h.includes("edit"))) col.cod_ed = i;
        else if ((h.includes("descr") && h.includes("edit")) || h === "editore") col.editore = i;
        else if (h === "titolo") col.titolo = i;
        else if (h === "autore") col.autore = i;
        else if (h === "prezzo") col.prezzo = i;
        else if (h.includes("prenotato")) col.prenotato = i;
      });
      if (col.ean === undefined) throw new Error("Colonna EAN non trovata");

      if (mode === "iscrizione") {
        const payload = dataRows.map(r => {
          const ean = String(r[col.ean] || "").replace(/\.0$/, "").trim();
          if (ean.length < 10) return null;
          return {
            anno_lancio: parseInt(r[col.anno]) || new Date().getFullYear(),
            num_lancio: parseInt(r[col.num]) || 0,
            ean,
            codice_editore: String(r[col.cod_ed] || "").trim(),
            editore: String(r[col.editore] || "").trim(),
            titolo: String(r[col.titolo] || "").trim(),
            autore: String(r[col.autore] || "").trim(),
            prezzo: parseFloat(String(r[col.prezzo] || "0").replace(",", ".")) || 0,
            prenotato_iscrizione: parseInt(String(r[col.prenotato] || "0").replace(/\./g, "")) || 0,
            prenotato_trasmesso: parseInt(String(r[col.prenotato] || "0").replace(/\./g, "")) || 0,
          };
        }).filter(Boolean);
        if (payload.length === 0) throw new Error("Nessun EAN valido");

        // Se un titolo (EAN) era già presente in un lancio precedente, lo "spostiamo":
        // viene eliminato dal lancio vecchio e resta solo nell'ultimo lancio caricato.
        const gruppiPerLancio = {};
        payload.forEach(p => {
          const key = `${p.anno_lancio}|${p.num_lancio}`;
          if (!gruppiPerLancio[key]) gruppiPerLancio[key] = { anno: p.anno_lancio, num: p.num_lancio, eans: [] };
          gruppiPerLancio[key].eans.push(p.ean);
        });
        for (const { anno, num, eans } of Object.values(gruppiPerLancio)) {
          for (let i = 0; i < eans.length; i += 200) {
            const eanBatch = eans.slice(i, i + 200);
            const eanList = eanBatch.join(",");
            const delResp = await fetch(
              `${SUPABASE_URL}/rest/v1/lanci_settimanali?ean=in.(${eanList})&not.and=(anno_lancio.eq.${anno},num_lancio.eq.${num})`,
              {
                method: "DELETE",
                headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
              }
            );
            if (!delResp.ok) console.warn("Pulizia lanci precedenti non riuscita:", await delResp.text());
          }

          // Se il file ricaricato per questo stesso lancio non contiene più
          // alcuni EAN presenti in precedenza, quei titoli sono usciti dal
          // lancio: li rimuoviamo (sovrascrittura completa per quel lancio).
          const cleanupResp = await fetch(`${SUPABASE_URL}/rest/v1/rpc/cleanup_lancio_orphans`, {
            method: "POST",
            headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json" },
            body: JSON.stringify({ p_anno: anno, p_num: num, p_eans: eans }),
          });
          if (!cleanupResp.ok) console.warn("Pulizia titoli usciti dal lancio non riuscita:", await cleanupResp.text());
        }

        for (let i = 0; i < payload.length; i += 500) {
          const batch = payload.slice(i, i + 500);
          const r = await fetch(`${SUPABASE_URL}/rest/v1/rpc/upsert_lanci`, {
  method: "POST",
  headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json" },
  body: JSON.stringify({ payload: batch }),
});
if (!r.ok) throw new Error(await r.text());
        }
        showToast(`Lancio: ${payload.length} titoli caricati (lancio ${payload[0]?.num_lancio})`);
        await checkAnticipiNotificati(payload.map(p => p.ean));
      } else {
        let updated = 0;
        for (const r of dataRows) {
          const ean = String(r[col.ean] || "").replace(/\.0$/, "").trim();
          const qta = parseInt(String(r[col.prenotato] || "0").replace(/\./g, "")) || 0;
          const anno = parseInt(r[col.anno]) || filterAnno;
          const num = parseInt(r[col.num]) || filterLancio[0];
          if (ean.length < 10) continue;
          const resp = await fetch(`${SUPABASE_URL}/rest/v1/lanci_settimanali?anno_lancio=eq.${anno}&num_lancio=eq.${num}&ean=eq.${encodeURIComponent(ean)}`, {
            method: "PATCH",
            headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
            body: JSON.stringify({ prenotato_trasmesso: qta, trasmesso_confermato: true }),
          });
          if (resp.ok) updated++;
        }
        showToast(`Trasmesso: ${updated} titoli aggiornati`);
      }
      await loadData();
    } catch (err) {
      showToast(err.message, "err");
    }
    setUploading(false);
    setUploadMode(null);
    e.target.value = "";
  };

  // Sincronizza da Messaggerie: se in tendina c'è già UN lancio specifico
  // selezionato, aggiorna QUELLO (non salta più forzatamente sul lancio della
  // settimana corrente). Con selezione multipla o vuota, il backend calcola da
  // solo il lancio della settimana (comportamento di partenza, invariato).
  const handleAggiornaMessaggerie = async () => {
    setSyncingMessaggerie(true);
    try {
      const numeroSelezionato = filterLancio.length === 1 ? filterLancio[0] / 10 : null;
      const syncUrl = SUPABASE_URL + "/functions/v1/giro-lanci-sync"
        + (numeroSelezionato != null ? `?numero=${numeroSelezionato}&anno=${filterAnno}` : "");
      const res = await fetch(syncUrl, {
        headers: { Authorization: "Bearer " + token },
      });
      const result = await res.json();
      if (!res.ok) throw new Error(result.message || result.error || "Errore sconosciuto");
      showToast("Lancio " + result.numero_lancio + "/" + result.anno_lancio + " aggiornato: " + result.titoli_sincronizzati + " titoli");
      const eansRes = await sbFetch("lanci_settimanali?anno_lancio=eq." + result.anno_lancio + "&num_lancio=eq." + result.numero_lancio_db + "&select=ean", token);
      if (Array.isArray(eansRes)) await checkAnticipiNotificati(eansRes.map(r => r.ean));
      await loadData();
      setFilterAnno(result.anno_lancio);
      setFilterLancio([result.numero_lancio_db]);
    } catch (err) {
      showToast(err.message, "err");
    }
    setSyncingMessaggerie(false);
  };

  // Export Excel
  const exportExcel = () => {
    const XLSX = window.XLSX;
    const headers = ["LANCIO","CEDOLA","EAN","TITOLO","AUTORE","COD.EDITORE","EDITORE","PREZZO","F.G.","CED.INT.","P.O. MELI","AMAZON","TOT.TEORICO","FG VS TOT","DI CUI STAMPATORE","GIORNO USCITA"];
    const rows = dataFiltrata.map(r => [
      r.num_lancio, r.cedole.join(", "), r.ean, r.titolo, r.autore, r.codice_editore, r.editore, r.prezzo,
      r.pren_fine_giro, r.ced_integrativa || "", r.prenotato_trasmesso ?? "", r.pren_amazon, r.teorico, r.delta_portale, r.pren_stampatore || "", r.giorno_uscita
    ]);
    // Riepilogo editori
    const rH = ["EDITORE","TITOLI","LANCIATE","TRASMESSE","FINE GIRO","AMAZON","VALORE"];
    const rR = Object.entries(kpi.byEditore).sort((a, b) => b[1].lanciate - a[1].lanciate).map(([ed, v]) => [
      ed, v.titoli, v.lanciate, v.trasmesse, v.fineGiro, v.amazon, Math.round(v.valore)
    ]);
    const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    const wsR = XLSX.utils.aoa_to_sheet([rH, ...rR]);
    const wb = XLSX.utils.book_new();
    // Excel accetta al massimo 31 caratteri nel nome del foglio: con tanti lanci si scrive "480-420 (7 lanci)"
    const nums = [...filterLancio].sort((a, b) => b - a);
    const nomeLanci = nums.length === 0 ? "tutti" : nums.length <= 5 ? nums.join("-") : `${nums[0]}-${nums[nums.length - 1]} (${nums.length} lanci)`;
    XLSX.utils.book_append_sheet(wb, ws, `Lanci ${nomeLanci}`);
    XLSX.utils.book_append_sheet(wb, wsR, "Riepilogo Editori");
    XLSX.writeFile(wb, `Lancio_${nomeLanci}_${filterAnno}.xlsx`);
  };

  if (loading) return <div style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", color: T.textMid }}>Caricamento lanci...</div>;

  if (data.length === 0) return (
    <div style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 20, padding: 40 }}>
      <div style={{ fontSize: "48px", opacity: 0.3 }}>🚀</div>
      <div style={{ color: T.textMid, fontSize: "14px", textAlign: "center", maxWidth: 400 }}>Nessun lancio caricato.</div>
      {lancioSettimana && (
        <button style={{ ...css.btn("accent"), padding: "10px 24px", fontSize: "13px" }} onClick={handleAggiungiLancioSettimana} disabled={aggiungendoLancio}>
          {aggiungendoLancio ? "Aggiungo..." : `+ Aggiungi lancio ${lancioSettimana.numero_lancio}`}
        </button>
      )}
      <label style={{ ...css.btn(), cursor: "pointer", padding: "10px 24px", fontSize: "13px" }}>
        ↑ Carica primo lancio da file (fallback)
        <input type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }} onChange={(e) => handleUpload(e, "iscrizione")} />
      </label>
    </div>
  );

  const editoriTop = Object.entries(kpi.byEditore).sort((a, b) => b[1].lanciate - a[1].lanciate).slice(0, 8);
  const maxLanciate = editoriTop.length > 0 ? editoriTop[0][1].lanciate : 1;

  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100%", overflow: "hidden" }}>
      {/* TOOLBAR */}
      <div style={{ padding: "14px 20px", borderBottom: `1px solid ${T.border}`, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
        <select style={{ ...css.input, fontSize: "13px", fontWeight: "600", color: T.accent }} value={filterAnno || ""} onChange={e => { setFilterAnno(Number(e.target.value)); setFilterLancio([]); }}>
          {anniDisponibili.map(a => <option key={a} value={a}>{a}</option>)}
        </select>
        <SearchableMultiSelect values={filterLancio.map(String)} onChange={v => setFilterLancio(v.map(Number))} options={lanciPerAnno.map(String)} renderOption={v => `Lancio ${v}`} placeholder="Seleziona lancio" width={170} />
        <input style={{ ...css.input, width: 180 }} placeholder="Cerca EAN / titolo..." value={search} onChange={e => setSearch(e.target.value)} />
        <SearchableMultiSelect values={filterAccount} onChange={setFilterAccount} options={accountsDisponibili} placeholder="Tutti gli account" width={160} />
        {/* Riepilogo giorni */}
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <span style={{ ...css.tag(T.accent), cursor: "pointer", opacity: filterGiorno === "venerdì" ? 0.4 : 1 }} onClick={() => setFilterGiorno(g => g === "martedì" ? "tutti" : "martedì")}>MAR {kpi.martedi}</span>
          <span style={{ ...css.tag(T.green), cursor: "pointer", opacity: filterGiorno === "martedì" ? 0.4 : 1 }} onClick={() => setFilterGiorno(g => g === "venerdì" ? "tutti" : "venerdì")}>VEN {kpi.venerdi}</span>
          {filterGiorno !== "tutti" && (
            <button style={{ ...css.btn(), fontSize: "11px", padding: "2px 8px" }} onClick={() => setFilterGiorno("tutti")}>✕</button>
          )}
        </div>
        <div style={{ marginLeft: "auto", display: "flex", gap: 8 }}>
          {lancioSettimana && (
            <button
              style={css.btn("accent")}
              onClick={handleAggiungiLancioSettimana}
              disabled={aggiungendoLancio}
              title="Crea questo lancio scaricandolo da Messaggerie"
            >
              {aggiungendoLancio ? "Aggiungo..." : `+ Aggiungi lancio ${lancioSettimana.numero_lancio}`}
            </button>
          )}
          <button style={css.btn("accent")} onClick={handleAggiornaMessaggerie} disabled={syncingMessaggerie}>
            {syncingMessaggerie ? "Sincronizzo..." : "🔄 Aggiorna da Messaggerie"}
          </button>
          <label style={{ ...css.btn(), cursor: "pointer", display: "inline-flex", alignItems: "center", gap: 4 }}>
            {uploading && uploadMode === "iscrizione" ? "..." : "Upload manuale (fallback)"}
            <input type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }} onChange={(e) => handleUpload(e, "iscrizione")} disabled={uploading} />
          </label>
          <button style={css.btn()} onClick={exportExcel}>Download Excel</button>
        </div>
      </div>

      {/* KPI */}
      <div style={{ padding: "16px 20px", borderBottom: `1px solid ${T.border}` }}>
        <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginBottom: 16 }}>
          <KpiCard label="Titoli al lancio" value={kpi.tot} color={T.text} />
          <KpiCard label="Copie lanciate" value={kpi.copieLanciate.toLocaleString("it")} color={T.accent} sub={`€ ${kpi.valoreLanciate.toLocaleString("it", { maximumFractionDigits: 0 })}`} />

          <KpiCard label="Fine Giro" value={kpi.totFineGiro.toLocaleString("it")} color={T.purple} sub={`€ ${kpi.valoreFineGiro.toLocaleString("it", { maximumFractionDigits: 0 })}`} />
          <KpiCard label="Amazon" value={kpi.totAmazon.toLocaleString("it")} color={cv("#e8a838", "#b7791f")} sub={`€ ${kpi.valoreAmazon.toLocaleString("it", { maximumFractionDigits: 0 })}`} />
          <KpiCard label="Teorico totale" value={kpi.totTeorico.toLocaleString("it")} color={T.text} sub={`€ ${kpi.valoreTeorico.toLocaleString("it", { maximumFractionDigits: 0 })}`} />
        </div>

        {/* Mini chart editori */}
        <div style={{ color: T.textMid, fontSize: "10px", letterSpacing: "0.1em", textTransform: "uppercase", marginBottom: 10 }}>Top editori</div>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
          {editoriTop.map(([ed, v]) => (
            <div key={ed} style={{ background: T.surface2, border: `1px solid ${T.border}`, borderRadius: 9, padding: "8px 12px", minWidth: 150, flex: "1 1 150px", maxWidth: 220 }}>
              <div style={{ fontSize: "11px", fontWeight: "600", color: T.text, marginBottom: 4, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{ed}</div>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 3 }}>
                <div style={{ flex: 1, height: 4, background: T.borderHi, borderRadius: 2, overflow: "hidden" }}>
                  <div style={{ width: `${Math.round(v.lanciate / maxLanciate * 100)}%`, height: "100%", background: T.accent }} />
                </div>
                <span style={{ fontSize: "11px", fontWeight: "700", color: T.accent, minWidth: 40, textAlign: "right" }}>{v.lanciate.toLocaleString("it")}</span>
              </div>
              {v.amazon > 0 && (
                <div style={{ fontSize: "9px", color: cv("#e8a838", "#b7791f") }}>🅰 {v.amazon.toLocaleString("it")}</div>
              )}
              <div style={{ fontSize: "9px", color: T.textDim, marginTop: 2 }}>{v.titoli} titoli · € {Math.round(v.valore).toLocaleString("it")}</div>
            </div>
          ))}
        </div>
      </div>

      {/* TABELLA */}
      <div style={{ flex: 1, overflowY: "auto", overflowX: "auto" }}>
        <table style={css.table}>
          <thead>
            <tr>
              <th style={css.th}>EAN</th>
              <th style={css.th}>Cod.Ed.</th>
              <th style={{ ...css.th, cursor: "pointer" }} onClick={() => toggleSort("editore")}>Editore{sortIcon("editore")}</th>
              <th style={css.th}>Titolo</th>
              <th style={css.th}>Autore</th>
              <th style={css.th}>€</th>
              <th style={css.th}>Cedole</th>
              <th style={{ ...css.th, cursor: "pointer" }} onClick={() => toggleSort("pren_fine_giro")}>F.G.{sortIcon("pren_fine_giro")}</th>
              <th style={css.th} title="Quantità extra inserita a mano, sommata al totale F.G.">Ced.Int.</th>
              <th style={{ ...css.th, cursor: "pointer" }} onClick={() => toggleSort("prenotato_trasmesso")}>P.O. Meli{sortIcon("prenotato_trasmesso")}</th>
              <th style={{ ...css.th, cursor: "pointer", color: cv("#e8a838", "#b7791f") }} onClick={() => toggleSort("pren_amazon")}>Amazon{sortIcon("pren_amazon")}</th>
              <th style={{ ...css.th, cursor: "pointer" }} onClick={() => toggleSort("teorico")}>Tot. Teorico{sortIcon("teorico")}</th>
              <th style={{ ...css.th, cursor: "pointer" }} onClick={() => toggleSort("delta_portale")} title="Fine Giro vs Tot. Teorico">FG vs Tot.Teorico{sortIcon("delta_portale")}</th>
              <th style={css.th}>Uscita</th>
            </tr>
          </thead>
          <tbody>
            {dataFiltrata.map((r, i) => (
              <tr key={r.id || i} title={r.uscita_comunicata ? `Uscita ${r.giorno_calcolato} già comunicata a Gestione Lancio` : r.uscita_fg_forzata ? `Uscita ${r.giorno_calcolato} scelta in Fine Giro (dalla soglia sarebbe ${r.uscita_fg_soglia}): comunicala a Gestione Lancio` : undefined} style={{
                background: r.prenotato_trasmesso === 0
                  ? T.red + "22"
                  : r.uscita_fg_forzata && !r.uscita_comunicata ? cv("#e8a838", "#b7791f") + "22"
                  : (i % 2 === 0 ? "transparent" : T.surface + "66"),
                ...(r.prenotato_trasmesso === 0 ? { boxShadow: `inset 3px 0 0 ${T.red}` } : r.uscita_fg_forzata && !r.uscita_comunicata ? { boxShadow: `inset 3px 0 0 ${cv("#e8a838", "#b7791f")}` } : {})
              }}>
                <td style={{ ...css.td, fontFamily: "monospace", fontSize: "11px", color: T.textMid }}>{r.ean}</td>
                <td style={{ ...css.td, color: T.textMid, fontSize: "11px" }}>{r.codice_editore}</td>
                <td style={{ ...css.td, color: T.accent, fontWeight: "600", whiteSpace: "nowrap", maxWidth: 140, overflow: "hidden", textOverflow: "ellipsis" }}>{r.editore}</td>
                <td style={{ ...css.td, maxWidth: 200 }}><div style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", fontWeight: "600" }}>{r.titolo}</div></td>
                <td style={{ ...css.td, color: T.textMid, maxWidth: 130, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.autore}</td>
                <td style={{ ...css.td, whiteSpace: "nowrap" }}>€ {(r.prezzo || 0).toFixed(2)}</td>
                <td style={{ ...css.td, fontSize: "10px", color: T.textMid, maxWidth: 120 }}>
                  {r.is_live_cedole ? (
                    r.cedole.map((c, ci) => <span key={ci}>{ci > 0 && <br />}{c}</span>)
                  ) : editCell?.id === r.id && editCell?.field === "cedole" ? (
                    <div style={{ display: "flex", gap: 3, alignItems: "center" }}>
                      <input style={{ ...css.input, width: 90, padding: "2px 5px", fontSize: "10px" }} value={editCell.value} autoFocus
                        onChange={e => setEditCell(p => ({ ...p, value: e.target.value }))}
                        onKeyDown={e => { if (e.key === "Enter") saveManualCell(r.id, "cedole", editCell.value); if (e.key === "Escape") setEditCell(null); }}
                        placeholder="es. 26_1_1A" />
                      <button style={{ ...css.btn("accent"), padding: "1px 5px", fontSize: "10px" }} onClick={() => saveManualCell(r.id, "cedole", editCell.value)}>✓</button>
                    </div>
                  ) : (
                    <div style={{ cursor: "pointer", display: "flex", alignItems: "center", gap: 4 }}
                      onClick={() => setEditCell({ id: r.id, field: "cedole", value: r.cedole_manual || r.cedole.join(", ") || "" })}>
                      {r.cedole.length > 0 ? r.cedole.map((c, ci) => <span key={ci} style={{ color: r.is_manual_cedole ? cv("#e8a838", "#b7791f") : T.textMid }}>{ci > 0 && ", "}{c}</span>) : <span style={{ color: T.textDim }}>—</span>}
                      <span style={{ color: T.accent, fontSize: "10px" }}>✎</span>
                    </div>
                  )}
                </td>
                <td style={{ ...css.td, fontWeight: "600" }}>
                  {r.is_live_fg ? (
                    <span style={{ color: T.purple }}>{r.pren_fine_giro.toLocaleString("it")}</span>
                  ) : editCell?.id === r.id && editCell?.field === "fg" ? (
                    <div style={{ display: "flex", gap: 3, alignItems: "center" }}>
                      <input type="number" style={{ ...css.input, width: 70, padding: "2px 5px", fontSize: "11px" }} value={editCell.value} autoFocus
                        onChange={e => setEditCell(p => ({ ...p, value: e.target.value }))}
                        onKeyDown={e => { if (e.key === "Enter") saveManualCell(r.id, "fg", editCell.value); if (e.key === "Escape") setEditCell(null); }} />
                      <button style={{ ...css.btn("accent"), padding: "1px 5px", fontSize: "10px" }} onClick={() => saveManualCell(r.id, "fg", editCell.value)}>✓</button>
                    </div>
                  ) : (
                    <div style={{ cursor: "pointer", display: "flex", alignItems: "center", gap: 4 }}
                      onClick={() => setEditCell({ id: r.id, field: "fg", value: String(r.pren_fine_giro_manual || r.pren_fine_giro || "") })}>
                      <span style={{ color: r.pren_fine_giro > 0 ? (r.is_manual_fg ? cv("#e8a838", "#b7791f") : T.purple) : T.textDim }}>{r.pren_fine_giro > 0 ? r.pren_fine_giro.toLocaleString("it") : "—"}</span>
                      <span style={{ color: T.accent, fontSize: "10px" }}>✎</span>
                    </div>
                  )}
                </td>
                <td style={{ ...css.td, fontWeight: "600" }}>
                  {editCell?.id === r.id && editCell?.field === "cedint" ? (
                    <div style={{ display: "flex", gap: 3, alignItems: "center" }}>
                      <input type="number" style={{ ...css.input, width: 60, padding: "2px 5px", fontSize: "11px" }} value={editCell.value} autoFocus
                        onChange={e => setEditCell(p => ({ ...p, value: e.target.value }))}
                        onKeyDown={e => { if (e.key === "Enter") saveManualCell(r.id, "cedint", editCell.value); if (e.key === "Escape") setEditCell(null); }} />
                      <button style={{ ...css.btn("accent"), padding: "1px 5px", fontSize: "10px" }} onClick={() => saveManualCell(r.id, "cedint", editCell.value)}>✓</button>
                    </div>
                  ) : (
                    <div style={{ display: "flex", alignItems: "center", gap: 4 }} title={r.ced_integrativa_nota || "Nessuna nota — clic sulla 📝 per aggiungerne una"}>
                      <span style={{ cursor: "pointer", color: r.ced_integrativa > 0 ? cv("#e8a838", "#b7791f") : T.textDim }}
                        onClick={() => setEditCell({ id: r.id, field: "cedint", value: String(r.ced_integrativa_manual || "") })}>
                        {r.ced_integrativa > 0 ? r.ced_integrativa.toLocaleString("it") : "—"}
                      </span>
                      <span style={{ color: T.accent, fontSize: "10px", cursor: "pointer" }} onClick={() => saveCedIntNota(r.id, r.ced_integrativa_nota)}>📝</span>
                    </div>
                  )}
                </td>
                <td style={{ ...css.td, fontWeight: "600", color: r.prenotato_trasmesso === 0 ? T.red : "inherit" }}>
                  {r.prenotato_trasmesso != null ? r.prenotato_trasmesso.toLocaleString("it") : "—"}
                </td>
                <td style={{ ...css.td, fontWeight: "600" }}>
                  {r.is_live_amazon ? (
                    <span style={{ color: cv("#e8a838", "#b7791f") }}>{r.pren_amazon.toLocaleString("it")}</span>
                  ) : editCell?.id === r.id && editCell?.field === "amazon" ? (
                    <div style={{ display: "flex", gap: 3, alignItems: "center" }}>
                      <input type="number" style={{ ...css.input, width: 70, padding: "2px 5px", fontSize: "11px" }} value={editCell.value} autoFocus
                        onChange={e => setEditCell(p => ({ ...p, value: e.target.value }))}
                        onKeyDown={e => { if (e.key === "Enter") saveManualCell(r.id, "amazon", editCell.value); if (e.key === "Escape") setEditCell(null); }} />
                      <button style={{ ...css.btn("accent"), padding: "1px 5px", fontSize: "10px" }} onClick={() => saveManualCell(r.id, "amazon", editCell.value)}>✓</button>
                    </div>
                  ) : (
                    <div style={{ cursor: "pointer", display: "flex", alignItems: "center", gap: 4 }}
                      onClick={() => setEditCell({ id: r.id, field: "amazon", value: String(r.pren_amazon_manual || r.pren_amazon || "") })}>
                      <span style={{ color: r.pren_amazon > 0 ? (r.is_manual_amazon ? cv("#e8a838", "#b7791f") : cv("#e8a838", "#b7791f")) : T.textDim }}>{r.pren_amazon > 0 ? r.pren_amazon.toLocaleString("it") : "—"}</span>
                      <span style={{ color: T.accent, fontSize: "10px" }}>✎</span>
                    </div>
                  )}
                </td>
                <td style={{ ...css.td, fontWeight: "700", color: r.teorico >= 2000 ? T.green : T.text }}>
                  {r.teorico > 0 ? r.teorico.toLocaleString("it") : "—"}
                </td>
                <td style={{ ...css.td, fontWeight: "700", color: r.delta_portale > 0 ? T.green : r.delta_portale < 0 ? T.red : T.textMid, textAlign: "right" }}>
                  {r.prenotato_trasmesso != null || r.pren_fine_giro > 0
                    ? (
                      <>
                        {(r.delta_portale > 0 ? "+" : "") + r.delta_portale.toLocaleString("it")}
                        {r.delta_spiegato_da_stampatore && (
                          <div
                            style={{ fontSize: "9px", fontWeight: 500, color: cv("#e8a838", "#b7791f"), whiteSpace: "nowrap" }}
                            title="Quantità Diretti da Tipografia già in Fine Giro ma non ancora sul Portafoglio Ordini Meli"
                          >
                            di cui {r.pren_stampatore.toLocaleString("it")} da stampatore
                          </div>
                        )}
                      </>
                    )
                    : "—"}
                </td>
                <td style={css.td}>
                  <select
                    value={r.giorno_uscita}
                    onChange={e => saveGiornoUscita(r.id, e.target.value === r.giorno_calcolato ? null : e.target.value)}
                    style={{
                      ...css.input,
                      width: 90,
                      padding: "3px 6px",
                      fontSize: "11px",
                      fontWeight: "700",
                      color: r.giorno_uscita === "martedì" ? T.accent : T.green,
                      borderColor: r.is_override ? cv("#e8a838", "#b7791f") : T.border,
                    }}
                  >
                    <option value="martedì">Martedì</option>
                    <option value="venerdì">Venerdì</option>
                  </select>
                  {r.is_override && <span style={{ color: cv("#e8a838", "#b7791f"), fontSize: "9px", marginLeft: 4 }}>✎</span>}
                  {r.uscita_fg_forzata && !r.uscita_comunicata && <span style={{ color: cv("#e8a838", "#b7791f"), fontSize: "11px", marginLeft: 4, cursor: "pointer" }} onClick={() => setPopupUscitaForzata(dataArricchita.filter(x => x.uscita_fg_forzata && !x.uscita_comunicata))}>⚠</span>}
                  {r.uscita_comunicata && <span style={{ color: T.green, fontSize: "10px", marginLeft: 4 }} title={`Comunicata a Gestione Lancio${r.uscita_comunicata_il ? ` il ${new Date(r.uscita_comunicata_il).toLocaleDateString("it")}` : ""}`}>✉✓</span>}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {dataFiltrata.length === 0 && (
          <div style={{ padding: 40, textAlign: "center", color: T.textDim }}>Nessun titolo per questo lancio.</div>
        )}
      </div>

      {toast && (
        <div style={{ position: "fixed", bottom: 24, left: "50%", transform: "translateX(-50%)", background: toast.type === "err" ? cv("#4a1a2a", "#fdecec") : cv("#1a3a2a", "#e7f6ee"), border: `1px solid ${toast.type === "err" ? T.red : T.green}`, color: toast.type === "err" ? T.red : T.green, borderRadius: 12, padding: "8px 20px", fontSize: "12px", zIndex: 999, boxShadow: OMBRA_POPUP }}>
          {toast.msg}
        </div>
      )}

      {/* POPUP USCITA FORZATA IN FINE GIRO */}
      {popupUscitaForzata && (
        <div style={{ position: "fixed", inset: 0, background: "#000a", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center" }} onClick={() => setPopupUscitaForzata(null)}>
          <div style={{ background: T.surface, border: `1px solid ${cv("#e8a838", "#b7791f")}`, borderRadius: 12, padding: 28, width: 560, maxHeight: "80vh", overflowY: "auto" }} onClick={e => e.stopPropagation()}>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 6 }}>
              <span style={{ fontSize: "22px" }}>⚠</span>
              <span style={{ color: cv("#e8a838", "#b7791f"), fontWeight: "700", fontSize: "14px" }}>COMUNICA A GESTIONE LANCIO</span>
            </div>
            <div style={{ color: T.textMid, fontSize: "12px", marginBottom: 16, lineHeight: 1.5 }}>
              {popupUscitaForzata.length === 1 ? "Questo titolo ha" : `Questi ${popupUscitaForzata.length} titoli hanno`} un'uscita scelta in Fine Giro diversa da quella determinata dalla soglia di {SOGLIA_USCITA_MARTEDI.toLocaleString("it")} copie. Comunica a Gestione Lancio l'uscita corretta.
            </div>
            <div style={{ border: `1px solid ${T.border}`, borderRadius: 9, overflow: "hidden", marginBottom: 20 }}>
              <table style={css.table}>
                <thead>
                  <tr>
                    <th style={css.th}>EAN</th>
                    <th style={css.th}>Titolo</th>
                    <th style={css.th}>Pren. F.G.</th>
                    <th style={css.th}>Da soglia</th>
                    <th style={css.th}>Uscita</th>
                  </tr>
                </thead>
                <tbody>
                  {popupUscitaForzata.map((r, i) => (
                    <tr key={r.id || i} style={{ background: i % 2 === 0 ? "transparent" : T.bg }}>
                      <td style={{ ...css.td, fontFamily: "monospace", fontSize: "11px", color: T.textMid }}>{r.ean}</td>
                      <td style={{ ...css.td, maxWidth: 200 }}><div style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", fontWeight: "600" }}>{r.titolo}</div></td>
                      <td style={css.td}>{(r.pren_fine_giro || 0).toLocaleString("it")}</td>
                      <td style={{ ...css.td, color: T.textMid }}>{r.uscita_fg_soglia}</td>
                      <td style={{ ...css.td, fontWeight: "700", color: r.giorno_calcolato === "martedì" ? T.accent : T.green }}>{r.giorno_calcolato}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div style={{ display: "flex", justifyContent: "flex-end", gap: 8 }}>
              <button style={css.btn()} onClick={() => setPopupUscitaForzata(null)}>Chiudi</button>
              <button style={css.btn("accent")} onClick={() => creaMailUscitaForzata(popupUscitaForzata)}>✉ Crea mail a Gestione Lancio</button>
            </div>
          </div>
        </div>
      )}

      {/* POPUP ANTICIPI LANCIO NOTIFICATI */}
      {anticipiPopup && (
        <div style={{ position: "fixed", inset: 0, background: "#000a", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center" }} onClick={() => setAnticipiPopup(null)}>
          <div style={{ background: T.surface, border: `1px solid ${cv("#e8a838", "#b7791f")}`, borderRadius: 12, padding: 28, width: 520, maxHeight: "80vh", overflowY: "auto" }} onClick={e => e.stopPropagation()}>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 6 }}>
              <span style={{ fontSize: "22px" }}>🔔</span>
              <span style={{ color: cv("#e8a838", "#b7791f"), fontWeight: "700", fontSize: "14px" }}>ANTICIPI LANCIO SBLOCCATI</span>
            </div>
            <div style={{ color: T.textMid, fontSize: "12px", marginBottom: 16 }}>
              {anticipiPopup.length === 1
                ? "1 anticipo lancio è ora collegato a un titolo di questo lancio ed è pronto per essere gestito."
                : `${anticipiPopup.length} anticipi lancio sono ora collegati a titoli di questo lancio e pronti per essere gestiti.`}
            </div>
            <div style={{ border: `1px solid ${T.border}`, borderRadius: 9, overflow: "hidden", marginBottom: 20 }}>
              <table style={css.table}>
                <thead>
                  <tr>
                    <th style={css.th}>Cliente</th>
                    <th style={css.th}>EAN</th>
                    <th style={css.th}>Qtà</th>
                  </tr>
                </thead>
                <tbody>
                  {anticipiPopup.map((r, i) => (
                    <tr key={r.id} style={{ background: i % 2 === 0 ? "transparent" : T.bg }}>
                      <td style={{ ...css.td, fontWeight: "600" }}>{r.codice_cliente}</td>
                      <td style={{ ...css.td, fontFamily: "monospace", fontSize: "11px", color: T.textMid }}>{r.ean}</td>
                      <td style={css.td}>{r.quantita}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div style={{ display: "flex", justifyContent: "flex-end", gap: 8 }}>
              <button style={css.btn()} onClick={() => setAnticipiPopup(null)}>Chiudi</button>
              {onNavigateAnticipi && (
                <button style={{ ...css.btn("accent") }} onClick={() => { setAnticipiPopup(null); onNavigateAnticipi(); }}>Vai ad Anticipi Lancio →</button>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── MODULO VERIFICA LANCI AMAZON ──────────────────────────────────────────
function ModuloVerificaLanciAmazon({ token, titoli, prenotato, canali }) {
  const [data, setData] = useState([]);
  const [verificaData, setVerificaData] = useState([]);
  const [loading, setLoading] = useState(true);
  const [toast, setToast] = useState(null);
  const [filterAnno, setFilterAnno] = useState(null);
  const [filterLancio, setFilterLancio] = useState(null); // singolo lancio, sempre
  const [search, setSearch] = useState("");
  const [editCellVA, setEditCellVA] = useState(null); // { ean, field, value }
  const [showRiepilogoEditori, setShowRiepilogoEditori] = useState(false);

  const showToast = (msg, type = "ok") => { setToast({ msg, type }); setTimeout(() => setToast(null), 4000); };

  const loadData = useCallback(async () => {
    if (!token) return;
    setLoading(true);
    const d = await sbFetch("lanci_settimanali?select=*&order=anno_lancio.desc,num_lancio.desc,editore.asc,titolo.asc", token);
    if (Array.isArray(d)) setData(d);
    setLoading(false);
  }, [token]);
  useEffect(() => { loadData(); }, [loadData]);

  const loadVerifica = useCallback(async () => {
    if (!token) return;
    const d = await sbFetch("verifica_amazon?select=*", token);
    if (Array.isArray(d)) setVerificaData(d);
  }, [token]);
  useEffect(() => { loadVerifica(); }, [loadVerifica]);

  // Anni e lanci disponibili (si aggiornano da soli se i titoli slittano da un lancio all'altro)
  const anniDisponibili = useMemo(() => [...new Set(data.map(r => r.anno_lancio))].sort((a, b) => b - a), [data]);
  const lanciPerAnno = useMemo(() => {
    const anno = filterAnno || anniDisponibili[0];
    if (!anno) return [];
    return [...new Set(data.filter(r => r.anno_lancio === anno).map(r => r.num_lancio))].sort((a, b) => b - a);
  }, [data, filterAnno, anniDisponibili]);

  useEffect(() => { if (!filterAnno && anniDisponibili.length > 0) setFilterAnno(anniDisponibili[0]); }, [anniDisponibili]);
  useEffect(() => { if (lanciPerAnno.length > 0 && (filterLancio == null || !lanciPerAnno.includes(filterLancio))) setFilterLancio(lanciPerAnno[0]); }, [lanciPerAnno]);

  const amazonCodice = "AMAZON";

  // Mappa prenotato per EAN (da fine giro) — per canale, per calcolare Amazon Cedola live
  const prenByEanCanale = useMemo(() => {
    const map = {};
    prenotato.forEach(p => {
      const t = titoli.find(t => t.id === p.titolo_id);
      if (!t || !t.ean) return;
      if (!map[t.ean]) map[t.ean] = {};
      const c = canali.find(c => c.id === p.canale_id);
      if (c) map[t.ean][c.codice] = (map[t.ean][c.codice] || 0) + p.quantita;
    });
    return map;
  }, [prenotato, titoli, canali]);

  // Dati del lancio selezionato, arricchiti con Amazon Cedola/Teorico live
  const dataArricchita = useMemo(() => {
    const anno = filterAnno || anniDisponibili[0];
    return data
      .filter(r => r.anno_lancio === anno && r.num_lancio === filterLancio)
      .map(r => {
        const prenCanali = prenByEanCanale[r.ean] || {};
        const prenAmazonLive = prenCanali[amazonCodice] || 0;
        const haLiveAmazon = prenAmazonLive > 0;
        const prenAmazon = haLiveAmazon ? prenAmazonLive : (r.pren_amazon_manual || 0);
        const teorico = (r.prenotato_trasmesso ?? r.prenotato_iscrizione ?? 0) + prenAmazon;
        return { ...r, pren_amazon: prenAmazon, teorico };
      });
  }, [data, filterAnno, filterLancio, anniDisponibili, prenByEanCanale]);

  const dataFiltrata = useMemo(() => {
    let result = [...dataArricchita];
    if (search) {
      const q = search.toLowerCase();
      result = result.filter(r => r.ean?.toLowerCase().includes(q) || r.titolo?.toLowerCase().includes(q) || r.autore?.toLowerCase().includes(q) || r.editore?.toLowerCase().includes(q));
    }
    return result;
  }, [dataArricchita, search]);

  // ── Verifica Amazon: mappa record per EAN (lancio/anno correnti) + calcolo formule ──
  const verificaByEan = useMemo(() => {
    const anno = filterAnno || anniDisponibili[0];
    const map = {};
    verificaData.forEach(v => {
      if (v.anno_lancio === anno && v.num_lancio === filterLancio) {
        map[v.ean] = v;
      }
    });
    return map;
  }, [verificaData, filterAnno, filterLancio, anniDisponibili]);

  const dataVerifica = useMemo(() => {
    return dataFiltrata.map(r => {
      const v = verificaByEan[r.ean] || {};
      const F = r.pren_amazon || 0;          // AMAZON IN CEDOLA (attuale, da fine giro)
      const E = r.teorico || 0;              // TOTALE teorico
      const G = v.proposta_amaz ?? null;      // Proposta fatta ad Amazon
      const I = v.proposta_pde ?? null;       // Proposta PDE — resta vuota finché non caricata manualmente/da upload dedicato
      const J = v.copie ?? null;              // Copie effettivamente inserite da Amazon
      const K = v.evaso ?? null;
      const L = v.inevaso ?? null;
      const Pr = v.prenotato ?? null;
      const Im = v.impegnato ?? null;
      const U = v.preorder ?? 0;
      const H = (G != null && F) ? (G - F) / F : null;
      const M = (J != null && L != null) ? J - L : (J != null ? J : null); // Netto confermato
      const N = M != null ? M - F : null;
      const O = (M != null && G != null) ? M - G : null;
      const P = (M != null && I != null) ? M - I : null;
      const Q = (N != null && F) ? N / F : null;
      const R = (O != null && G) ? O / G : null;
      const S = (P != null && I) ? P / I : null;
      const V = M != null ? M - U : null;
      const W = (V != null && M) ? U / M : null;
      return { ...r, va: v, vF: F, vE: E, vG: G, vH: H, vI: I, vJ: J, vK: K, vL: L, vPren: Pr, vImp: Im, vM: M, vN: N, vO: O, vP: P, vQ: Q, vR: R, vS: S, vNote: v.note || "", vU: U, vV: V, vW: W, vX: !!v.richiesta_rifornimento, vY: !!v.rottura_stock, haConferma: M != null, vAsin: v.asin || "", vPropostaVendor: v.proposta_vendor ?? "", vFiltroReti: v.filtro_reti || "", vPreordiniVendor: v.preordini_vendor ?? "" };
    });
  }, [dataFiltrata, verificaByEan]);

  const kpiVerifica = useMemo(() => {
    const totProposto = dataVerifica.reduce((s, r) => s + (r.vF || 0), 0);
    const totConfermato = dataVerifica.reduce((s, r) => s + (r.vM || 0), 0);
    const valoreProposto = dataVerifica.reduce((s, r) => s + (r.prezzo || 0) * (r.vF || 0), 0);
    const valoreConfermato = dataVerifica.reduce((s, r) => s + (r.prezzo || 0) * (r.vM || 0), 0);
    const nConfermati = dataVerifica.filter(r => r.haConferma).length;
    const nInAttesa = dataVerifica.length - nConfermati;
    const scostamento = totConfermato - totProposto;
    const valoreScostamento = valoreConfermato - valoreProposto;
    return { totProposto, totConfermato, valoreProposto, valoreConfermato, nConfermati, nInAttesa, scostamento, valoreScostamento };
  }, [dataVerifica]);

  // Riepilogo Verifica Amazon per editore (proposto/confermato/scostamento)
  const riepilogoEditoriVerifica = useMemo(() => {
    const byEd = {};
    dataVerifica.forEach(r => {
      if (!byEd[r.editore]) byEd[r.editore] = { editore: r.editore, titoli: 0, proposto: 0, confermato: 0, confermati: 0, inAttesa: 0, valore: 0, valoreProposto: 0 };
      const e = byEd[r.editore];
      e.titoli++;
      e.proposto += r.vF || 0;
      e.confermato += r.vM || 0;
      e.valore += (r.prezzo || 0) * (r.vM || 0);
      e.valoreProposto += (r.prezzo || 0) * (r.vF || 0);
      if (r.haConferma) e.confermati++; else e.inAttesa++;
    });
    return Object.values(byEd)
      .map(e => ({ ...e, scostamento: e.confermato - e.proposto }))
      .sort((a, b) => b.confermato - a.confermato);
  }, [dataVerifica]);

  // ── Upload mail "Differenza prenotazioni Amazon" (Messaggerie) ──
  const [showMailUpload, setShowMailUpload] = useState(false);
  const [mailPasteText, setMailPasteText] = useState("");
  const [mailParseResult, setMailParseResult] = useState(null);
  const [mailProcessing, setMailProcessing] = useState(false);
  const [mailLancioInfo, setMailLancioInfo] = useState(null);
  const [mailDragOver, setMailDragOver] = useState(false);

  // Estrae righe EAN/Titolo/Prezzo/Proposto/Restituito dal testo della mail Messaggerie
  const parseMessaggerieMail = (text) => {
    const pattern = /(\d{9,14})\s*(?:\r?\n\s*)+([^\r\n\d][^\r\n]*?)\s*(?:\r?\n\s*)+(\d{1,4}[.,]\d{2})\s*€\s*(?:\r?\n\s*)+(-?\d+)\s*(?:\r?\n\s*)+(-?\d+)/g;
    const rows = [];
    let m;
    while ((m = pattern.exec(text)) !== null) {
      rows.push({
        ean: m[1].trim(),
        titolo: m[2].trim(),
        prezzo: parseFloat(m[3].replace(",", ".")),
        proposto: parseInt(m[4], 10),
        restituito: parseInt(m[5], 10),
      });
    }
    return rows;
  };

  // Estrae il numero di lancio (es. "LANCIO NR. 29.0 2026" / "lancio n. 29.0") dal testo mail
  const parseLancioFromMail = (text) => {
    const m = text.match(/lancio\s*(?:nr\.?|n\.)?\s*(\d{1,3})[.,](\d)(?:\D{0,10}(\d{4}))?/i);
    if (!m) return null;
    const numLancio = parseInt(m[1], 10) * 10 + parseInt(m[2], 10);
    const anno = m[3] ? parseInt(m[3], 10) : null;
    return { numLancio, anno };
  };

  const runMailParse = (text) => {
    let rows = parseMessaggerieMail(text);
    if (rows.length === 0) showToast("Nessuna riga riconosciuta nel testo/file caricato", "err");
    setMailLancioInfo(parseLancioFromMail(text));
    setMailParseResult(rows);
  };

  const processMailFile = async (file) => {
    if (!file) return;
    const buf = await file.arrayBuffer();
    let text = "";
    if (/\.msg$/i.test(file.name)) {
      // I file .msg (Outlook, formato OLE) contengono il corpo testo in UTF-16LE
      text = new TextDecoder("utf-16le").decode(buf);
      if (parseMessaggerieMail(text).length === 0) text = new TextDecoder("latin1").decode(buf);
    } else {
      text = new TextDecoder("utf-8").decode(buf);
    }
    runMailParse(text);
  };

  const handleMailFile = async (e) => {
    const file = e.target.files?.[0];
    await processMailFile(file);
    e.target.value = "";
  };

  const handleMailDrop = async (e) => {
    e.preventDefault();
    e.stopPropagation();
    setMailDragOver(false);
    const file = e.dataTransfer.files?.[0];
    await processMailFile(file);
  };

  const mailByEan = useMemo(() => {
    const map = {};
    (mailParseResult || []).forEach(r => { map[r.ean] = r; });
    return map;
  }, [mailParseResult]);

  const mailPreview = useMemo(() => {
    if (!mailParseResult) return null;
    const daMail = mailParseResult.length;
    const autoConfermati = dataVerifica.filter(r => !mailByEan[r.ean]).length;
    return { daMail, autoConfermati };
  }, [mailParseResult, mailByEan, dataVerifica]);

  // Blocco di sicurezza: la mail deve riferirsi esattamente al lancio/anno selezionati in app
  const mailLancioMismatch = useMemo(() => {
    if (!mailParseResult) return null;
    const annoSel = filterAnno || anniDisponibili[0];
    if (!mailLancioInfo) {
      return { tipo: "non_rilevato", msg: "Non sono riuscito a capire a quale lancio si riferisce la mail. Verifica manualmente prima di procedere." };
    }
    if (filterLancio !== mailLancioInfo.numLancio || (mailLancioInfo.anno && annoSel !== mailLancioInfo.anno)) {
      return { tipo: "mismatch", msg: `La mail si riferisce al lancio ${mailLancioInfo.numLancio}${mailLancioInfo.anno ? "/" + mailLancioInfo.anno : ""}, ma qui hai selezionato il lancio ${filterLancio}/${annoSel}. Seleziona il lancio corretto prima di continuare.` };
    }
    return null;
  }, [mailParseResult, mailLancioInfo, filterLancio, filterAnno, anniDisponibili]);

  // ── Upload "Ordini Amazon" (file Dettaglio cliente: aggrega Copie/Prenotato/Impegnato/Evaso per EAN) ──
  const [showOrdiniUpload, setShowOrdiniUpload] = useState(false);
  const [ordiniParseResult, setOrdiniParseResult] = useState(null);
  const [ordiniProcessing, setOrdiniProcessing] = useState(false);
  const [ordiniDragOver, setOrdiniDragOver] = useState(false);

  // Gestisce sia "26,00" (virgola decimale, nuovo formato) sia "1.234" (punto migliaia, vecchio formato)
  const parseNumIt = (s) => {
    if (s == null || s === "") return 0;
    let str = String(s).trim();
    if (str === "") return 0;
    str = str.replace(/\.(?=\d{3}(?:\D|$))/g, "").replace(",", ".");
    const n = parseFloat(str);
    return isNaN(n) ? 0 : Math.round(n);
  };

  // Parser CSV con supporto campi tra virgolette (gestisce "" come escape e delimitatore dentro le virgolette)
  const parseCsvLine = (line, delim) => {
    const out = [];
    let cur = "";
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const c = line[i];
      if (inQuotes) {
        if (c === '"') {
          if (line[i + 1] === '"') { cur += '"'; i++; }
          else inQuotes = false;
        } else cur += c;
      } else {
        if (c === '"') inQuotes = true;
        else if (c === delim) { out.push(cur); cur = ""; }
        else cur += c;
      }
    }
    out.push(cur);
    return out;
  };

  // Estrae e aggrega per EAN le colonne Copie/Prenotato/Impegnato/Evaso.
  // Riconosce sia il nuovo formato MeLi-PortafoglioOrdini-Riepilogo (.csv, delimitatore ";", UTF-8, campi tra virgolette)
  // sia il vecchio formato "Dettaglio cliente" (tab-delimited, UTF-16LE), individuando le colonne dall'header.
  const parseOrdiniAmazon = (text) => {
    const lines = text.replace(/^\uFEFF/, "").split(/\r?\n/).filter(l => l.trim() !== "");
    if (lines.length < 2) return [];
    const delim = lines[0].includes(";") ? ";" : "\t";
    const headers = parseCsvLine(lines[0], delim).map(h => h.trim().toLowerCase());
    const findCol = (...names) => headers.findIndex(h => names.some(n => h.includes(n)));
    const cOrdine = findCol("n. ordine", "n.ordine", "ordine");
    const cEan = findCol("ean");
    const cTitolo = findCol("titolo");
    const cCopie = findCol("copie");
    const cPren = findCol("prenotato");
    const cImp = findCol("impegnato");
    const cEvaso = findCol("evaso");
    if (cEan < 0 || cCopie < 0) return [];
    const agg = {};
    for (let i = 1; i < lines.length; i++) {
      const cols = parseCsvLine(lines[i], delim);
      if (cOrdine >= 0) {
        const ordine = (cols[cOrdine] || "").trim();
        if (!ordine || /^totale/i.test(ordine)) continue; // salta eventuale riga "Totale complessivo"
      }
      const ean = (cols[cEan] || "").trim();
      if (!/^\d{9,14}$/.test(ean)) continue;
      const titolo = cTitolo >= 0 ? (cols[cTitolo] || "").trim() : "";
      if (!agg[ean]) agg[ean] = { ean, titolo, copie: 0, prenotato: 0, impegnato: 0, evaso: 0 };
      agg[ean].copie += parseNumIt(cols[cCopie]);
      if (cPren >= 0) agg[ean].prenotato += parseNumIt(cols[cPren]);
      if (cImp >= 0) agg[ean].impegnato += parseNumIt(cols[cImp]);
      if (cEvaso >= 0) agg[ean].evaso += parseNumIt(cols[cEvaso]);
      if (titolo) agg[ean].titolo = titolo;
    }
    return Object.values(agg);
  };

  const processOrdiniFile = async (file) => {
    if (!file) return;
    const buf = await file.arrayBuffer();
    let text = new TextDecoder("utf-8").decode(buf);
    let rows = parseOrdiniAmazon(text);
    if (rows.length === 0) {
      text = new TextDecoder("utf-16le").decode(buf);
      rows = parseOrdiniAmazon(text);
    }
    if (rows.length === 0) showToast("Nessuna riga riconosciuta nel file caricato", "err");
    setOrdiniParseResult(rows);
  };

  const handleOrdiniFile = async (e) => {
    const file = e.target.files?.[0];
    await processOrdiniFile(file);
    e.target.value = "";
  };

  const handleOrdiniDrop = async (e) => {
    e.preventDefault();
    e.stopPropagation();
    setOrdiniDragOver(false);
    const file = e.dataTransfer.files?.[0];
    await processOrdiniFile(file);
  };

  const ordiniByEan = useMemo(() => {
    const map = {};
    (ordiniParseResult || []).forEach(r => { map[r.ean] = r; });
    return map;
  }, [ordiniParseResult]);

  const ordiniPreview = useMemo(() => {
    if (!ordiniParseResult) return null;
    const matched = dataVerifica.filter(r => ordiniByEan[r.ean]).length;
    return { totRighe: ordiniParseResult.length, matched, nonMatchedNelFile: ordiniParseResult.length - matched };
  }, [ordiniParseResult, ordiniByEan, dataVerifica]);

  const confirmApplyOrdini = async () => {
    if (!ordiniParseResult) return;
    setOrdiniProcessing(true);
    let done = 0;
    for (const r of dataVerifica) {
      const o = ordiniByEan[r.ean];
      if (o) {
        await saveVerificaAmazon(r.anno_lancio, r.num_lancio, r.ean, { copie: o.copie, prenotato: o.prenotato, impegnato: o.impegnato, evaso: o.evaso });
        done++;
      }
    }
    showToast(`Ordini applicati: ${done} titoli del lancio aggiornati (Copie/Prenotato/Impegnato/Evaso)`);
    setOrdiniParseResult(null);
    setShowOrdiniUpload(false);
    setOrdiniProcessing(false);
  };

  // ── Upload "Prima Proposta" (file Excel: Proposta Amazon + Proposta PDE = Amazon Cedola) ──
  const [showProposteUpload, setShowProposteUpload] = useState(false);
  const [proposteDragOver, setProposteDragOver] = useState(false);
  const [proposteParseResult, setProposteParseResult] = useState(null);
  const [proposteProcessing, setProposteProcessing] = useState(false);

  const processProposteFile = async (file) => {
    if (!file) return;
    try {
      const XLSX = window.XLSX;
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });
      let headerIdx = 0;
      for (let i = 0; i < Math.min(rows.length, 10); i++) {
        if (rows[i] && rows[i].some(c => String(c).toLowerCase().includes("ean"))) { headerIdx = i; break; }
      }
      const headers = rows[headerIdx].map(h => String(h || "").trim().toLowerCase());
      const col = {};
      headers.forEach((h, i) => {
        if (h === "ean") col.ean = i;
        else if (h.includes("proposta") && h.includes("amazon")) col.propostaAmaz = i;
        else if (h === "asin") col.asin = i;
        else if (h.includes("proposta") && h.includes("vendor")) col.propostaVendor = i;
        else if (h.includes("filtro")) col.filtroReti = i;
        else if (h.includes("preordini") || h.includes("preordine")) col.preordini = i;
      });
      if (col.ean === undefined) throw new Error("Colonna EAN non trovata nel file");
      if (col.propostaAmaz === undefined) throw new Error("Colonna 'Proposta Amazon' non trovata nel file");
      const dataRows = rows.slice(headerIdx + 1).filter(r => r && r[col.ean]);
      const parsed = dataRows.map(r => {
        const ean = String(r[col.ean]).trim();
        const val = r[col.propostaAmaz];
        const propostaAmaz = val === "" || val == null ? null : parseInt(val, 10);
        const numOrNull = v => (v === "" || v == null ? null : (isNaN(parseInt(v, 10)) ? null : parseInt(v, 10)));
        return {
          ean,
          propostaAmaz: isNaN(propostaAmaz) ? null : propostaAmaz,
          asin: col.asin !== undefined ? String(r[col.asin] ?? "").trim() || null : null,
          propostaVendor: col.propostaVendor !== undefined ? numOrNull(r[col.propostaVendor]) : null,
          filtroReti: col.filtroReti !== undefined ? String(r[col.filtroReti] ?? "").trim() || null : null,
          preordini: col.preordini !== undefined ? numOrNull(r[col.preordini]) : null,
        };
      }).filter(r => /^\d{9,14}$/.test(r.ean));
      setProposteParseResult(parsed);
    } catch (err) {
      showToast("Errore lettura file: " + err.message, "err");
    }
  };

  const handleProposteFile = async (e) => {
    const file = e.target.files?.[0];
    await processProposteFile(file);
    e.target.value = "";
  };

  const handleProposteDrop = async (e) => {
    e.preventDefault();
    e.stopPropagation();
    setProposteDragOver(false);
    const file = e.dataTransfer.files?.[0];
    await processProposteFile(file);
  };

  const proposteByEan = useMemo(() => {
    const map = {};
    (proposteParseResult || []).forEach(r => { map[r.ean] = r; });
    return map;
  }, [proposteParseResult]);

  const proposteApplyPreview = useMemo(() => {
    if (!proposteParseResult) return null;
    const matched = dataVerifica.filter(r => proposteByEan[r.ean]);
    const conQuantita = matched.filter(r => proposteByEan[r.ean].propostaAmaz != null && proposteByEan[r.ean].propostaAmaz > 0);
    return { matched: matched.length, conQuantita: conQuantita.length };
  }, [proposteParseResult, proposteByEan, dataVerifica]);

  const confirmApplyProposte = async () => {
    if (!proposteParseResult) return;
    setProposteProcessing(true);
    let done = 0;
    for (const r of dataVerifica) {
      const p = proposteByEan[r.ean];
      if (!p) continue;
      const payload = { proposta_pde: r.vF }; // Proposta PDE = sempre Amazon Cedola
      if (p.propostaAmaz != null && p.propostaAmaz > 0) payload.proposta_amaz = p.propostaAmaz; // Proposta Amaz = solo se c'è quantità
      if (p.asin != null) payload.asin = p.asin;
      if (p.propostaVendor != null) payload.proposta_vendor = p.propostaVendor;
      if (p.filtroReti != null) payload.filtro_reti = p.filtroReti;
      if (p.preordini != null) payload.preordini_vendor = p.preordini;
      await saveVerificaAmazon(r.anno_lancio, r.num_lancio, r.ean, payload);
      done++;
    }
    showToast(`Prima proposta applicata: ${done} titoli aggiornati`);
    setProposteParseResult(null);
    setShowProposteUpload(false);
    setProposteProcessing(false);
  };

  // ── Upload "Preorder" (file .txt tab-delimited: colonna ordini_aperti = preorder) ──
  const [showPreorderUpload, setShowPreorderUpload] = useState(false);
  const [preorderParseResult, setPreorderParseResult] = useState(null);
  const [preorderProcessing, setPreorderProcessing] = useState(false);
  const [preorderDragOver, setPreorderDragOver] = useState(false);

  const parsePreorderFile = (text) => {
    const lines = text.replace(/^\uFEFF/, "").split(/\r?\n/).filter(l => l.trim() !== "");
    if (lines.length < 2) return [];
    const headers = lines[0].split("\t").map(h => h.trim().toLowerCase());
    const idxEan = headers.indexOf("ean");
    const idxPreorder = headers.indexOf("storico_ordini");
    if (idxEan === -1 || idxPreorder === -1) return [];
    const out = [];
    for (let i = 1; i < lines.length; i++) {
      const cols = lines[i].split("\t");
      const ean = (cols[idxEan] || "").trim();
      if (!/^\d{9,14}$/.test(ean)) continue;
      const val = parseInt(cols[idxPreorder], 10);
      out.push({ ean, preorder: isNaN(val) ? 0 : val });
    }
    return out;
  };

  const processPreorderFile = async (file) => {
    if (!file) return;
    const buf = await file.arrayBuffer();
    let text = new TextDecoder("utf-8").decode(buf);
    let rows = parsePreorderFile(text);
    if (rows.length === 0) {
      text = new TextDecoder("utf-16le").decode(buf);
      rows = parsePreorderFile(text);
    }
    if (rows.length === 0) showToast("Nessuna riga riconosciuta nel file caricato (colonne 'ean' e 'storico_ordini' attese)", "err");
    setPreorderParseResult(rows);
  };

  const handlePreorderFile = async (e) => {
    const file = e.target.files?.[0];
    await processPreorderFile(file);
    e.target.value = "";
  };

  const handlePreorderDrop = async (e) => {
    e.preventDefault();
    e.stopPropagation();
    setPreorderDragOver(false);
    const file = e.dataTransfer.files?.[0];
    await processPreorderFile(file);
  };

  const preorderByEan = useMemo(() => {
    const map = {};
    (preorderParseResult || []).forEach(r => { map[r.ean] = r; });
    return map;
  }, [preorderParseResult]);

  const preorderApplyPreview = useMemo(() => {
    if (!preorderParseResult) return null;
    const matched = dataVerifica.filter(r => preorderByEan[r.ean]);
    const conQuantita = matched.filter(r => preorderByEan[r.ean].preorder > 0);
    return { matched: matched.length, conQuantita: conQuantita.length };
  }, [preorderParseResult, preorderByEan, dataVerifica]);

  const confirmApplyPreorder = async () => {
    if (!preorderParseResult) return;
    setPreorderProcessing(true);
    let done = 0;
    for (const r of dataVerifica) {
      const p = preorderByEan[r.ean];
      if (p && p.preorder > 0) {
        await saveVerificaAmazon(r.anno_lancio, r.num_lancio, r.ean, { preorder: p.preorder });
        done++;
      }
    }
    showToast(`Preorder applicati: ${done} titoli aggiornati`);
    setPreorderParseResult(null);
    setShowPreorderUpload(false);
    setPreorderProcessing(false);
  };

  // Upsert su tabella verifica_amazon (chiave: anno_lancio + num_lancio + ean)
  const saveVerificaAmazon = async (annoLancio, numLancio, ean, fields) => {
    const body = { anno_lancio: annoLancio, num_lancio: numLancio, ean, ...fields };
    try {
      const resp = await fetch(`${SUPABASE_URL}/rest/v1/verifica_amazon?on_conflict=anno_lancio,num_lancio,ean`, {
        method: "POST",
        headers: {
          "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json",
          "Prefer": "resolution=merge-duplicates,return=representation",
        },
        body: JSON.stringify(body),
      });
      if (!resp.ok) throw new Error(await resp.text());
      const saved = (await resp.json())[0];
      setVerificaData(prev => {
        const idx = prev.findIndex(x => x.anno_lancio === annoLancio && x.num_lancio === numLancio && x.ean === ean);
        if (idx >= 0) { const copy = [...prev]; copy[idx] = saved; return copy; }
        return [...prev, saved];
      });
    } catch (err) {
      showToast("Errore salvataggio Verifica Amazon: " + err.message, "err");
    }
    setEditCellVA(null);
  };

  const confirmApplyMail = async () => {
    if (!mailParseResult || mailLancioMismatch) return;
    setMailProcessing(true);
    let doneMail = 0, doneAuto = 0;
    for (const r of dataVerifica) {
      const mailRow = mailByEan[r.ean];
      if (mailRow) {
        // Sovrascrittura: solo Copie prende "restituito Amazon" dalla mail, zero compreso (0 = Amazon non ha prenotato). Proposta Amaz non viene toccata.
        await saveVerificaAmazon(r.anno_lancio, r.num_lancio, r.ean, { copie: mailRow.restituito });
        doneMail++;
      } else {
        // Nessuna differenza segnalata da Messaggerie: Amazon ha confermato la proposta iniziale di PDE (Amazon Cedola). Proposta Amaz non viene toccata (verrà popolata da un upload dedicato).
        await saveVerificaAmazon(r.anno_lancio, r.num_lancio, r.ean, { copie: r.vF });
        doneAuto++;
      }
    }
    showToast(`Mail applicata: ${doneMail} titoli da mail, ${doneAuto} confermati sulla proposta iniziale PDE`);
    setMailParseResult(null);
    setMailLancioInfo(null);
    setMailPasteText("");
    setShowMailUpload(false);
    setMailProcessing(false);
  };

  // ── Esporta Controproposta: stessa struttura E formattazione del file "prima proposta" ──
  const exportControproposta = () => {
    const XS = window.XLSXStyle;
    const cHeaders = ["ASIN", "EAN", "Proposta Vendor", "Editore", "Filtro Reti", "Proposta Amazon", "Preordini", "Controproposta Vendor", "Note"];
    const cRows = dataArricchita.map(r => {
      const v = verificaByEan[r.ean] || {};
      return [
        v.asin || "",
        r.ean,
        v.proposta_vendor ?? "",
        r.editore,
        v.filtro_reti || "",
        v.proposta_amaz ?? "",
        v.preordini_vendor ?? "",
        v.proposta_pde ?? "",
        v.note || "",
      ];
    });

    const FONT = { name: "Aptos Narrow", sz: 11 };
    const THIN = { style: "thin", color: { rgb: "FF000000" } };
    const BORDER_ALL = { top: THIN, bottom: THIN, left: THIN, right: THIN };
    const headerStyle = {
      font: { ...FONT, bold: true, color: { rgb: "FFFFFFFF" } },
      fill: { patternType: "solid", fgColor: { rgb: "FF000000" } },
      alignment: { horizontal: "center", vertical: "center" },
      border: BORDER_ALL,
    };
    const cellStyle = { font: FONT, border: BORDER_ALL };
    const cellStyleNum = { ...cellStyle, numFmt: "0" };

    const aoa = [cHeaders, ...cRows];
    const ws = XS.utils.aoa_to_sheet(aoa);
    cHeaders.forEach((_, c) => {
      const addr = XS.utils.encode_cell({ r: 0, c });
      if (ws[addr]) ws[addr].s = headerStyle;
    });
    cRows.forEach((row, rIdx) => {
      row.forEach((_, c) => {
        const addr = XS.utils.encode_cell({ r: rIdx + 1, c });
        if (ws[addr]) ws[addr].s = (c === 0 || c === 1) ? cellStyleNum : cellStyle; // ASIN, EAN senza notazione scientifica
      });
    });
    ws["!cols"] = [
      { wch: 13 }, { wch: 14.5 }, { wch: 15 }, { wch: 22 }, { wch: 10 }, { wch: 16 }, { wch: 10 }, { wch: 21 }, { wch: 30 },
    ];

    const wbC = XS.utils.book_new();
    XS.utils.book_append_sheet(wbC, ws, "Controproposta");
    XS.writeFile(wbC, `Controproposta_Lancio${filterLancio}_${filterAnno}.xlsx`);
  };

  const exportExcel = () => {
    const XLSX = window.XLSX;
    const vHeaders = [
      "EAN", "Titolo", "Autore", "Editore", "Prezzo", "Totale", "Amazon cedola",
      "Proposta Amaz", "Taglio %", "Proposta PDE", "Copie", "Prenotato", "Impegnato", "Evaso", "Inevaso", "Netto",
      "Diff FG", "Diff Amz", "Diff PDE", "% Diff FG", "% Diff Amz", "% Diff PDE",
      "Note", "Preorder", "Residuo", "% Preorder/Netto", "Rifornim.", "Rottura stock"
    ];
    const vRows = dataVerifica.map(r => [
      r.ean, r.titolo, r.autore, r.editore, r.prezzo, r.vE, r.vF,
      r.vG ?? "", r.vH ?? "", r.vI ?? "", r.vJ ?? "", r.vPren ?? "", r.vImp ?? "", r.vK ?? "", r.vL ?? "", r.vM ?? "",
      r.vN ?? "", r.vO ?? "", r.vP ?? "", r.vQ ?? "", r.vR ?? "", r.vS ?? "",
      r.vNote, r.vU, r.vV ?? "", r.vW ?? "", r.vX ? "SI" : "", r.vY ? "SI" : ""
    ]);
    const wsV = XLSX.utils.aoa_to_sheet([vHeaders, ...vRows]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, wsV, "Verifica Amazon");
    XLSX.writeFile(wb, `VerificaAmazon_${filterLancio}_${filterAnno}.xlsx`);
  };

  if (loading) return <div style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", color: T.textMid }}>Caricamento...</div>;

  if (data.length === 0) return (
    <div style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 20, padding: 40 }}>
      <div style={{ fontSize: "48px", opacity: 0.3 }}>📦</div>
      <div style={{ color: T.textMid, fontSize: "14px", textAlign: "center", maxWidth: 400 }}>Nessun lancio caricato. Carica prima un lancio nella sezione Lanci Settimanali.</div>
    </div>
  );

  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100%", overflow: "hidden" }}>
      {/* TOOLBAR */}
      <div style={{ padding: "14px 20px", borderBottom: `1px solid ${T.border}`, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
        <select style={{ ...css.input, fontSize: "13px", fontWeight: "600", color: T.accent }} value={filterAnno || ""} onChange={e => { setFilterAnno(Number(e.target.value)); setFilterLancio(null); }}>
          {anniDisponibili.map(a => <option key={a} value={a}>{a}</option>)}
        </select>
        <select style={{ ...css.input, fontSize: "13px", fontWeight: "600", color: T.accent }} value={filterLancio || ""} onChange={e => setFilterLancio(Number(e.target.value))}>
          {lanciPerAnno.map(n => <option key={n} value={n}>Lancio {n}</option>)}
        </select>
        <input style={{ ...css.input, width: 180 }} placeholder="Cerca EAN / titolo..." value={search} onChange={e => setSearch(e.target.value)} />
        <div style={{ marginLeft: "auto", display: "flex", gap: 10 }}>
          <button style={{ ...css.btn(showProposteUpload ? "attivo" : undefined) }} onClick={() => setShowProposteUpload(s => !s)}>
            🎯 Carica prima proposta
          </button>
          <button style={css.btn()} onClick={exportControproposta}>
            🔁 Esporta controproposta
          </button>
          <button style={{ ...css.btn(showMailUpload ? "attivo" : undefined) }} onClick={() => setShowMailUpload(s => !s)}>
            📧 Carica mail Messaggerie
          </button>
          <button style={{ ...css.btn(showOrdiniUpload ? "attivo" : undefined) }} onClick={() => setShowOrdiniUpload(s => !s)}>
            📥 Carica ordini Amazon
          </button>
          <button style={{ ...css.btn(showPreorderUpload ? "attivo" : undefined) }} onClick={() => setShowPreorderUpload(s => !s)}>
            📖 Carica preorder
          </button>
          <button style={css.btn()} onClick={exportExcel}>Download Excel</button>
        </div>
      </div>

      {/* KPI */}
      <div style={{ padding: "16px 20px", borderBottom: `1px solid ${T.border}` }}>
        <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
          <KpiCard label="Proposto ad Amazon" value={kpiVerifica.totProposto.toLocaleString("it")} color={cv("#e8a838", "#b7791f")} sub={`€ ${kpiVerifica.valoreProposto.toLocaleString("it", { maximumFractionDigits: 0 })}`} />
          <KpiCard label="Confermato (Netto)" value={kpiVerifica.totConfermato.toLocaleString("it")} color={T.green} sub={`€ ${kpiVerifica.valoreConfermato.toLocaleString("it", { maximumFractionDigits: 0 })}`} />
          <KpiCard label="Scostamento vs proposta" value={(kpiVerifica.scostamento > 0 ? "+" : "") + kpiVerifica.scostamento.toLocaleString("it")} color={kpiVerifica.scostamento < 0 ? T.red : T.green} sub={`${kpiVerifica.valoreScostamento > 0 ? "+" : ""}€ ${kpiVerifica.valoreScostamento.toLocaleString("it", { maximumFractionDigits: 0 })}`} />
          <KpiCard label="Titoli confermati" value={kpiVerifica.nConfermati} color={T.text} />
          <KpiCard label="In attesa di conferma" value={kpiVerifica.nInAttesa} color={kpiVerifica.nInAttesa > 0 ? cv("#e8a838", "#b7791f") : T.textMid} />
        </div>
      </div>

      {/* UPLOAD MAIL MESSAGGERIE */}
      {showMailUpload && (
        <div style={{ padding: "16px 20px", borderBottom: `1px solid ${T.border}`, background: T.bg }}>
          {!mailParseResult ? (
            <>
              <div style={{ fontSize: "12px", color: T.textMid, marginBottom: 10 }}>
                Carica il file <b>.msg</b> della mail "DIFFERENZA PRENOTAZIONI AMAZON" di Messaggerie, oppure incolla qui sotto il testo del corpo mail.
                I titoli presenti nella mail aggiornano <b>Copie</b> con il valore "restituito Amazon" (anche se è zero: significa che Amazon non ha prenotato). Tutti gli altri titoli del lancio (senza differenza segnalata) vengono confermati in automatico con la <b>proposta iniziale PDE</b> (Amazon Cedola) in <b>Copie</b>. La colonna <b>Proposta Amaz</b> non viene mai toccata da questo caricamento. Ogni caricamento sovrascrive i dati esistenti.
              </div>
              <div style={{ display: "flex", gap: 10, alignItems: "flex-start", flexWrap: "wrap" }}>
                <label
                  style={{
                    ...css.btn(mailDragOver ? "accent" : undefined),
                    cursor: "pointer", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
                    width: 200, minHeight: 70, border: `2px dashed ${mailDragOver ? T.accent : T.borderHi}`,
                    background: mailDragOver ? T.accent + "18" : T.surface, textAlign: "center", padding: "8px",
                  }}
                  onDragOver={e => { e.preventDefault(); e.stopPropagation(); setMailDragOver(true); }}
                  onDragLeave={e => { e.preventDefault(); e.stopPropagation(); setMailDragOver(false); }}
                  onDrop={handleMailDrop}
                >
                  <span>↑ Trascina qui il file .msg</span>
                  <span style={{ fontSize: "10px", color: T.textDim, marginTop: 3 }}>oppure clicca per sceglierlo</span>
                  <input type="file" accept=".msg,.txt,.eml" style={{ display: "none" }} onChange={handleMailFile} />
                </label>
                <div style={{ display: "flex", flexDirection: "column", gap: 6, flex: 1, minWidth: 280 }}>
                  <textarea
                    style={{ ...css.input, minHeight: 70, fontFamily: "inherit", fontSize: "11px", resize: "vertical" }}
                    placeholder="...oppure incolla qui il testo della mail Messaggerie"
                    value={mailPasteText}
                    onChange={e => setMailPasteText(e.target.value)}
                  />
                  <button style={{ ...css.btn(), alignSelf: "flex-start" }} disabled={!mailPasteText.trim()} onClick={() => runMailParse(mailPasteText)}>Estrai dati dal testo incollato</button>
                </div>
                <button style={{ ...css.btn(), alignSelf: "flex-start" }} onClick={() => setShowMailUpload(false)}>Annulla</button>
              </div>
            </>
          ) : (
            <>
              {mailLancioMismatch ? (
                <div style={{ background: T.red + "18", border: `1px solid ${T.red}`, borderRadius: 9, padding: "10px 14px", marginBottom: 12, color: T.red, fontSize: "12px", fontWeight: "600" }}>
                  🚫 {mailLancioMismatch.msg}
                </div>
              ) : mailLancioInfo && (
                <div style={{ background: T.green + "18", border: `1px solid ${T.green}`, borderRadius: 9, padding: "8px 14px", marginBottom: 12, color: T.green, fontSize: "12px" }}>
                  ✓ La mail si riferisce al lancio {mailLancioInfo.numLancio}{mailLancioInfo.anno ? "/" + mailLancioInfo.anno : ""}, corrispondente al lancio selezionato.
                </div>
              )}
              <div style={{ fontSize: "12px", color: T.text, marginBottom: 10 }}>
                Trovati <b style={{ color: cv("#e8a838", "#b7791f") }}>{mailParseResult.length}</b> titoli nella mail. Gli altri <b style={{ color: T.green }}>{mailPreview?.autoConfermati ?? 0}</b> titoli del lancio (senza differenza) verranno confermati in automatico sulla proposta iniziale PDE (Amazon Cedola). Tutti i valori esistenti verranno sovrascritti.
              </div>
              {mailParseResult.length > 0 && (
                <div style={{ maxHeight: 260, overflowY: "auto", marginBottom: 12, border: `1px solid ${T.border}`, borderRadius: 9 }}>
                <table style={css.table}>
                  <thead>
                    <tr>
                      <th style={css.th}>EAN</th>
                      <th style={css.th}>Titolo</th>
                      <th style={css.th}>Prezzo</th>
                      <th style={css.th}>Proposto</th>
                      <th style={css.th}>Restituito</th>
                    </tr>
                  </thead>
                  <tbody>
                    {mailParseResult.map((r, i) => (
                      <tr key={i}>
                        <td style={{ ...css.td, fontFamily: "monospace", fontSize: "11px", color: T.textMid }}>{r.ean}</td>
                        <td style={css.td}>{r.titolo}</td>
                        <td style={css.td}>€ {r.prezzo.toFixed(2)}</td>
                        <td style={css.td}>{r.proposto}</td>
                        <td style={{ ...css.td, color: r.restituito < r.proposto ? T.red : T.green, fontWeight: "700" }}>{r.restituito}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
                </div>
              )}
              <div style={{ display: "flex", gap: 10 }}>
                <button style={css.btn("accent")} disabled={mailProcessing || !!mailLancioMismatch} title={mailLancioMismatch ? "Seleziona il lancio corretto per procedere" : ""} onClick={confirmApplyMail}>
                  {mailProcessing ? "Applico..." : "✓ Conferma e applica"}
                </button>
                <button style={css.btn()} disabled={mailProcessing} onClick={() => { setMailParseResult(null); setMailPasteText(""); }}>Annulla</button>
              </div>
            </>
          )}
        </div>
      )}

      {/* UPLOAD ORDINI AMAZON */}
      {showOrdiniUpload && (
        <div style={{ padding: "16px 20px", borderBottom: `1px solid ${T.border}`, background: T.bg }}>
          {!ordiniParseResult ? (
            <>
              <div style={{ fontSize: "12px", color: T.textMid, marginBottom: 10 }}>
                Carica il file <b>Riepilogo Portafoglio Ordini</b> (export ordini Amazon). Le righe vengono aggregate per EAN e aggiornano <b>Copie</b>, <b>Prenotato</b>, <b>Impegnato</b> ed <b>Evaso</b>. Solo i titoli presenti nel file e nel lancio selezionato vengono toccati; gli altri restano invariati. Ogni caricamento sovrascrive i valori esistenti per i titoli coinvolti.
              </div>
              <div style={{ display: "flex", gap: 10, alignItems: "flex-start", flexWrap: "wrap" }}>
                <label
                  style={{
                    ...css.btn(ordiniDragOver ? "accent" : undefined),
                    cursor: "pointer", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
                    width: 200, minHeight: 70, border: `2px dashed ${ordiniDragOver ? T.accent : T.borderHi}`,
                    background: ordiniDragOver ? T.accent + "18" : T.surface, textAlign: "center", padding: "8px",
                  }}
                  onDragOver={e => { e.preventDefault(); e.stopPropagation(); setOrdiniDragOver(true); }}
                  onDragLeave={e => { e.preventDefault(); e.stopPropagation(); setOrdiniDragOver(false); }}
                  onDrop={handleOrdiniDrop}
                >
                  <span>↑ Trascina qui il file</span>
                  <span style={{ fontSize: "10px", color: T.textDim, marginTop: 3 }}>oppure clicca per sceglierlo (.csv)</span>
                  <input type="file" accept=".csv,.txt" style={{ display: "none" }} onChange={handleOrdiniFile} />
                </label>
                <button style={{ ...css.btn(), alignSelf: "flex-start" }} onClick={() => setShowOrdiniUpload(false)}>Annulla</button>
              </div>
            </>
          ) : (
            <>
              <div style={{ fontSize: "12px", color: T.text, marginBottom: 10 }}>
                Trovati <b style={{ color: cv("#e8a838", "#b7791f") }}>{ordiniPreview?.totRighe ?? 0}</b> EAN nel file, di cui <b style={{ color: T.green }}>{ordiniPreview?.matched ?? 0}</b> corrispondono a titoli del lancio {filterLancio}/{filterAnno} selezionato. Verranno aggiornati solo questi.
              </div>
              {ordiniParseResult.length > 0 && (
                <div style={{ maxHeight: 260, overflowY: "auto", marginBottom: 12, border: `1px solid ${T.border}`, borderRadius: 9 }}>
                <table style={css.table}>
                  <thead>
                    <tr>
                      <th style={css.th}>EAN</th>
                      <th style={css.th}>Titolo</th>
                      <th style={css.th}>Copie</th>
                      <th style={css.th}>Prenotato</th>
                      <th style={css.th}>Impegnato</th>
                      <th style={css.th}>Evaso</th>
                      <th style={css.th}>Nel lancio</th>
                    </tr>
                  </thead>
                  <tbody>
                    {ordiniParseResult.map((r, i) => (
                      <tr key={i} style={{ opacity: dataVerifica.some(d => d.ean === r.ean) ? 1 : 0.5 }}>
                        <td style={{ ...css.td, fontFamily: "monospace", fontSize: "11px", color: T.textMid }}>{r.ean}</td>
                        <td style={css.td}>{r.titolo}</td>
                        <td style={css.td}>{r.copie.toLocaleString("it")}</td>
                        <td style={css.td}>{r.prenotato.toLocaleString("it")}</td>
                        <td style={css.td}>{r.impegnato.toLocaleString("it")}</td>
                        <td style={css.td}>{r.evaso.toLocaleString("it")}</td>
                        <td style={{ ...css.td, textAlign: "center" }}>{dataVerifica.some(d => d.ean === r.ean) ? <span style={{ color: T.green }}>✓</span> : <span style={{ color: T.textDim }}>—</span>}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
                </div>
              )}
              <div style={{ display: "flex", gap: 10 }}>
                <button style={css.btn("accent")} disabled={ordiniProcessing} onClick={confirmApplyOrdini}>
                  {ordiniProcessing ? "Applico..." : "✓ Conferma e applica"}
                </button>
                <button style={css.btn()} disabled={ordiniProcessing} onClick={() => setOrdiniParseResult(null)}>Annulla</button>
              </div>
            </>
          )}
        </div>
      )}

      {/* UPLOAD PRIMA PROPOSTA */}
      {showProposteUpload && (
        <div style={{ padding: "16px 20px", borderBottom: `1px solid ${T.border}`, background: T.bg }}>
          {!proposteParseResult ? (
            <>
              <div style={{ fontSize: "12px", color: T.textMid, marginBottom: 10 }}>
                Carica il file Excel della <b>prima proposta</b> (colonne EAN e Proposta Amazon). Aggiorna <b>Proposta Amaz</b> solo sui titoli con quantità nel file. <b>Proposta PDE</b> viene sempre riportata a Amazon Cedola per i titoli presenti nel file; se la Proposta Amaz differisce da Amazon Cedola, il numero in Proposta PDE viene evidenziato in rosso. Ogni caricamento sovrascrive i dati esistenti.
              </div>
              <div style={{ display: "flex", gap: 10, alignItems: "flex-start", flexWrap: "wrap" }}>
                <label
                  style={{
                    ...css.btn(proposteDragOver ? "accent" : undefined),
                    cursor: "pointer", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
                    width: 200, minHeight: 70, border: `2px dashed ${proposteDragOver ? T.accent : T.borderHi}`,
                    background: proposteDragOver ? T.accent + "18" : T.surface, textAlign: "center", padding: "8px",
                  }}
                  onDragOver={e => { e.preventDefault(); e.stopPropagation(); setProposteDragOver(true); }}
                  onDragLeave={e => { e.preventDefault(); e.stopPropagation(); setProposteDragOver(false); }}
                  onDrop={handleProposteDrop}
                >
                  <span>↑ Trascina qui il file Excel</span>
                  <span style={{ fontSize: "10px", color: T.textDim, marginTop: 3 }}>oppure clicca per sceglierlo (.xlsx)</span>
                  <input type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={handleProposteFile} />
                </label>
                <button style={{ ...css.btn(), alignSelf: "flex-start" }} onClick={() => setShowProposteUpload(false)}>Annulla</button>
              </div>
            </>
          ) : (
            <>
              <div style={{ fontSize: "12px", color: T.text, marginBottom: 10 }}>
                Trovati <b style={{ color: cv("#e8a838", "#b7791f") }}>{proposteParseResult.length}</b> EAN nel file, di cui <b style={{ color: T.green }}>{proposteApplyPreview?.matched ?? 0}</b> nel lancio {filterLancio}/{filterAnno} selezionato ({proposteApplyPreview?.conQuantita ?? 0} con quantità in Proposta Amazon).
              </div>
              <div style={{ display: "flex", gap: 10 }}>
                <button style={css.btn("accent")} disabled={proposteProcessing} onClick={confirmApplyProposte}>
                  {proposteProcessing ? "Applico..." : "✓ Conferma e applica"}
                </button>
                <button style={css.btn()} disabled={proposteProcessing} onClick={() => setProposteParseResult(null)}>Annulla</button>
              </div>
            </>
          )}
        </div>
      )}

      {/* UPLOAD PREORDER */}
      {showPreorderUpload && (
        <div style={{ padding: "16px 20px", borderBottom: `1px solid ${T.border}`, background: T.bg }}>
          {!preorderParseResult ? (
            <>
              <div style={{ fontSize: "12px", color: T.textMid, marginBottom: 10 }}>
                Carica il file <b>.txt</b> dei preorder (colonne <code>ean</code> e <code>storico_ordini</code>). Aggiorna <b>Preorder</b> solo sui titoli con quantità &gt; 0.
              </div>
              <div style={{ display: "flex", gap: 10, alignItems: "flex-start", flexWrap: "wrap" }}>
                <label
                  style={{
                    ...css.btn(preorderDragOver ? "accent" : undefined),
                    cursor: "pointer", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
                    width: 200, minHeight: 70, border: `2px dashed ${preorderDragOver ? T.accent : T.borderHi}`,
                    background: preorderDragOver ? T.accent + "18" : T.surface, textAlign: "center", padding: "8px",
                  }}
                  onDragOver={e => { e.preventDefault(); e.stopPropagation(); setPreorderDragOver(true); }}
                  onDragLeave={e => { e.preventDefault(); e.stopPropagation(); setPreorderDragOver(false); }}
                  onDrop={handlePreorderDrop}
                >
                  <span>↑ Trascina qui il file .txt</span>
                  <span style={{ fontSize: "10px", color: T.textDim, marginTop: 3 }}>oppure clicca per sceglierlo (tab-delimited)</span>
                  <input type="file" accept=".txt,.csv" style={{ display: "none" }} onChange={handlePreorderFile} />
                </label>
                <button style={{ ...css.btn(), alignSelf: "flex-start" }} onClick={() => setShowPreorderUpload(false)}>Annulla</button>
              </div>
            </>
          ) : (
            <>
              <div style={{ fontSize: "12px", color: T.text, marginBottom: 10 }}>
                Trovati <b style={{ color: cv("#e8a838", "#b7791f") }}>{preorderParseResult.length}</b> EAN nel file, di cui <b style={{ color: T.green }}>{preorderApplyPreview?.matched ?? 0}</b> nel lancio {filterLancio}/{filterAnno} selezionato ({preorderApplyPreview?.conQuantita ?? 0} con quantità preorder &gt; 0).
              </div>
              <div style={{ display: "flex", gap: 10 }}>
                <button style={css.btn("accent")} disabled={preorderProcessing} onClick={confirmApplyPreorder}>
                  {preorderProcessing ? "Applico..." : "✓ Conferma e applica"}
                </button>
                <button style={css.btn()} disabled={preorderProcessing} onClick={() => setPreorderParseResult(null)}>Annulla</button>
              </div>
            </>
          )}
        </div>
      )}

      {/* RIEPILOGO PER EDITORE */}
      <div style={{ padding: "10px 20px", borderBottom: `1px solid ${T.border}` }}>
        <div
          style={{ color: T.textMid, fontSize: "10px", letterSpacing: "0.1em", textTransform: "uppercase", cursor: "pointer", display: "inline-flex", alignItems: "center", gap: 6, userSelect: "none" }}
          onClick={() => setShowRiepilogoEditori(s => !s)}
        >
          <span style={{ transform: showRiepilogoEditori ? "rotate(90deg)" : "none", transition: "transform 0.15s", display: "inline-block", fontSize: "9px" }}>▶</span>
          Riepilogo per editore ({riepilogoEditoriVerifica.length})
        </div>
        {showRiepilogoEditori && (
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginTop: 10 }}>
          {riepilogoEditoriVerifica.map(e => (
            <div key={e.editore} style={{ background: T.surface2, border: `1px solid ${T.border}`, borderRadius: 9, padding: "8px 12px", minWidth: 150, flex: "1 1 150px", maxWidth: 220 }}>
              <div style={{ fontSize: "11px", fontWeight: "600", color: T.text, marginBottom: 4, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{e.editore}</div>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 3 }}>
                <div style={{ flex: 1, height: 4, background: T.borderHi, borderRadius: 2, overflow: "hidden" }}>
                  <div style={{ width: `${Math.round(e.confermato / (riepilogoEditoriVerifica[0]?.confermato || 1) * 100)}%`, height: "100%", background: T.green }} />
                </div>
                <span style={{ fontSize: "11px", fontWeight: "700", color: T.green, minWidth: 40, textAlign: "right" }}>{e.confermato.toLocaleString("it")}</span>
              </div>
              {e.proposto > 0 && (
                <div style={{ fontSize: "9px", color: cv("#e8a838", "#b7791f") }}>🎯 {e.proposto.toLocaleString("it")} · € {Math.round(e.valoreProposto).toLocaleString("it")}</div>
              )}
              <div style={{ fontSize: "9px", color: T.textDim, marginTop: 2 }}>{e.titoli} titoli · € {Math.round(e.valore).toLocaleString("it")}</div>
            </div>
          ))}
        </div>
        )}
      </div>

      {/* TABELLA */}
      <div style={{ flex: 1, overflowY: "auto", overflowX: "auto" }}>
        <table style={css.table}>
          <thead>
            <tr>
              <th style={css.th}>EAN</th>
              <th style={css.th}>Titolo</th>
              <th style={css.th}>Autore</th>
              <th style={css.th}>Editore</th>
              <th style={css.th}>Prezzo</th>
              <th style={css.th} title="Totale teorico (F.G. trasmesso + Amazon)">Totale</th>
              <th style={{ ...css.th, color: cv("#e8a838", "#b7791f") }} title="Amazon in cedola (attuale)">Amazon cedola</th>
              <th style={css.th} title="Quantità proposta ad Amazon">Proposta Amaz</th>
              <th style={css.th} title="Taglio prenotazione = (Proposta-Cedola)/Cedola">Taglio %</th>
              <th style={css.th} title="Proposta interna PDE">Proposta PDE</th>
              <th style={css.th} title="Copie effettivamente inserite da Amazon">Copie</th>
              <th style={css.th}>Prenotato</th>
              <th style={css.th}>Impegnato</th>
              <th style={css.th}>Evaso</th>
              <th style={css.th}>Inevaso</th>
              <th style={css.th} title="Netto = Copie - Inevaso">Netto</th>
              <th style={css.th} title="Netto - Amazon cedola">Diff FG</th>
              <th style={css.th} title="Netto - Proposta Amaz">Diff Amz</th>
              <th style={css.th} title="Netto - Proposta PDE">Diff PDE</th>
              <th style={css.th}>Note</th>
              <th style={css.th}>Preorder</th>
              <th style={css.th} title="Netto - Preorder">Residuo</th>
              <th style={css.th}>Rifornim.</th>
              <th style={css.th}>Rottura stock</th>
            </tr>
          </thead>
          <tbody>
            {dataVerifica.map((r, i) => {
              const editVACell = (field, type = "number", forceRed = false) => {
                const isEditing = editCellVA?.ean === r.ean && editCellVA?.field === field;
                const rawVal = { proposta_amaz: r.vG, proposta_pde: r.vI, copie: r.vJ, prenotato: r.vPren, impegnato: r.vImp, evaso: r.vK, inevaso: r.vL, note: r.va.note, preorder: r.vU }[field];
                if (isEditing) {
                  return (
                    <div style={{ display: "flex", gap: 3, alignItems: "center" }}>
                      <input
                        type={type} style={{ ...css.input, width: type === "text" ? 120 : 65, padding: "2px 5px", fontSize: "11px" }}
                        value={editCellVA.value} autoFocus
                        onChange={e => setEditCellVA(p => ({ ...p, value: e.target.value }))}
                        onKeyDown={e => {
                          if (e.key === "Enter") saveVerificaAmazon(r.anno_lancio, r.num_lancio, r.ean, { [field]: type === "number" ? (editCellVA.value === "" ? null : parseInt(editCellVA.value)) : editCellVA.value });
                          if (e.key === "Escape") setEditCellVA(null);
                        }}
                      />
                      <button style={{ ...css.btn("accent"), padding: "1px 5px", fontSize: "10px" }}
                        onClick={() => saveVerificaAmazon(r.anno_lancio, r.num_lancio, r.ean, { [field]: type === "number" ? (editCellVA.value === "" ? null : parseInt(editCellVA.value)) : editCellVA.value })}>✓</button>
                    </div>
                  );
                }
                return (
                  <div style={{ cursor: "pointer", display: "flex", alignItems: "center", gap: 4 }}
                    onClick={() => setEditCellVA({ ean: r.ean, field, value: rawVal != null ? String(rawVal) : "" })}>
                    <span style={{ color: rawVal == null || rawVal === "" ? T.textDim : forceRed ? T.red : T.text }}>{rawVal != null && rawVal !== "" ? rawVal : "—"}</span>
                    <span style={{ color: T.accent, fontSize: "10px" }}>✎</span>
                  </div>
                );
              };
              return (
                <tr key={r.ean} style={{ background: r.haConferma ? T.green + "14" : (i % 2 === 0 ? "transparent" : T.surface + "66") }}>
                  <td style={{ ...css.td, fontFamily: "monospace", fontSize: "11px", color: T.textMid }}>{r.ean}</td>
                  <td style={{ ...css.td, maxWidth: 200 }}><div style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", fontWeight: "600" }}>{r.titolo}</div></td>
                  <td style={{ ...css.td, color: T.textMid, maxWidth: 130, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.autore}</td>
                  <td style={{ ...css.td, color: T.accent, fontWeight: "600", whiteSpace: "nowrap", maxWidth: 130, overflow: "hidden", textOverflow: "ellipsis" }}>{r.editore}</td>
                  <td style={{ ...css.td, whiteSpace: "nowrap" }}>€ {(r.prezzo || 0).toFixed(2)}</td>
                  <td style={css.td}>{r.vE.toLocaleString("it")}</td>
                  <td style={{ ...css.td, color: cv("#e8a838", "#b7791f"), fontWeight: "600" }}>{r.vF.toLocaleString("it")}</td>
                  <td style={css.td}>{editVACell("proposta_amaz")}</td>
                  <td style={{ ...css.td, color: r.vH == null ? T.textDim : r.vH < 0 ? T.red : T.green }}>{r.vH != null ? (r.vH * 100).toFixed(1) + "%" : "—"}</td>
                  <td style={css.td}>{editVACell("proposta_pde", "number", r.vG != null && r.vG !== r.vF)}</td>
                  <td style={css.td}>{editVACell("copie")}</td>
                  <td style={css.td}>{editVACell("prenotato")}</td>
                  <td style={css.td}>{editVACell("impegnato")}</td>
                  <td style={css.td}>{editVACell("evaso")}</td>
                  <td style={css.td}>{editVACell("inevaso")}</td>
                  <td style={{ ...css.td, fontWeight: "700", color: r.haConferma ? T.green : T.textDim }}>{r.vM != null ? r.vM.toLocaleString("it") : "—"}</td>
                  <td style={{ ...css.td, color: r.vN == null ? T.textDim : r.vN < 0 ? T.red : T.green }}>{r.vN != null ? (r.vN > 0 ? "+" : "") + r.vN.toLocaleString("it") : "—"}</td>
                  <td style={{ ...css.td, color: r.vO == null ? T.textDim : r.vO < 0 ? T.red : T.green }}>{r.vO != null ? (r.vO > 0 ? "+" : "") + r.vO.toLocaleString("it") : "—"}</td>
                  <td style={{ ...css.td, color: r.vP == null ? T.textDim : r.vP < 0 ? T.red : T.green }}>{r.vP != null ? (r.vP > 0 ? "+" : "") + r.vP.toLocaleString("it") : "—"}</td>
                  <td style={{ ...css.td, fontSize: "11px", maxWidth: 140 }}>{editVACell("note", "text")}</td>
                  <td style={css.td}>{editVACell("preorder")}</td>
                  <td style={css.td}>{r.vV != null ? r.vV.toLocaleString("it") : "—"}</td>
                  <td style={{ ...css.td, textAlign: "center", cursor: "pointer" }} onClick={() => saveVerificaAmazon(r.anno_lancio, r.num_lancio, r.ean, { richiesta_rifornimento: !r.vX })}>
                    {r.vX ? <span style={{ color: cv("#e8a838", "#b7791f") }}>⚠️</span> : <span style={{ color: T.textDim }}>—</span>}
                  </td>
                  <td style={{ ...css.td, textAlign: "center", cursor: "pointer" }} onClick={() => saveVerificaAmazon(r.anno_lancio, r.num_lancio, r.ean, { rottura_stock: !r.vY })}>
                    {r.vY ? <span style={{ color: T.red }}>🔴</span> : <span style={{ color: T.textDim }}>—</span>}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        {dataFiltrata.length === 0 && (
          <div style={{ padding: 40, textAlign: "center", color: T.textDim }}>Nessun titolo per questo lancio.</div>
        )}
      </div>

      {toast && (
        <div style={{ position: "fixed", bottom: 24, left: "50%", transform: "translateX(-50%)", background: toast.type === "err" ? cv("#4a1a2a", "#fdecec") : cv("#1a3a2a", "#e7f6ee"), border: `1px solid ${toast.type === "err" ? T.red : T.green}`, color: toast.type === "err" ? T.red : T.green, borderRadius: 12, padding: "8px 20px", fontSize: "12px", zIndex: 999, boxShadow: OMBRA_POPUP }}>
          {toast.msg}
        </div>
      )}
    </div>
  );
}
// ─── MODULO ANTICIPI LANCIO ────────────────────────────────────────────────
const RPN_TITOLI_BASE = "https://tdflwenlylhctxssatax.supabase.co/functions/v1/rpn-sync";

async function cercaTitoloDaEan(ean, token) {
  const res = await fetch(`${RPN_TITOLI_BASE}/titoli-search?query=${encodeURIComponent(ean)}`, {
    headers: { "Authorization": `Bearer ${token}`, "Content-Type": "application/json" },
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const err = new Error(data.message || data.error || `Errore ${res.status}`);
    err.status = res.status;
    throw err;
  }
  const titles = data.titles || [];
  return titles.find(t => t.ean === ean) || titles[0] || null;
}

// Consultazione ordini Messaggerie (portale POC) via rpn-sync, come in BookUp.
// Il collegamento SSO del portale ogni tanto fallisce a caso: si riprova fino a 3 volte.
async function pocOrdiniCall(path, body, token) {
  for (let tentativo = 1; ; tentativo++) {
    const res = await fetch(`${RPN_TITOLI_BASE}/${path}`, {
      method: "POST",
      headers: { "Authorization": `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });
    const data = await res.json().catch(() => ({}));
    if (res.ok) return data;
    const msg = String(data.message || data.error || `Errore ${res.status}`);
    const glitch = /POC login|oidc_failed|Sessione dati non attiva/i.test(msg);
    if (!glitch || tentativo >= 3) {
      const err = new Error(glitch ? "Messaggerie non ha completato l'accesso al portale ordini: riprova tra qualche minuto." : msg);
      err.status = res.status;
      throw err;
    }
    await new Promise(r => setTimeout(r, 2000 * tentativo));
  }
}

const normCodCliente = (c) => String(c ?? "").trim().replace(/^0+/, "").toUpperCase();

// Cerca nel portafoglio ordini l'ordine con stesso EAN, stesso cliente e stessa quantità.
// Restituisce { numero, interno } oppure { motivo } se non lo trova.
async function cercaOrdinePortafoglio(riga, token) {
  const ean = String(riga.ean || "").trim();
  const codici = String(riga.codice_cliente || "").split(/[^0-9A-Za-z]+/).map(normCodCliente).filter(Boolean);
  const qta = Number(riga.quantita);
  if (!ean || !codici.length) return { motivo: "cliente o EAN mancanti" };
  // Un titolo in lancio può avere migliaia di ordini: si filtra subito anche per cliente.
  // Il portale vuole DEST_MERCI_COD a 10 cifre con gli zeri davanti (es. 0002717851).
  const righeOrdini = [];
  for (const c of codici) {
    const filterModel = { EAN13: { filterType: "text", type: "equals", filter: ean } };
    if (/^\d+$/.test(c)) filterModel.DEST_MERCI_COD = { filterType: "text", type: "equals", filter: c.padStart(10, "0") };
    const d = await pocOrdiniCall("verifica-ordini-righe", {
      startRow: 0, endRow: 200, filterModel,
      sortModel: [{ sort: "desc", type: "default", colId: "DATA_E_ORA" }],
      periodPreset: "all",
    }, token);
    righeOrdini.push(...(d.rows || []));
  }
  const data = { rows: righeOrdini };
  // Codice cliente della riga ordine: null se il portale non lo riporta (allora non si scarta).
  const codiciDi = (o) => {
    // tutti i campi codice cliente del portale (destinatario merci, cliente/committente, ordinante…)
    const cod = Object.keys(o).filter(k => /COD/.test(k) && /(CLIENTE|DEST_MERCI|COMMITT|ORDINANTE|SOLD|INTESTATARIO)/.test(k))
      .map(k => normCodCliente(o[k])).filter(Boolean);
    const label = String(o.DEST_MERCI_LABEL || "").trim();
    (label.match(/\d{4,}/g) || []).forEach(n => cod.push(normCodCliente(n))); // es. "2663901 - LIBRERIA ..."
    return cod.length ? cod : null;
  };
  const delCliente = (o) => { const cod = codiciDi(o); return cod === null ? null : codici.some(c => cod.includes(c)); };
  const tutti = (data.rows || []).filter(o => o.N_ORDINE);
  let ordini = tutti.filter(o => delCliente(o) === true);
  if (!ordini.length) ordini = tutti.filter(o => delCliente(o) === null); // riepilogo senza codice cliente: si verifica sulle righe
  if (!ordini.length) {
    if (!tutti.length) return { motivo: "nessun ordine per questo EAN nel portafoglio" };
    const altri = [...new Set(tutti.map(o => `${o.N_ORDINE}: cliente ${o.DEST_MERCI_COD || o.CLIENTE_COD || "?"} ${o.DEST_MERCI_DES || ""}`.trim()))];
    return { motivo: `ordini per questo EAN trovati, ma di altri clienti (cercato ${codici.join("/")}): ${altri.slice(0, 5).join("; ")}${altri.length > 5 ? ` e altri ${altri.length - 5}` : ""}` };
  }
  const trovato = (o) => ({ numero: String(o.N_ORDINE), interno: o.N_ORDINE_INTERNO ? String(o.N_ORDINE_INTERNO) : null });
  // Ordine del cliente con una sola riga (quella dell'EAN cercato) e copie uguali: basta il riepilogo.
  const unaRiga = ordini.find(o => delCliente(o) === true && Number(o.N_RIGHE) === 1 && (Number(o.COPIE_TOT ?? o.COPIE) === qta || Number(o.PRENOTATO_TOT) === qta));
  if (unaRiga) return trovato(unaRiga);
  const qtaTrovate = [];
  for (const o of ordini.slice(0, 10)) {
    const dett = await pocOrdiniCall("verifica-ordini-dettaglio", { nOrdine: String(o.N_ORDINE) }, token);
    const righeEan = (dett.rows || []).filter(x => String(x.EAN13 || "").trim() === ean && (delCliente(o) === true || delCliente(x) !== false));
    if (righeEan.some(x => Number(x.COPIE) === qta || Number(x.QTA_PRENOTATO_CALC) === qta)) return trovato(o);
    righeEan.forEach(x => qtaTrovate.push(`${x.COPIE ?? x.QTA_PRENOTATO_CALC ?? "?"} (ord. ${o.N_ORDINE})`));
  }
  return { motivo: qtaTrovate.length ? `quantità diversa: trovate ${qtaTrovate.join(", ")}` : "ordine del cliente trovato ma senza la riga di questo EAN" };
}

function ModuloAnticipiLancio({ token, userEmail }) {
  const [data, setData] = useState([]);
  const [loading, setLoading] = useState(true);
  const [filterStato, setFilterStato] = useState("attivi"); // attivi | da_gestire | notificato | gestito | tutti
  const [search, setSearch] = useState("");
  const [selected, setSelected] = useState(new Set());
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [saving, setSaving] = useState(false);
  const [cercandoTitolo, setCercandoTitolo] = useState(false);
  const [cercaEanEsito, setCercaEanEsito] = useState(null); // { ok: bool, msg: string } — esito visibile della ricerca EAN, non solo un toast che sparisce
  const ultimoEanCercato = useRef("");
  const [toast, setToast] = useState(null);
  const [firma, setFirma] = useState(() => localStorage.getItem("anticipiLancio_firma") || "");
  const [numeroLancio, setNumeroLancio] = useState("");
  const [avvisoMail, setAvvisoMail] = useState(null); // mailto da aprire dopo l'avviso "premi CTRL + V"
  const emptyForm = { codice_cliente: "", ean: "", titolo: "", autore: "", editore: "", prezzo: "", quantita: "", numero_ordine: "", data_consegna_desiderata: "", note: "" };
  const [form, setForm] = useState(emptyForm);

  const showToast = (msg, type = "ok") => { setToast({ msg, type }); setTimeout(() => setToast(null), 3500); };

  useEffect(() => { localStorage.setItem("anticipiLancio_firma", firma); }, [firma]);

  const loadData = useCallback(() => {
    if (!token) return;
    setLoading(true);
    sbFetch("novita_fuori_lancio?select=*,lanci_settimanali(num_lancio,anno_lancio)&order=created_at.desc", token).then(d => {
      setData(Array.isArray(d) ? d : []);
      setLoading(false);
    });
  }, [token]);
  useEffect(() => { loadData(); }, [loadData]);

  const apriNuovo = () => { setEditingId(null); setForm(emptyForm); setCercaEanEsito(null); ultimoEanCercato.current = ""; setShowForm(true); };

  const apriModifica = (row) => {
    setEditingId(row.id);
    setForm({
      codice_cliente: row.codice_cliente || "",
      ean: row.ean || "",
      titolo: row.titolo || "",
      autore: row.autore || "",
      editore: row.editore || "",
      prezzo: row.prezzo != null ? String(row.prezzo) : "",
      quantita: row.quantita != null ? String(row.quantita) : "",
      numero_ordine: row.numero_ordine || "",
      data_consegna_desiderata: row.data_consegna_desiderata || "",
      note: row.note || "",
    });
    setCercaEanEsito(null);
    ultimoEanCercato.current = row.ean || "";
    setShowForm(true);
  };

  const cercaTitolo = async (eanOverride) => {
    const ean = (eanOverride ?? form.ean).trim();
    if (!ean) { setCercaEanEsito(null); return; }
    if (ean === ultimoEanCercato.current && cercaEanEsito) return; // già cercato per questo EAN, evita richieste doppie
    ultimoEanCercato.current = ean;
    setCercandoTitolo(true);
    setCercaEanEsito(null);
    try {
      const t = await cercaTitoloDaEan(ean, token);
      if (!t) {
        setCercaEanEsito({ ok: false, msg: "Nessun titolo trovato su BookUp per questo EAN" });
      } else {
        setForm(f => ({
          ...f,
          titolo: t.title || f.titolo,
          autore: t.author || f.autore,
          editore: t.publisher || f.editore,
          prezzo: t.price != null ? String(t.price) : f.prezzo,
        }));
        setCercaEanEsito({ ok: true, msg: `Dati recuperati da BookUp: ${t.title || "titolo trovato"}` });
      }
    } catch (e) {
      if (e.status === 428) setCercaEanEsito({ ok: false, msg: "Account Messaggerie Libri non collegato in BookUp (sezione Consultazione Titoli)" });
      else setCercaEanEsito({ ok: false, msg: "Errore ricerca titolo: " + e.message });
    }
    setCercandoTitolo(false);
  };

  const salvaForm = async () => {
    if (!form.codice_cliente.trim() || !form.ean.trim() || !form.quantita) {
      showToast("Codice cliente, EAN e quantità sono obbligatori", "err"); return;
    }
    setSaving(true);
    const payload = {
      codice_cliente: form.codice_cliente.trim(),
      ean: form.ean.trim(),
      titolo: form.titolo.trim() || null,
      autore: form.autore.trim() || null,
      editore: form.editore.trim() || null,
      prezzo: form.prezzo ? parseFloat(String(form.prezzo).replace(",", ".")) : null,
      quantita: parseInt(form.quantita, 10) || 0,
      numero_ordine: form.numero_ordine.trim() || null,
      data_consegna_desiderata: form.data_consegna_desiderata || null,
      note: form.note.trim() || null,
    };
    if (editingId) {
      const rigaOriginale = data.find(x => x.id === editingId);
      if (rigaOriginale && rigaOriginale.ean !== payload.ean) {
        payload.stato = "da_gestire";
        payload.lancio_id = null;
      }
      const r = await fetch(`${SUPABASE_URL}/rest/v1/novita_fuori_lancio?id=eq.${editingId}`, {
        method: "PATCH",
        headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
        body: JSON.stringify(payload),
      });
      if (r.ok) {
        showToast("Anticipo lancio aggiornato");
        setShowForm(false);
        setEditingId(null);
        setForm(emptyForm);
        loadData();
      } else {
        showToast("Errore nell'aggiornamento: " + await r.text(), "err");
      }
    } else {
      const r = await fetch(`${SUPABASE_URL}/rest/v1/novita_fuori_lancio`, {
        method: "POST",
        headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=representation" },
        body: JSON.stringify([{ ...payload, creato_da: userEmail || null }]),
      });
      if (r.ok) {
        showToast("Anticipo lancio aggiunto");
        setShowForm(false);
        setForm(emptyForm);
        loadData();
      } else {
        showToast("Errore nel salvataggio: " + await r.text(), "err");
      }
    }
    setSaving(false);
  };

  const segnaGestito = async (id) => {
    const r = await fetch(`${SUPABASE_URL}/rest/v1/novita_fuori_lancio?id=eq.${id}`, {
      method: "PATCH",
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
      body: JSON.stringify({ stato: "gestito", gestito_at: new Date().toISOString() }),
    });
    if (r.ok) {
      setData(prev => prev.map(x => x.id === id ? { ...x, stato: "gestito", gestito_at: new Date().toISOString() } : x));
      showToast("Ordine segnato come gestito");
    } else showToast("Errore aggiornamento stato", "err");
  };

  const riapri = async (id) => {
    const r = await fetch(`${SUPABASE_URL}/rest/v1/novita_fuori_lancio?id=eq.${id}`, {
      method: "PATCH",
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
      body: JSON.stringify({ stato: "da_gestire", gestito_at: null }),
    });
    if (r.ok) { setData(prev => prev.map(x => x.id === id ? { ...x, stato: "da_gestire", gestito_at: null } : x)); showToast("Riaperto"); }
  };

  const eliminaRiga = async (id) => {
    if (!confirm("Eliminare questa riga?")) return;
    const r = await fetch(`${SUPABASE_URL}/rest/v1/novita_fuori_lancio?id=eq.${id}`, {
      method: "DELETE",
      headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}` },
    });
    if (r.ok) { setData(prev => prev.filter(x => x.id !== id)); showToast("Riga eliminata"); }
  };

  const dataFiltrata = useMemo(() => {
    let result = [...data];
    if (filterStato === "attivi") result = result.filter(r => r.stato !== "gestito");
    else if (filterStato !== "tutti") result = result.filter(r => r.stato === filterStato);
    if (search) {
      const q = search.toLowerCase();
      result = result.filter(r => r.codice_cliente?.toLowerCase().includes(q) || r.ean?.includes(q) || r.titolo?.toLowerCase().includes(q));
    }
    return result;
  }, [data, filterStato, search]);

  const counts = useMemo(() => {
    const da_gestire = data.filter(r => r.stato === "da_gestire").length;
    const notificato = data.filter(r => r.stato === "notificato").length;
    return {
      da_gestire,
      notificato,
      totale_da_gestire: da_gestire + notificato, // totale tra "da gestire" e "notificati"
      gestito: data.filter(r => r.stato === "gestito").length,
    };
  }, [data]);

  const toggleSelect = (id) => setSelected(prev => { const n = new Set(prev); n.has(id) ? n.delete(id) : n.add(id); return n; });

  // Recupera ordine: per le righe visibili senza N° ordine (o solo le selezionate)
  // cerca l'ordine nel portafoglio Messaggerie (cliente + EAN + quantità) e lo salva.
  const [recupero, setRecupero] = useState(null); // { fatti, totale } durante la ricerca
  const [esitoOrdine, setEsitoOrdine] = useState({}); // id → motivo se non trovato
  const recuperaOrdini = async () => {
    const base = selected.size > 0 ? dataFiltrata.filter(r => selected.has(r.id)) : dataFiltrata;
    const righe = base.filter(r => !r.numero_ordine && r.ean && r.codice_cliente);
    if (!righe.length) { showToast("Nessuna riga senza N° ordine da cercare", "err"); return; }
    setRecupero({ fatti: 0, totale: righe.length });
    let trovati = 0, nonTrovati = 0;
    const esiti = {};
    for (const r of righe) {
      try {
        const res = await cercaOrdinePortafoglio(r, token);
        if (res.numero) {
          const p = await fetch(`${SUPABASE_URL}/rest/v1/novita_fuori_lancio?id=eq.${r.id}`, {
            method: "PATCH",
            headers: { "apikey": SUPABASE_KEY, "Authorization": `Bearer ${token}`, "Content-Type": "application/json", "Prefer": "return=minimal" },
            body: JSON.stringify({ numero_ordine: res.numero }),
          });
          if (p.ok) {
            trovati++;
            setData(prev => prev.map(x => x.id === r.id ? { ...x, numero_ordine: res.numero } : x));
          } else { nonTrovati++; esiti[r.id] = "errore nel salvataggio"; }
        } else { nonTrovati++; esiti[r.id] = res.motivo; }
      } catch (e) {
        if (e.status === 428) {
          setRecupero(null);
          showToast("Account Messaggerie Libri non collegato in BookUp (sezione Consultazione Titoli)", "err");
          return;
        }
        nonTrovati++; esiti[r.id] = "errore: " + e.message;
      }
      setEsitoOrdine(prev => ({ ...prev, ...esiti }));
      setRecupero(prev => prev ? { ...prev, fatti: prev.fatti + 1 } : prev);
    }
    setRecupero(null);
    showToast(`Recupero ordini: ${trovati} trovati${nonTrovati ? `, ${nonTrovati} non trovati` : ""}`, trovati ? "ok" : "err");
  };

  const creaMail = () => {
    const righeSel = dataFiltrata.filter(r => selected.has(r.id));
    if (righeSel.length === 0) { showToast("Seleziona almeno una riga", "err"); return; }
    if (!numeroLancio.trim()) { showToast("Indica il numero di lancio a cui trasmetti", "err"); return; }

    const subject = `Anticipi Lancio - Lancio ${numeroLancio.trim()}`;

    // mailto accetta solo testo semplice: il corpo con la tabella a griglia va negli appunti
    // (HTML + testo separato da tabulazioni) e si incolla nella mail con Ctrl+V.
    const colonne = [
      ["Cliente", r => r.codice_cliente],
      ["Ean", r => r.ean],
      ["Titolo", r => r.titolo],
      ["Autore", r => r.autore],
      ["Editore", r => r.editore],
      ["Prezzo", r => r.prezzo != null ? `${Number(r.prezzo).toFixed(2).replace(".", ",")} €` : ""],
      ["Quantità", r => r.quantita],
      ["N° ordine", r => r.numero_ordine],
      ["Consegna Desiderata", r => r.data_consegna_desiderata ? fmtDataIt(r.data_consegna_desiderata) : ""],
    ];
    const aDestra = new Set(["Prezzo", "Quantità", "Consegna Desiderata"]);
    const esc = (v) => String(v ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const cella = "border:1px solid #000;padding:4px 8px;font-family:Calibri,Arial,sans-serif;font-size:11pt;";
    const tabellaHtml =
      `<table style="border-collapse:collapse;border:1px solid #000;">` +
      `<tr>${colonne.map(([h]) => `<td style="${cella}">${esc(h)}</td>`).join("")}</tr>` +
      righeSel.map(r => `<tr>${colonne.map(([h, f]) => `<td style="${cella}${aDestra.has(h) ? "text-align:right;" : ""}">${esc(f(r))}</td>`).join("")}</tr>`).join("") +
      `</table>`;
    const p = (t) => `<p style="font-family:Calibri,Arial,sans-serif;font-size:11pt;margin:0 0 12px 0;">${t}</p>`;
    const corpoHtml = `<div>${p("Buongiorno,")}${p("di seguito vi segnalo uno o più ordini da gestire con anticipo lancio:")}${tabellaHtml}<br>${p("Grazie di una conferma di presa in carico.")}${p(esc(firma || "[Firma]").replace(/\n/g, "<br>"))}</div>`;
    const tabellaTesto = [colonne.map(([h]) => h), ...righeSel.map(r => colonne.map(([, f]) => String(f(r) ?? "")))].map(c => c.join("\t")).join("\n");
    const corpoTesto = `Buongiorno,\n\ndi seguito vi segnalo uno o più ordini da gestire con anticipo lancio:\n\n${tabellaTesto}\n\nGrazie di una conferma di presa in carico.\n\n${firma || "[Firma]"}`;

    const apriMail = (copiato) => {
      const url = `mailto:gestione.lancio@meli.it?subject=${encodeURIComponent(subject)}`;
      // copia riuscita: prima l'avviso "premi CTRL + V", la mail si apre dal pulsante dell'avviso
      if (copiato) { setAvvisoMail(url); return; }
      window.location.href = `${url}&body=${encodeURIComponent(corpoTesto)}`; // se la copia non riesce, almeno il testo nella mail
      showToast("Copia negli appunti non riuscita: nella mail c'è il testo semplice", "err");
    };
    try {
      navigator.clipboard.write([new ClipboardItem({
        "text/html": new Blob([corpoHtml], { type: "text/html" }),
        "text/plain": new Blob([corpoTesto], { type: "text/plain" }),
      })]).then(() => apriMail(true), () => apriMail(false));
    } catch { apriMail(false); }

    righeSel.forEach(r => segnaGestito(r.id));
    setSelected(new Set());
  };

  if (loading) return <div style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", color: T.textMid }}>Caricamento...</div>;

  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100%", overflow: "hidden" }}>
      {/* MODAL NUOVO / MODIFICA ANTICIPO */}
      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "#000a", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center" }} onClick={() => { setShowForm(false); setEditingId(null); }}>
          <div style={{ background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 12, padding: 28, width: 480 }} onClick={e => e.stopPropagation()}>
            <div style={{ color: T.accent, fontWeight: "700", fontSize: "13px", marginBottom: 20 }}>{editingId ? "✎ MODIFICA ANTICIPO LANCIO" : "NUOVO ANTICIPO LANCIO"}</div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div style={{ gridColumn: "1/-1" }}>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Codice/i cliente *</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.codice_cliente} onChange={e => setForm(f => ({ ...f, codice_cliente: e.target.value }))} placeholder="es. 12345, 67890" />
              </div>
              <div style={{ gridColumn: "1/-1", display: "flex", gap: 8, alignItems: "flex-end" }}>
                <div style={{ flex: 1 }}>
                  <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>EAN *</label>
                  <input
                    style={{ ...css.input, width: "100%", boxSizing: "border-box" }}
                    value={form.ean}
                    onChange={e => setForm(f => ({ ...f, ean: e.target.value }))}
                    onBlur={e => cercaTitolo(e.target.value)}
                  />
                </div>
                <button type="button" style={css.btn()} onClick={() => cercaTitolo()} disabled={cercandoTitolo}>
                  {cercandoTitolo ? "Ricerca..." : "🔍 Ricerca da BookUp"}
                </button>
              </div>
              {(cercandoTitolo || cercaEanEsito) && (
                <div style={{ gridColumn: "1/-1", fontSize: "11px", marginTop: -6, color: cercandoTitolo ? T.textMid : (cercaEanEsito.ok ? T.green : cv("#e8a838", "#b7791f")) }}>
                  {cercandoTitolo ? "Ricerca su BookUp in corso..." : cercaEanEsito.msg}
                </div>
              )}
              <div style={{ gridColumn: "1/-1" }}>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Titolo</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.titolo} onChange={e => setForm(f => ({ ...f, titolo: e.target.value }))} />
              </div>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Autore</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.autore} onChange={e => setForm(f => ({ ...f, autore: e.target.value }))} />
              </div>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Editore</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.editore} onChange={e => setForm(f => ({ ...f, editore: e.target.value }))} />
              </div>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Prezzo</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.prezzo} onChange={e => setForm(f => ({ ...f, prezzo: e.target.value }))} />
              </div>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Quantità *</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.quantita} onChange={e => setForm(f => ({ ...f, quantita: e.target.value }))} />
              </div>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>N° ordine</label>
                <input style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.numero_ordine} onChange={e => setForm(f => ({ ...f, numero_ordine: e.target.value }))} placeholder="inserimento manuale" />
              </div>
              <div>
                <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Data consegna desiderata</label>
                <input type="date" style={{ ...css.input, width: "100%", boxSizing: "border-box" }} value={form.data_consegna_desiderata} onChange={e => setForm(f => ({ ...f, data_consegna_desiderata: e.target.value }))} />
              </div>
            </div>
            {editingId && form.ean && (
              <div style={{ color: cv("#e8a838", "#b7791f"), fontSize: "11px", marginTop: 8 }}>
                ⚠ Se cambi l'EAN, lo stato torna a "Da gestire" finché non viene ri-lanciato.
              </div>
            )}
            <div style={{ marginTop: 12 }}>
              <label style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>Note</label>
              <textarea style={{ ...css.input, width: "100%", boxSizing: "border-box", height: 60, resize: "vertical" }} value={form.note} onChange={e => setForm(f => ({ ...f, note: e.target.value }))} />
            </div>
            <div style={{ display: "flex", justifyContent: "flex-end", gap: 8, marginTop: 20 }}>
              <button style={css.btn()} onClick={() => { setShowForm(false); setEditingId(null); }}>Annulla</button>
              <button style={css.btn("accent")} onClick={salvaForm} disabled={saving}>{saving ? "Salvataggio..." : editingId ? "Salva modifiche" : "Aggiungi"}</button>
            </div>
          </div>
        </div>
      )}

      {/* TOOLBAR */}
      <div style={{ padding: "14px 20px", borderBottom: `1px solid ${T.border}`, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
        {[["attivi","Attivi"],["da_gestire","Da gestire"],["notificato","Notificato"],["gestito","Gestiti"],["tutti","Tutti"]].map(([k, label]) => (
          <button key={k} style={css.btn(filterStato === k ? "attivo" : "default")} onClick={() => setFilterStato(k)}>{label}</button>
        ))}
        <input style={{ ...css.input, width: 200 }} placeholder="Cerca cliente / EAN / titolo..." value={search} onChange={e => setSearch(e.target.value)} />
        <div style={{ marginLeft: "auto", display: "flex", gap: 8, alignItems: "center", flexShrink: 0 }}>
          <div>
            <label style={{ color: selected.size > 0 && !numeroLancio.trim() ? cv("#e8a838", "#b7791f") : T.textMid, fontSize: "9px", textTransform: "uppercase", letterSpacing: "0.06em", display: "block", marginBottom: 2 }}>N° lancio da trasmettere *</label>
            <input style={{ ...css.input, width: 120, borderColor: selected.size > 0 && !numeroLancio.trim() ? cv("#e8a838", "#b7791f") : undefined }} placeholder="es. 38" value={numeroLancio} onChange={e => setNumeroLancio(e.target.value)} />
          </div>
          <div>
            <label style={{ color: T.textMid, fontSize: "9px", textTransform: "uppercase", letterSpacing: "0.06em", display: "block", marginBottom: 2 }}>Firma mail</label>
            <input style={{ ...css.input, width: 160 }} placeholder="Firma per la mail..." value={firma} onChange={e => setFirma(e.target.value)} />
          </div>
          <button style={{ ...css.btn(), borderColor: T.accent, color: T.accent, alignSelf: "flex-end" }} onClick={recuperaOrdini} disabled={!!recupero} title="Cerca nel portafoglio ordini Messaggerie (Consultazione ordini) l'ordine con stesso cliente, EAN e quantità e compila il N° ordine. Lavora sulle righe selezionate, oppure su tutte quelle visibili senza N° ordine.">{recupero ? `⏳ Ricerca ordini ${recupero.fatti}/${recupero.totale}…` : `🔎 Recupera ordine${selected.size > 0 ? ` (${selected.size})` : ""}`}</button>
          <button style={{ ...css.btn(), borderColor: T.accent, color: T.accent, alignSelf: "flex-end" }} onClick={creaMail} disabled={selected.size === 0} title="Copia negli appunti la mail con la tabella degli ordini selezionati e apre una mail nuova: incolla con Ctrl+V">✉️ Crea mail{selected.size > 0 ? ` (${selected.size})` : ""}</button>
          <button style={{ ...css.btn(), borderColor: T.green, color: T.green, alignSelf: "flex-end" }} onClick={apriNuovo}>+ Nuovo</button>
        </div>
      </div>

      {/* KPI */}
      <div style={{ padding: "14px 20px", borderBottom: `1px solid ${T.border}`, display: "flex", gap: 12 }}>
        <KpiCard label="Da gestire" value={counts.totale_da_gestire} color={T.textMid} />
        <KpiCard label="🔔 Notificati" value={counts.notificato} color={cv("#e8a838", "#b7791f")} />
        <KpiCard label="Gestiti" value={counts.gestito} color={T.green} />
      </div>

      {/* TABELLA */}
      <div style={{ flex: 1, overflowY: "auto" }}>
        <table style={css.table}>
          <thead>
            <tr>
              <th style={{ ...css.th, width: 30 }}></th>
              <th style={css.th}>Stato</th>
              <th style={css.th}>Cliente/i</th>
              <th style={css.th}>EAN</th>
              <th style={css.th}>Titolo</th>
              <th style={css.th}>Autore</th>
              <th style={css.th}>Editore</th>
              <th style={css.th}>Prezzo</th>
              <th style={css.th}>Qtà</th>
              <th style={css.th}>N° ordine</th>
              <th style={css.th}>Consegna des.</th>
              <th style={css.th}>Note</th>
              <th style={css.th}></th>
            </tr>
          </thead>
          <tbody>
            {dataFiltrata.map((r, i) => (
              <tr key={r.id} style={{ background: r.stato === "notificato" ? cv("#e8a83822", "#b7791f22") : (i % 2 === 0 ? "transparent" : T.surface + "66") }}>
                <td style={css.td}><input type="checkbox" checked={selected.has(r.id)} onChange={() => toggleSelect(r.id)} style={{ accentColor: T.accent }} /></td>
                <td style={css.td}>
                  {r.stato === "gestito" && <Badge label="Gestito" color={T.green} />}
                  {r.stato === "notificato" && <Badge label="🔔 Notificato" color={cv("#e8a838", "#b7791f")} />}
                  {r.stato === "da_gestire" && <Badge label="Da gestire" color={T.textMid} />}
                  {r.lanci_settimanali && <div style={{ fontSize: "10px", color: T.textDim, marginTop: 2 }}>lancio {r.lanci_settimanali.num_lancio}/{r.lanci_settimanali.anno_lancio}</div>}
                </td>
                <td style={{ ...css.td, fontWeight: "600" }}>{r.codice_cliente}</td>
                <td style={{ ...css.td, fontFamily: "monospace", fontSize: "11px", color: T.textMid }}>{r.ean}</td>
                <td style={{ ...css.td, color: T.accent, maxWidth: 200 }}>{r.titolo || <span style={{ color: T.textDim }}>—</span>}</td>
                <td style={{ ...css.td, color: T.textMid, maxWidth: 130, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.autore || "—"}</td>
                <td style={css.td}>{r.editore || "—"}</td>
                <td style={css.td}>{r.prezzo != null ? `€ ${Number(r.prezzo).toFixed(2)}` : "—"}</td>
                <td style={css.td}>{r.quantita}</td>
                <td style={{ ...css.td, fontFamily: "monospace", fontSize: "11px" }}>{r.numero_ordine || (esitoOrdine[r.id]
                  ? <span title={esitoOrdine[r.id]} style={{ color: cv("#e8a838", "#b7791f"), fontFamily: "inherit", cursor: "help" }}>non trovato ⓘ</span>
                  : "—")}</td>
                <td style={css.td}>{fmtDataIt(r.data_consegna_desiderata)}</td>
                <td style={{ ...css.td, maxWidth: 160, fontSize: "11px", color: T.textMid, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={r.note}>{r.note || ""}</td>
                <td style={{ ...css.td, whiteSpace: "nowrap" }}>
                  <button title="Modifica" style={{ ...css.btn(), padding: "2px 6px", fontSize: "11px", marginRight: 4 }} onClick={() => apriModifica(r)}>✎</button>
                  {r.stato !== "gestito" ? (
                    <button title="Segna gestito" style={{ ...css.btn(), padding: "2px 6px", fontSize: "11px", color: T.green, borderColor: T.green, marginRight: 4 }} onClick={() => segnaGestito(r.id)}>✓</button>
                  ) : (
                    <button title="Riapri" style={{ ...css.btn(), padding: "2px 6px", fontSize: "11px", marginRight: 4 }} onClick={() => riapri(r.id)}>↺</button>
                  )}
                  <button title="Elimina" style={{ ...css.btn(), padding: "2px 6px", fontSize: "11px", color: T.red, borderColor: T.red }} onClick={() => eliminaRiga(r.id)}>✕</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {dataFiltrata.length === 0 && (
          <div style={{ padding: 40, textAlign: "center", color: T.textDim }}>Nessun anticipo lancio in questa vista.</div>
        )}
      </div>

      {/* AVVISO: la mail si apre vuota, il testo con la tabella è negli appunti */}
      {avvisoMail && (
        <div style={{ position: "fixed", inset: 0, background: "#000a", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center" }}>
          <div style={{ background: T.surface, border: `1px solid ${T.accent}`, borderRadius: 12, padding: 28, width: 420, textAlign: "center" }}>
            <div style={{ fontSize: "28px", marginBottom: 10 }}>📋</div>
            <div style={{ color: T.text, fontSize: "15px", fontWeight: "700", marginBottom: 10 }}>Clicca CTRL + V per incollare il testo</div>
            <div style={{ color: T.textMid, fontSize: "12px", lineHeight: 1.6, marginBottom: 20 }}>
              Il testo della mail con la tabella è già copiato.<br />Quando si apre la mail, clicca nel corpo del messaggio e premi <b style={{ color: T.text }}>CTRL + V</b>.
            </div>
            <button style={css.btn("accent")} autoFocus onClick={() => { window.location.href = avvisoMail; setAvvisoMail(null); }}>OK, apri la mail</button>
          </div>
        </div>
      )}

      {toast && (
        <div style={{ position: "fixed", bottom: 24, left: "50%", transform: "translateX(-50%)", background: toast.type === "err" ? cv("#4a1a2a", "#fdecec") : cv("#1a3a2a", "#e7f6ee"), border: `1px solid ${toast.type === "err" ? T.red : T.green}`, color: toast.type === "err" ? T.red : T.green, borderRadius: 12, padding: "8px 20px", fontSize: "12px", zIndex: 999, boxShadow: OMBRA_POPUP }}>
          {toast.msg}
        </div>
      )}
    </div>
  );
}
// Voci del menu come le tessere del launcher BookUp: icona SVG bianca su riquadro sfumato
// nei colori della sezione (a1 → a2)
const MODULES = [
  { id: "dashboard", label: "Dashboard", a1: "#0090c8", a2: "#005f8f", icon: <><rect x="3" y="3" width="7" height="9" rx="1" /><rect x="14" y="3" width="7" height="5" rx="1" /><rect x="14" y="12" width="7" height="9" rx="1" /><rect x="3" y="16" width="7" height="5" rx="1" /></> },
  { id: "calendariogiri", label: "Calendario Giri", a1: "#6d72f6", a2: "#4338ca", icon: <><rect x="3" y="4" width="18" height="18" rx="2" /><path d="M16 2v4M8 2v4M3 10h18" /></> },
  { id: "cedola", label: "Giri e Cedole", a1: "#0ea5a4", a2: "#0f766e", icon: <path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01" /> },
  { id: "finegiro", label: "Fine Giro", a1: "#ec4899", a2: "#be185d", icon: <><rect x="3" y="3" width="18" height="18" rx="2" /><path d="M3 9h18M3 15h18M9 3v18" /></> },
  { id: "avanzamento", label: "Avanzamento Novità", a1: "#a855f7", a2: "#7e22ce", icon: <path d="M22 7l-8.5 8.5-5-5L2 17M16 7h6v6" /> },
  { id: "lanci", label: "Lanci Settimanali", a1: "#f5a524", a2: "#b45309", icon: <><path d="M4.5 16.5c-1.5 1.26-2 5-2 5s3.74-.5 5-2c.71-.84.7-2.13-.09-2.91a2.18 2.18 0 0 0-2.91-.09z" /><path d="M12 15l-3-3a22 22 0 0 1 2-3.95A12.88 12.88 0 0 1 22 2c0 2.72-.78 7.5-6 11a22.35 22.35 0 0 1-4 2z" /><path d="M9 12H4s.55-3.03 2-4c1.62-1.08 5 0 5 0M12 15v5s3.03-.55 4-2c1.08-1.62 0-5 0-5" /></> },
  { id: "verificalanci", label: "Verifica Lanci Amazon", a1: "#f97316", a2: "#c2410c", icon: <><path d="M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z" /><path d="M3.27 6.96L12 12.01l8.73-5.05M12 22.08V12M16.5 9.4L7.5 4.21" /></> },
  { id: "anticipilancio", label: "Anticipi Lancio", a1: "#22c55e", a2: "#15803d", icon: <><circle cx="12" cy="13" r="8" /><path d="M12 9v4l2 2M10 2h4" /></> },
];

const MODULES_IMPORT = [
  { id: "import", label: "Creazione cedola GiroManager", a1: "#3b82f6", a2: "#1d4ed8", icon: <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M17 8l-5-5-5 5M12 3v12" /> },
  { id: "pubblicarpn", label: "Crea cedola su RPN", a1: "#6366f1", a2: "#4338ca", icon: <path d="M22 2L11 13M22 2l-7 20-4-9-9-4 20-7z" /> },
  { id: "prenotato", label: "Import Prenotato", a1: "#14b8a6", a2: "#0f766e", icon: <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 10l5 5 5-5M12 15V3" /> },
  { id: "spalmatura", label: "Pesi Spalmatura", a1: "#eab308", a2: "#a16207", icon: <path d="M12 3v18M7 21h10M5 7h14M3 13l2-6 2 6a2.5 2.5 0 0 1-4 0zM17 13l2-6 2 6a2.5 2.5 0 0 1-4 0z" /> },
  { id: "fatturato", label: "Carica Fatturato", a1: "#10b981", a2: "#047857", icon: <path d="M4 10h12M4 14h9M19 6a7.7 7.7 0 0 0-5.2-2A7.9 7.9 0 0 0 6 12c0 4.4 3.5 8 7.8 8 2 0 3.8-.8 5.2-2" /> },
  { id: "rankingeditori", label: "Ranking Editori", a1: "#ef4444", a2: "#b91c1c", icon: <path d="M12 20V10M18 20V4M6 20v-4" /> },
  { id: "newentry", label: "Nuovi editori", a1: "#ec4899", a2: "#be185d", icon: <><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2M19 8v6M22 11h-6" /><circle cx="9" cy="7" r="4" /></> },
  { id: "terne", label: "Aggiorna Terne", a1: "#8b5cf6", a2: "#6d28d9", icon: <><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2M23 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75" /><circle cx="9" cy="7" r="4" /></> },
  { id: "sftp", label: "SFTP Messaggerie", a1: "#64748b", a2: "#334155", icon: <><rect x="3" y="11" width="18" height="11" rx="2" /><path d="M7 11V7a5 5 0 0 1 10 0v4" /></> },
];

// Icona di sezione: riquadro arrotondato sfumato con il disegno SVG in bianco
function IconaModulo({ m, size = 32, attivo = false }) {
  return (
    <span style={{ width: size, height: size, flexShrink: 0, display: "flex", alignItems: "center", justifyContent: "center", borderRadius: Math.round(size * 0.31), color: "#fff",
      background: attivo ? "rgba(255,255,255,.22)" : `linear-gradient(140deg, ${m.a1}, ${m.a2})`, boxShadow: attivo ? "none" : `0 6px 14px -8px ${m.a2}` }}>
      <svg viewBox="0 0 24 24" width={Math.round(size * 0.53)} height={Math.round(size * 0.53)} fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">{m.icon}</svg>
    </span>
  );
}

// Stile globale (come il CSS di BookUp): sfondo con watermark del logo, font, focus dei campi,
// righe alternate delle tabelle, barre di scorrimento sottili
const style = document.createElement('style');
style.textContent = `
body { position: relative; background: ${T.bg}; color: ${T.text}; font-family: ${FONT}; overflow-x: hidden; }
body::before { content: ""; position: fixed; top: -60%; left: -60%; width: 220%; height: 220%; background-image: url('${import.meta.env.BASE_URL}logo/giro-manager-logo-480.png'); background-repeat: space; background-size: 360px auto; transform: rotate(-24deg); transform-origin: center center; opacity: ${cv("0.025", "0.035")}; pointer-events: none; z-index: -1; }
button { font-family: inherit; }
button:not(:disabled):hover { filter: brightness(${cv("1.15", "0.96")}); }
.gm-nav:hover { filter: none !important; }
.gm-nav:not(.gm-nav-on):hover { background: ${T.surface2} !important; }
input:focus, select:focus, textarea:focus { border-color: ${T.accent} !important; outline: none; }
input[type="checkbox"], input[type="radio"] { accent-color: ${T.accent}; }
::placeholder { color: ${T.textDim}; }
tbody tr:nth-child(even) { background: ${T.surface2}; }
tbody tr:hover { background: ${T.accent}14; }
::-webkit-scrollbar { width: 10px; height: 10px; }
::-webkit-scrollbar-track { background: transparent; }
::-webkit-scrollbar-thumb { background: ${T.borderHi}; border-radius: 10px; border: 2px solid transparent; background-clip: padding-box; }
::-webkit-scrollbar-corner { background: transparent; }
@keyframes gm-spin { to { transform: rotate(360deg); } }
/* Telefono: barra laterale solo icone, niente scorrimento orizzontale */
@media (max-width: 768px) {
  .gm-sidebar { width: 58px !important; }
  .gm-nav-label, .gm-nav-gruppo, .gm-hide-sm { display: none !important; }
}
`;
document.head.appendChild(style);

// Cambio password dell'utente collegato: la vecchia password si verifica con un accesso
// (email + vecchia password), poi si salva la nuova sull'account Supabase.
function CambiaPassword({ email, token, onClose }) {
  const [f, setF] = useState({ vecchia: "", nuova: "", ripeti: "" });
  const [errore, setErrore] = useState("");
  const [salvando, setSalvando] = useState(false);
  const [fatto, setFatto] = useState(false);
  const set = (k) => (e) => { setF(x => ({ ...x, [k]: e.target.value })); setErrore(""); };

  const conferma = async () => {
    if (!f.vecchia || !f.nuova || !f.ripeti) { setErrore("Compila tutti e tre i campi."); return; }
    if (f.nuova.length < 8) { setErrore("La nuova password deve avere almeno 8 caratteri."); return; }
    if (f.nuova !== f.ripeti) { setErrore("La nuova password e la ripetizione non coincidono."); return; }
    if (f.nuova === f.vecchia) { setErrore("La nuova password è uguale a quella vecchia."); return; }
    setSalvando(true);
    try {
      const verifica = await sb.auth.signIn(email, f.vecchia);
      if (!verifica?.access_token) { setErrore("La vecchia password non è corretta."); setSalvando(false); return; }
      const r = await fetch(`${SUPABASE_URL}/auth/v1/user`, {
        method: "PUT",
        headers: { "Content-Type": "application/json", "apikey": SUPABASE_KEY, "Authorization": `Bearer ${verifica.access_token || token}` },
        body: JSON.stringify({ password: f.nuova }),
      });
      if (!r.ok) {
        const j = await r.json().catch(() => ({}));
        setErrore(j.msg || j.message || j.error_description || "Errore durante il cambio password.");
        setSalvando(false); return;
      }
      setFatto(true);
    } catch (e) { setErrore("Errore di connessione: " + e.message); }
    setSalvando(false);
  };

  const campo = (k, label) => (
    <label style={{ display: "block", marginBottom: 12 }}>
      <span style={{ color: T.textMid, fontSize: "10px", textTransform: "uppercase", letterSpacing: "0.08em", display: "block", marginBottom: 4 }}>{label}</span>
      <input type="password" value={f[k]} onChange={set(k)} onKeyDown={e => { if (e.key === "Enter") conferma(); }}
        autoFocus={k === "vecchia"} autoComplete={k === "vecchia" ? "current-password" : "new-password"}
        style={{ ...css.input, width: "100%", boxSizing: "border-box" }} />
    </label>
  );

  return (
    <div style={{ position: "fixed", inset: 0, background: "#000a", zIndex: 400, display: "flex", alignItems: "center", justifyContent: "center" }}>
      <div style={{ background: T.surface, border: `1px solid ${T.borderHi}`, borderRadius: 12, padding: 28, width: 380 }}>
        {fatto ? (
          <div style={{ textAlign: "center" }}>
            <div style={{ fontSize: "30px", marginBottom: 10 }}>✅</div>
            <div style={{ color: T.text, fontSize: "15px", fontWeight: "700", marginBottom: 20 }}>Password cambiata con successo</div>
            <button style={css.btn("accent")} autoFocus onClick={onClose}>OK</button>
          </div>
        ) : (
          <>
            <div style={{ color: T.accent, fontWeight: "700", fontSize: "13px", marginBottom: 18 }}>🔑 CAMBIA PASSWORD</div>
            {campo("vecchia", "Vecchia password")}
            {campo("nuova", "Nuova password")}
            {campo("ripeti", "Ripeti nuova password")}
            {errore && <div style={{ color: T.red, fontSize: "12px", marginBottom: 12 }}>⚠ {errore}</div>}
            <div style={{ display: "flex", justifyContent: "flex-end", gap: 8, marginTop: 8 }}>
              <button style={css.btn()} onClick={onClose} disabled={salvando}>Annulla</button>
              <button style={css.btn("accent")} onClick={conferma} disabled={salvando}>{salvando ? "Salvataggio…" : "Conferma"}</button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

// Selettore tema chiaro/scuro (scelta condivisa con il PDE Hub, vedi tema.js)
function SelettoreTema() {
  return (
    <div role="group" aria-label="Tema" style={{ display: "flex", border: `2px solid ${T.border}`, borderRadius: 10, overflow: "hidden", background: T.surface }}>
      {[["light", "☀ Chiaro"], ["dark", "☾ Scuro"]].map(([v, l]) => (
        <button key={v} onClick={() => impostaTema(v)} aria-pressed={temaAttivo === v}
          style={{ padding: "5px 12px", fontSize: "13px", border: "none", fontFamily: "inherit", whiteSpace: "nowrap", cursor: temaAttivo === v ? "default" : "pointer",
            background: temaAttivo === v ? T.accent + "22" : "transparent", color: temaAttivo === v ? T.accent : T.textMid, fontWeight: temaAttivo === v ? 700 : 600 }}>
          {l}
        </button>
      ))}
    </div>
  );
}

// true se Giro Manager è aperto dentro una scheda del PDE Hub (iframe): il Hub ha già il suo menu utente
// (stesso account, stesso tema), quindi qui non si ripete.
const IN_HUB = (() => {
  try { return window.self !== window.top; } catch (e) { return true; }
})();

// Pulsante utente della barra in alto (come il PDE Hub): nella tendina email e ruolo, Aggiorna dati,
// tema chiaro/scuro, Cambia password, Esci
function MenuUtente({ email, ruolo, onAggiorna, onCambiaPassword, onEsci }) {
  const [aperto, setAperto] = useState(false);
  const rif = useRef(null);
  useEffect(() => {
    if (!aperto) return;
    const chiudi = (e) => { if (rif.current && !rif.current.contains(e.target)) setAperto(false); };
    const esc = (e) => { if (e.key === "Escape") setAperto(false); };
    document.addEventListener("mousedown", chiudi);
    document.addEventListener("keydown", esc);
    return () => { document.removeEventListener("mousedown", chiudi); document.removeEventListener("keydown", esc); };
  }, [aperto]);
  const nome = (email || "").split("@")[0];
  const riga = { display: "flex", alignItems: "center", gap: 10, width: "100%", padding: "11px 16px", fontSize: "13px", color: T.text, background: "none", border: "none", borderBottom: `1px solid ${T.border}`, cursor: "pointer", fontFamily: "inherit", textAlign: "left" };
  const fai = (f) => () => { setAperto(false); f(); };
  return (
    <div ref={rif} style={{ position: "relative", flexShrink: 0 }}>
      <button onClick={() => setAperto(a => !a)} aria-haspopup="menu" aria-expanded={aperto}
        style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 12px", fontSize: "13px", fontFamily: "inherit", fontWeight: 600, borderRadius: 9, cursor: "pointer", border: `1px solid ${aperto ? T.accent : T.border}`, background: T.surface, color: T.text, maxWidth: 220 }}>
        <span aria-hidden="true">👤</span>
        <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{nome}</span>
        <span aria-hidden="true" style={{ color: T.textMid, fontSize: "10px" }}>▾</span>
      </button>
      {aperto && (
        <div role="menu" style={{ position: "absolute", top: "calc(100% + 8px)", right: 0, minWidth: 260, background: T.surface, border: `1px solid ${T.border}`, borderRadius: 12, boxShadow: OMBRA_POPUP, overflow: "hidden", zIndex: 300 }}>
          <div style={{ padding: "12px 16px", borderBottom: `1px solid ${T.border}` }}>
            <div style={{ fontSize: "12px", color: T.textMid, wordBreak: "break-all" }}>{email}</div>
            <div style={{ fontSize: "11px", color: T.textDim, textTransform: "uppercase", letterSpacing: "0.08em", marginTop: 2 }}>{ruolo}</div>
          </div>
          {onAggiorna && <button role="menuitem" style={riga} onClick={fai(onAggiorna)}>↺ Aggiorna dati</button>}
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, padding: "10px 16px", borderBottom: `1px solid ${T.border}` }}>
            <span style={{ fontSize: "11px", fontWeight: 600, color: T.textMid, textTransform: "uppercase", letterSpacing: "0.08em" }}>Tema</span>
            <SelettoreTema />
          </div>
          <button role="menuitem" style={riga} onClick={fai(onCambiaPassword)}>🔑 Cambia password</button>
          <button role="menuitem" style={{ ...riga, borderBottom: "none", color: T.red }} onClick={fai(onEsci)}>⎋ Esci</button>
        </div>
      )}
    </div>
  );
}

export default function App() {
  const [session, setSession] = useState(null);
  const [checkingAuth, setCheckingAuth] = useState(true);
  const [cambioPassword, setCambioPassword] = useState(false);
  const [activeModule, setActiveModule] = useState("dashboard");
  // Cedola da aprire subito in "Crea cedola su RPN" quando ci si arriva da Giri e cedola
  const [rpnCedolaIniziale, setRpnCedolaIniziale] = useState(null);
  const [titoli, setTitoli] = useState([]);
  const [prenotato, setPrenotato] = useState([]);
  const [spalmatura, setSpalmatura] = useState([]);
  const [canali, setCanali] = useState([]);
  const [giriDB, setGiriDB] = useState([]);
  const [ruolo, setRuolo] = useState("admin");
  const [userAccount, setUserAccount] = useState(null);
  // Stato chiusura Giri Vendita / Extragiri / Campagne: { giro: { [giro_label]: bool }, extra: { [n_cedola]: bool } }
  const [statoChiusure, setStatoChiusure] = useState({ giro: {}, extra: {} });

  // Applica alle righe titoli il ranking_editore AGGIORNATO (da ranking_editori), invece del
  // valore congelato al momento dell'import. Evita il disallineamento che causa titoli di
  // editori diversi ma con stesso ranking "vecchio" a intrecciarsi nell'ordinamento.
  const applyRankingLive = useCallback((rows, rankingMap) => rows.map(t => {
    const rLive = rankingMap[normEditoreKey(t.editore_nome)];
    return { ...t, account_editore: ACCOUNT_BY_COD[t.codice_editore] || t.account_editore || null, ranking_editore: rLive != null ? rLive : t.ranking_editore };
  }), []);

  const fetchStatoChiusure = useCallback((token) => {
    sbFetch("giro_cedola_stato?select=tipo,chiave,chiuso", token).then(data => {
      if (!Array.isArray(data)) return;
      const map = { giro: {}, extra: {} };
      data.forEach(r => { if (map[r.tipo]) map[r.tipo][r.chiave] = !!r.chiuso; });
      setStatoChiusure(map);
    });
  }, []);

  useEffect(() => {
    if (!session) return;
    sbFetch("giri?select=*&order=anno.desc,numero.desc", session.token).then(setGiriDB);
    sbFetch("ranking_editori?select=editore_nome,ranking", session.token).then(reData => {
      const rankingMap = {};
      if (Array.isArray(reData)) reData.forEach(r => { rankingMap[normEditoreKey(r.editore_nome)] = Number(r.ranking); });
      sbFetch("titoli?select=*&order=ranking_editore.asc,ranking_titolo.asc", session.token).then(async data => setTitoli(Array.isArray(data) ? await marcaOrdineFile(applyRankingLive(data, rankingMap), session.token) : data));
    });
    sbFetch("prenotato?select=*&limit=100000", session.token).then(setPrenotato);
    sbFetch("spalmatura_obiettivo?select=*", session.token).then(setSpalmatura);
    sbFetch("canali?select=*&order=nome.asc", session.token).then(setCanali);
    sbFetch(`user_profiles?id=eq.${session.user.id}&select=ruolo,account_editore`, session.token).then(data => { if (Array.isArray(data) && data[0]) { setRuolo(data[0].ruolo); if (data[0].account_editore) setUserAccount(data[0].account_editore); } });
    fetchStatoChiusure(session.token);
    // dipende solo dall'utente: il rinnovo orario del token non deve ricaricare tutti i dati
  }, [session?.user?.id, fetchStatoChiusure]); // eslint-disable-line react-hooks/exhaustive-deps

  // Sessione condivisa col PDE Hub (stessa chiave Supabase, stesso dominio): se l'utente è già
  // collegato al Hub entra senza login; il client rinnova il token e segue uscite/cambi account
  // fatti in altre schede.
  useEffect(() => {
    let attivo = true;
    localStorage.removeItem("giro_token"); // vecchio token di Giro Manager, non più usato
    sbAuth.auth.getSession().then(({ data }) => {
      if (!attivo) return;
      const s = data?.session;
      if (s?.user) setSession({ token: s.access_token, user: s.user });
      setCheckingAuth(false);
    });
    const { data: sub } = sbAuth.auth.onAuthStateChange((evento, s) => {
      if (evento === "SIGNED_OUT" || !s?.user) { if (evento === "SIGNED_OUT") setSession(null); return; }
      setSession(prev => prev && prev.user?.id === s.user.id
        ? (prev.token === s.access_token ? prev : { ...prev, token: s.access_token })
        : { token: s.access_token, user: s.user });
    });
    return () => { attivo = false; sub.subscription.unsubscribe(); };
  }, []);

  const handleLogin = (token, user) => setSession({ token, user });
  // Esce dalla sessione PDE di questo browser (vale anche per il Hub, che usa la stessa)
  const handleLogout = async () => { await sbAuth.auth.signOut({ scope: "local" }); setSession(null); };
  const updateTitolo = useCallback(updated => setTitoli(prev => prev.map(t => t.id === updated.id ? { ...t, ...updated } : t)), []);
  const deleteTitolo = useCallback(id => setTitoli(prev => prev.filter(t => t.id !== id)), []);
  const refreshDati = useCallback(() => {
    if (!session) return;
    sbFetch("giri?select=*&order=anno.desc,numero.desc", session.token).then(data => { if (Array.isArray(data)) setGiriDB(data); });
    sbFetch("prenotato?select=*&limit=100000", session.token).then(data => { if (Array.isArray(data)) setPrenotato(data); });
    sbFetch("ranking_editori?select=editore_nome,ranking", session.token).then(reData => {
      const rankingMap = {};
      if (Array.isArray(reData)) reData.forEach(r => { rankingMap[normEditoreKey(r.editore_nome)] = Number(r.ranking); });
      sbFetch("titoli?select=*&order=ranking_editore.asc,ranking_titolo.asc", session.token).then(async data => { if (Array.isArray(data)) setTitoli(await marcaOrdineFile(applyRankingLive(data, rankingMap), session.token)); });
    });
    fetchStatoChiusure(session.token);
  }, [session, applyRankingLive, fetchStatoChiusure]);

  // Ingrigisce/riapre un giro (chiave = giro_label, es. "5 2026") o una cedola extra/campagna
  // (chiave = n_cedola) dalle tendine di Giri e Cedole / Fine Giro. Aggiornamento ottimistico
  // con rollback se la scrittura su Supabase fallisce.
  const toggleChiusura = useCallback(async (tipo, chiave) => {
    if (!session) return;
    const chiusoAttuale = !!statoChiusure[tipo]?.[chiave];
    const nuovo = !chiusoAttuale;
    setStatoChiusure(prev => ({ ...prev, [tipo]: { ...prev[tipo], [chiave]: nuovo } }));
    const ok = await sbSetStatoChiusura(tipo, chiave, nuovo, session.token);
    if (!ok) setStatoChiusure(prev => ({ ...prev, [tipo]: { ...prev[tipo], [chiave]: chiusoAttuale } }));
  }, [session, statoChiusure]);

  if (checkingAuth) return <div style={{ ...css.app, display: "flex", alignItems: "center", justifyContent: "center", height: "100vh", color: T.textMid }}>Caricamento...</div>;
  if (!session) return <LoginScreen onLogin={handleLogin} />;

  const moduliVis = ruolo === "agente" ? MODULES.filter(m => ["dashboard","cedola","finegiro"].includes(m.id)) : MODULES;
  const moduliImport = ruolo !== "agente" ? MODULES_IMPORT : [];

  return (
    <div style={{ ...css.app, display: "flex", flexDirection: "column", height: "100vh", overflow: "hidden" }}>
      {/* Barra in alto sottile (come il PDE Hub): a sinistra la sezione aperta, a destra solo il menu utente.
          Dentro il PDE Hub il menu utente non c'è (lo ha già il Hub). Il logo è in cima alla barra laterale. */}
      {(() => {
        const mAtt = [...MODULES, ...MODULES_IMPORT].find(m => m.id === activeModule);
        return (
          <div style={{ ...css.header, height: 50, padding: "0 16px", boxSizing: "border-box", gap: 10, flexShrink: 0 }}>
            {mAtt && <IconaModulo m={mAtt} size={30} />}
            <span style={{ fontFamily: FONT_TITOLI, fontSize: "19px", lineHeight: 1.1, color: mAtt ? cv(mAtt.a1, mAtt.a2) : T.text, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis", minWidth: 0 }}>{mAtt?.label}</span>
            <span className="gm-hide-sm" style={{ color: T.textMid, fontSize: "12px", whiteSpace: "nowrap" }}>{titoli.length} titoli · {[...new Set(titoli.map(t => t.n_cedola).filter(Boolean))].length} cedole</span>
            <div style={{ marginLeft: "auto" }} />
            {IN_HUB
              ? (ruolo !== "agente" && <button style={{ ...css.btn(), padding: "6px 12px" }} title="Ricarica titoli, prenotato e giri" onClick={refreshDati}>↺ Aggiorna dati</button>)
              : <MenuUtente email={session.user?.email} ruolo={ruolo}
                  onAggiorna={ruolo !== "agente" ? refreshDati : null}
                  onCambiaPassword={() => setCambioPassword(true)} onEsci={handleLogout} />}
          </div>
        );
      })()}
      <div style={{ flex: 1, minHeight: 0, display: "flex", gap: 22, padding: "16px 16px 0" }}>
      {/* Barra laterale (launcher BookUp in versione elenco) */}
      <div className="gm-sidebar" style={{ ...css.sidebar, marginBottom: 16 }}>
        <nav style={{ flex: 1, minHeight: 0, overflowY: "auto", padding: 10, display: "flex", flexDirection: "column", gap: 2 }}>
          {/* Logo dell'app (kit condiviso del PDE Hub) in cima al menu: riquadro bianco anche in tema scuro */}
          <div className="gm-hide-sm" style={{ background: "#fff", border: `1px solid ${T.border}`, borderRadius: 12, padding: "10px 8px", margin: "2px 0 4px", display: "flex", justifyContent: "center", flexShrink: 0 }}>
            <div className="pde-logo" role="img" aria-label="Giro Manager">
              <div className="pl-text">
                <div className="pl-name"><b>GIRO</b><span>MANAGER</span></div>
                <div className="pl-tag"><i className="c0">PIANIFICA.</i><em>I</em><i className="c1">PRENOTA.</i><em>I</em><i className="c2">MONITORA.</i></div>
              </div>
              <div className="pl-wing"></div>
            </div>
          </div>
          {[{ titolo: "Giri e lanci", voci: moduliVis }, { titolo: "Import", voci: moduliImport }].filter(g => g.voci.length > 0).map(g => (
            <Fragment key={g.titolo}>
              <div className="gm-nav-gruppo" style={{ margin: "10px 8px 6px", fontSize: "11px", fontWeight: 800, letterSpacing: "0.07em", textTransform: "uppercase", color: T.textMid }}>{g.titolo}</div>
              {g.voci.map(m => {
                const on = activeModule === m.id;
                return (
                  <button key={m.id} title={m.label} className={on ? "gm-nav gm-nav-on" : "gm-nav"}
                    style={{ width: "100%", textAlign: "left", padding: "5px 10px 5px 5px", border: "none", borderRadius: 12, background: on ? `linear-gradient(140deg, ${m.a1}, ${m.a2})` : "transparent", color: on ? "#fff" : T.text, cursor: "pointer", fontFamily: "inherit", fontSize: "14px", lineHeight: 1.2, fontWeight: on ? 700 : 500, display: "flex", alignItems: "center", gap: 10, boxShadow: on ? `0 8px 18px -8px ${m.a2}` : "none" }}
                    onClick={() => { setRpnCedolaIniziale(null); setActiveModule(m.id); }}>
                    <IconaModulo m={m} attivo={on} /> <span className="gm-nav-label" style={{ flex: 1, minWidth: 0 }}>{m.label}</span>
                  </button>
                );
              })}
            </Fragment>
          ))}
        </nav>
      </div>
      <div style={css.main}>
        {cambioPassword && <CambiaPassword email={session.user?.email} token={session.token} onClose={() => setCambioPassword(false)} />}
        <AvvisoEditoriNuovi token={session.token} userId={session.user?.id} />

        {/* Contenuto della sezione: card bianca come in BookUp (la Dashboard ha già le sue card) */}
        <div style={{ flex: 1, minHeight: 0, overflow: "hidden", display: "flex", flexDirection: "column", marginBottom: 16,
          ...(activeModule === "dashboard" ? {} : { background: T.surface, border: `1px solid ${T.border}`, borderRadius: 18, boxShadow: OMBRA_CARD }) }}>
          {/* MOD 3: Passato spalmatura alla Dashboard */}
          {activeModule === "dashboard" && <ModuloDashboard titoli={titoli} prenotato={prenotato} canali={canali} spalmatura={spalmatura} ruolo={ruolo} />}
          {activeModule === "calendariogiri" && <Modulocalendariogiri token={session.token} ruolo={ruolo} />}
          {/* FIX 5: Passato token a ModuloCedola */}
          {activeModule === "cedola" && <ModuloCedola titoli={titoli} giriList={giriDB} canali={canali} onUpdateTitolo={t => { updateTitolo(t); setTitoli(prev => prev.some(x => x.id === t.id) ? prev.map(x => x.id === t.id ? t : x) : [...prev, t]); }} onDeleteTitolo={deleteTitolo} spalmatura={spalmatura} prenotato={prenotato} ruolo={ruolo} token={session.token} onTitoliChange={refreshDati} userAccount={userAccount} statoChiusure={statoChiusure} onToggleChiusura={toggleChiusura} onPubblicaRpn={n => { setRpnCedolaIniziale(n); setActiveModule("pubblicarpn"); }} />}
          {activeModule === "prenotato" && <ModuloPrenotato token={session.token} titoli={titoli} onImportDone={() => sbFetch("prenotato?select=*&limit=100000", session.token).then(setPrenotato)} />}
          {/* MOD 4: Passato spalmatura a ModuloFineGiro */}
          {activeModule === "finegiro" && <ModuloFineGiro titoli={titoli} prenotato={prenotato} canali={canali} token={session.token} ruolo={ruolo} spalmatura={spalmatura} userAccount={userAccount} onPrenotatoUpdated={refreshDati} onUpdateTitolo={updateTitolo} statoChiusure={statoChiusure} onToggleChiusura={toggleChiusura} />}
          {activeModule === "avanzamento" && <ModuloAvanzamento token={session.token} titoli={titoli} prenotato={prenotato} canali={canali} ruolo={ruolo} userAccount={userAccount} userEmail={session.user?.email} />}
          {activeModule === "lanci" && <ModuloLanciSettimanali token={session.token} titoli={titoli} prenotato={prenotato} canali={canali} ruolo={ruolo} userAccount={userAccount} onNavigateAnticipi={() => setActiveModule("anticipilancio")} />}
          {activeModule === "verificalanci" && <ModuloVerificaLanciAmazon token={session.token} titoli={titoli} prenotato={prenotato} canali={canali} />}
          {activeModule === "anticipilancio" && <ModuloAnticipiLancio token={session.token} userEmail={session.user?.email} />}
          {activeModule === "import" && <ModuloImport giriList={giriDB} token={session.token} onImportDone={refreshDati} />}
          {activeModule === "spalmatura" && <ModuloSpalmatura token={session.token} onDataChange={() => sbFetch("spalmatura_obiettivo?select=*", session.token).then(setSpalmatura)} />}
          {activeModule === "fatturato" && <ModuloFatturato token={session.token} />}
          {activeModule === "newentry" && <ModuloEditoriNewEntry token={session.token} onDataChange={refreshDati} />}
          {activeModule === "terne" && <ModuloTerne token={session.token} />}
          {activeModule === "pubblicarpn" && <ModuloPubblicaRpn token={session.token} titoli={titoli} cedolaIniziale={rpnCedolaIniziale} />}
          {activeModule === "rankingeditori" && <ModuloRankingEditori token={session.token} titoli={titoli} onDataChange={refreshDati} />}
          {activeModule === "sftp" && <ModuloSftp token={session.token} />}
        </div>
      </div>
      </div>
    </div>
  );
}
