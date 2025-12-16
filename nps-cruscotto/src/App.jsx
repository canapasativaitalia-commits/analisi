import React, { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { Search, Upload, Download, RefreshCcw, Info, ShieldAlert, ChevronRight, ChevronDown, FileSpreadsheet, Trash2 } from "lucide-react";
import { ResponsiveContainer, BarChart, Bar, XAxis, YAxis, Tooltip, CartesianGrid } from "recharts";

/**
 * Cruscotto NPS Europa — Web App (detection & classification)
 *
 * ✅ Scopo: supportare classificazione e triage (FFOO / QC / Lab) su base famiglie.
 * ⛔ Non include né deve includere strumenti/suggerimenti di elusione controlli.
 *
 * Dati:
 * - di default: seed interno
 * - opzionale: /dataset.json in public (auto-load)
 * - opzionale: import XLSX (Database + Pattern)
 */

// ---------------------------
// Minimal UI primitives (no shadcn/Tailwind required)
// ---------------------------
const cx = (...a) => a.filter(Boolean).join(" ");

function Card({ className, children }) { return <div className={cx("card", className)}>{children}</div>; }
function CardHeader({ className, children }) { return <div className={cx("cardHeader", className)}>{children}</div>; }
function CardTitle({ className, children }) { return <div className={cx("cardTitle", className)}>{children}</div>; }
function CardDescription({ className, children }) { return <div className={cx("cardDesc", className)}>{children}</div>; }
function CardContent({ className, children }) { return <div className={cx("cardContent", className)}>{children}</div>; }

function Button({ variant = "default", size = "md", className, children, ...props }) {
  return (
    <button {...props} className={cx("btn", `btn-${variant}`, `btn-${size}`, className)}>
      {children}
    </button>
  );
}
function Input({ className, ...props }) { return <input {...props} className={cx("input", className)} />; }
function Textarea({ className, ...props }) { return <textarea {...props} className={cx("textarea", className)} />; }
function Badge({ variant = "secondary", className, children }) { return <span className={cx("badge", `badge-${variant}`, className)}>{children}</span>; }
function Separator() { return <div className="sep" />; }

function Tabs({ value, onValueChange, tabs }) {
  return (
    <div className="tabs">
      <div className="tabsList">
        {tabs.map((t) => (
          <button key={t.value} className={cx("tabTrigger", value === t.value && "tabActive")} onClick={() => onValueChange(t.value)} type="button">
            {t.label}
          </button>
        ))}
      </div>
    </div>
  );
}

function Select({ value, onChange, options }) {
  return (
    <select className="select" value={value} onChange={(e) => onChange(e.target.value)}>
      {options.map((o) => (<option key={o.value} value={o.value}>{o.label}</option>))}
    </select>
  );
}

function safeStr(v) { if (v === null || v === undefined) return ""; return String(v).trim(); }
function normalize(s) { return safeStr(s).toLowerCase().replace(/\s+/g, " ").replace(/[\u2010-\u2015]/g, "-").trim(); }
function toSlug(s) { return normalize(s).replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, ""); }

function downloadText(filename, text, mime = "application/json") {
  const blob = new Blob([text], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); a.remove();
  URL.revokeObjectURL(url);
}

function guessColumn(headers, candidates) {
  const H = headers.map((h) => normalize(h));
  for (const c of candidates) { const idx = H.indexOf(normalize(c)); if (idx >= 0) return idx; }
  for (const c of candidates) { const cc = normalize(c); const idx = H.findIndex((h) => h.includes(cc)); if (idx >= 0) return idx; }
  return -1;
}

// Default seed
const SEED_RECORDS = [
  {
    "id": "rec_scrate_seed_1",
    "categoria": "SCRA (cannabinoidi sintetici)",
    "famiglia": "Indazole/Indole-3-carbossammidi",
    "sottofamiglia": "PINACA/BINACA/INACA",
    "nome": "MDMB-4en-PINACA",
    "cues": "pinaca; mdmb; 4en",
    "note": "Esempio frequente in allerta e sequestri; spesso su materiale vegetale spruzzato.",
    "fonte": "EUDA/EMCDDA",
    "rischio": "Alto"
  },
  {
    "id": "rec_ssc_seed_1",
    "categoria": "Semi-sintetici (da cannabinoidi naturali)",
    "famiglia": "Idrogenati",
    "sottofamiglia": "HHC",
    "nome": "HHC",
    "cues": "hhc; hexahydrocannabinol",
    "note": "Presenza di stereoisomeri/epimeri; variabilità prodotti; richiede conferma analitica.",
    "fonte": "EUDA",
    "rischio": "Medio"
  },
  {
    "id": "rec_cath_seed_1",
    "categoria": "Stimolanti (catinoni sintetici)",
    "famiglia": "Cat. clorurati / CMC",
    "sottofamiglia": "3-CMC",
    "nome": "3-CMC",
    "cues": "3-cmc; chloromethcathinone",
    "note": "Presenza ricorrente nei report; spesso in polveri/pastiglie.",
    "fonte": "EUDA",
    "rischio": "Alto"
  },
  {
    "id": "rec_opio_seed_1",
    "categoria": "Oppioidi (nitazeni/fentanili)",
    "famiglia": "Nitazeni",
    "sottofamiglia": "Isotonitazene",
    "nome": "Isotonitazene",
    "cues": "nitazene; isotonitazene",
    "note": "Classe ad alto rischio per overdose; priorità analitica e alert.",
    "fonte": "EUDA",
    "rischio": "Molto alto"
  },
  {
    "id": "rec_bz_seed_1",
    "categoria": "Sedativi (benzodiazepine NPS)",
    "famiglia": "Designer benzo",
    "sottofamiglia": "Etizolam/affini",
    "nome": "Etizolam",
    "cues": "etizolam",
    "note": "Spesso in farmaci falsi; variabilità dosaggi.",
    "fonte": "EUDA",
    "rischio": "Alto"
  }
];
const SEED_PATTERNS = [
  {
    "id": "pat_1",
    "pattern": "pinaca|binaca|inaca|pica|bica",
    "categoria": "SCRA (cannabinoidi sintetici)",
    "famiglia": "Indazole/Indole-3-carbossammidi",
    "peso": 0.85,
    "note": "Cues naming SCRA moderni"
  },
  {
    "id": "pat_2",
    "pattern": "jwh-?\\d+",
    "categoria": "SCRA (cannabinoidi sintetici)",
    "famiglia": "Aminoalkylindoli (JWH)",
    "peso": 0.8,
    "note": "Prima ondata Spice"
  },
  {
    "id": "pat_3",
    "pattern": "hhc(-o|-p)?|hexahydro",
    "categoria": "Semi-sintetici (da cannabinoidi naturali)",
    "famiglia": "Idrogenati/Acetati/Phorol",
    "peso": 0.75,
    "note": "HHC e derivati"
  },
  {
    "id": "pat_4",
    "pattern": "\\b(3-cmc|4-cmc|3-mmc|4-mmc|nep|\\w+-php|\\w+-pvp)\\b",
    "categoria": "Stimolanti (catinoni sintetici)",
    "famiglia": "Cat. e stimolanti NPS",
    "peso": 0.75,
    "note": "Cat. e analoghi"
  },
  {
    "id": "pat_5",
    "pattern": "nitazene|fentanyl|\\bfenta\\b",
    "categoria": "Oppioidi (nitazeni/fentanili)",
    "famiglia": "Oppioidi sintetici",
    "peso": 0.9,
    "note": "Priorità rischio"
  },
  {
    "id": "pat_6",
    "pattern": "etizolam|bromazolam|flualprazolam|clonazolam",
    "categoria": "Sedativi (benzodiazepine NPS)",
    "famiglia": "Designer benzo",
    "peso": 0.8,
    "note": "Benzo NPS"
  }
];

const LS_KEY = "nps_dashboard_v1";
function loadState() { try { const raw = localStorage.getItem(LS_KEY); if (!raw) return null; const obj = JSON.parse(raw); if (!obj || typeof obj !== "object") return null; return obj; } catch { return null; } }
function saveState(state) { try { localStorage.setItem(LS_KEY, JSON.stringify(state)); } catch {} }

function sheetToRows(workbook, sheetName) {
  const ws = workbook.Sheets[sheetName];
  if (!ws) return null;
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: "" });
  return Array.isArray(data) ? data : null;
}

function parseDatabaseSheet(rows) {
  if (!rows || rows.length < 2) return { records: [], warnings: ["Foglio Database vuoto o non valido"] };
  const headers = rows[0].map(safeStr);
  const idxCategoria = guessColumn(headers, ["Categoria", "Category"]);
  const idxFamiglia = guessColumn(headers, ["Famiglia", "Family"]);
  const idxSotto = guessColumn(headers, ["Sottofamiglia", "Subfamily", "Sotto famiglia"]);
  const idxNome = guessColumn(headers, ["Nome", "Name", "Sostanza", "Substance"]);
  const idxCues = guessColumn(headers, ["Cues", "Pattern", "Keyword", "Keywords"]);
  const idxNote = guessColumn(headers, ["Note", "Notes", "Descrizione"]);
  const idxFonte = guessColumn(headers, ["Fonte", "Source"]);
  const idxRischio = guessColumn(headers, ["Rischio", "Risk"]);
  const warnings = [];
  if (idxNome < 0) warnings.push("Colonna 'Nome' non trovata: ho provato a dedurla dagli header.");

  const records = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const nome = safeStr(r[idxNome] ?? "");
    if (!nome) continue;
    const categoria = safeStr(r[idxCategoria] ?? "");
    const famiglia = safeStr(r[idxFamiglia] ?? "");
    const sottofamiglia = safeStr(r[idxSotto] ?? "");
    const cues = safeStr(r[idxCues] ?? "");
    const note = safeStr(r[idxNote] ?? "");
    const fonte = safeStr(r[idxFonte] ?? "");
    const rischio = safeStr(r[idxRischio] ?? "");
    const id = `rec_${toSlug(categoria)}_${toSlug(famiglia)}_${toSlug(nome)}_${i}`;
    records.push({ id, categoria, famiglia, sottofamiglia, nome, cues, note, fonte, rischio });
  }
  return { records, warnings };
}

function parsePatternSheet(rows) {
  if (!rows || rows.length < 2) return { patterns: [], warnings: [] };
  const headers = rows[0].map(safeStr);
  const idxPattern = guessColumn(headers, ["pattern", "Pattern", "Regex", "Cues"]);
  const idxCategoria = guessColumn(headers, ["Categoria", "Category"]);
  const idxFamiglia = guessColumn(headers, ["Famiglia", "Family"]);
  const idxPeso = guessColumn(headers, ["Peso", "Weight", "Score"]);
  const idxNote = guessColumn(headers, ["Note", "Notes"]);
  const warnings = [];
  if (idxPattern < 0) warnings.push("Foglio Pattern: colonna 'pattern' non trovata.");
  const patterns = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const pattern = safeStr(r[idxPattern] ?? "");
    if (!pattern) continue;
    const categoria = safeStr(r[idxCategoria] ?? "");
    const famiglia = safeStr(r[idxFamiglia] ?? "");
    const pesoRaw = safeStr(r[idxPeso] ?? "");
    const peso = pesoRaw ? Math.max(0, Math.min(1, Number(pesoRaw))) : 0.7;
    const note = safeStr(r[idxNote] ?? "");
    patterns.push({ id: `pat_${i}_${toSlug(pattern).slice(0, 18)}`, pattern, categoria, famiglia, peso: Number.isFinite(peso) ? peso : 0.7, note });
  }
  return { patterns, warnings };
}

function buildTree(records) {
  const root = {};
  for (const rec of records) {
    const c = rec.categoria || "(senza categoria)";
    const f = rec.famiglia || "(senza famiglia)";
    const s = rec.sottofamiglia || "(senza sottofamiglia)";
    if (!root[c]) root[c] = {};
    if (!root[c][f]) root[c][f] = {};
    if (!root[c][f][s]) root[c][f][s] = [];
    root[c][f][s].push(rec);
  }
  return root;
}

function triage(input, patterns) {
  const text = normalize(input);
  if (!text) return [];
  const hits = [];
  for (const p of patterns) {
    try { const re = new RegExp(p.pattern, "i"); if (re.test(text)) hits.push({ ...p, score: p.peso }); } catch {}
  }
  const agg = new Map();
  for (const h of hits) {
    const key = `${h.categoria}__${h.famiglia}`;
    const prev = agg.get(key);
    if (!prev || h.score > prev.score) agg.set(key, h);
  }
  return Array.from(agg.values()).sort((a, b) => b.score - a.score);
}

export default function App() {
  const fileRef = useRef(null);
  const [records, setRecords] = useState(SEED_RECORDS);
  const [patterns, setPatterns] = useState(SEED_PATTERNS);
  const [importInfo, setImportInfo] = useState({ ok: false, warnings: [], sheets: [] });
  const [tab, setTab] = useState("dashboard");
  const [categoryFilter, setCategoryFilter] = useState("all");
  const [q, setQ] = useState("");
  const [triageInput, setTriageInput] = useState("");
  const [expanded, setExpanded] = useState(() => new Set());

  useEffect(() => {
    const saved = loadState();
    if (saved?.records?.length) setRecords(saved.records);
    if (saved?.patterns?.length) setPatterns(saved.patterns);
  }, []);

  useEffect(() => {
    const saved = loadState();
    if (saved?.records?.length) return;
    fetch("/dataset.json")
      .then((r) => (r.ok ? r.json() : null))
      .then((data) => {
        if (!data) return;
        if (Array.isArray(data.records) && data.records.length) setRecords(data.records);
        if (Array.isArray(data.patterns) && data.patterns.length) setPatterns(data.patterns);
        setImportInfo((prev) => ({ ...prev, ok: true, warnings: ["dataset.json caricato automaticamente (public)."], sheets: ["dataset.json"] }));
      })
      .catch(() => {});
  }, []);

  useEffect(() => { saveState({ records, patterns }); }, [records, patterns]);

  const categories = useMemo(() => {
    const set = new Set(records.map((r) => r.categoria || "(senza categoria)"));
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [records]);

  const filteredRecords = useMemo(() => {
    const nq = normalize(q);
    return records.filter((r) => {
      if (categoryFilter !== "all" && (r.categoria || "") !== categoryFilter) return false;
      if (!nq) return true;
      const blob = normalize([r.nome, r.categoria, r.famiglia, r.sottofamiglia, r.cues, r.note, r.fonte, r.rischio].join(" | "));
      return blob.includes(nq);
    });
  }, [records, q, categoryFilter]);

  const tree = useMemo(() => buildTree(filteredRecords), [filteredRecords]);

  const dashboardData = useMemo(() => {
    const counts = new Map();
    const base = records.filter((r) => (categoryFilter === "all" ? true : (r.categoria || "") === categoryFilter));
    for (const r of base) {
      const key = r.famiglia || "(senza famiglia)";
      counts.set(key, (counts.get(key) || 0) + 1);
    }
    return Array.from(counts.entries()).map(([famiglia, count]) => ({ famiglia, count })).sort((a, b) => b.count - a.count);
  }, [records, categoryFilter]);

  const triageHits = useMemo(() => triage(triageInput, patterns), [triageInput, patterns]);

  function toggleExpanded(key) {
    setExpanded((prev) => { const n = new Set(prev); if (n.has(key)) n.delete(key); else n.add(key); return n; });
  }

  function handleResetLocal() {
    setRecords(SEED_RECORDS); setPatterns(SEED_PATTERNS);
    setImportInfo({ ok: false, warnings: [], sheets: [] });
    setCategoryFilter("all"); setQ(""); setTriageInput(""); setExpanded(new Set());
    try { localStorage.removeItem(LS_KEY); } catch {}
  }

  async function handleFile(file) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const sheetNames = wb.SheetNames || [];
    const warnings = [];

    const dbRows =
      sheetToRows(wb, "Database") || sheetToRows(wb, "database") || sheetToRows(wb, "DB") ||
      sheetToRows(wb, sheetNames.find((s) => normalize(s) === "database"));

    const patRows =
      sheetToRows(wb, "Pattern") || sheetToRows(wb, "pattern") || sheetToRows(wb, "Inserisci_dati") ||
      sheetToRows(wb, sheetNames.find((s) => normalize(s).includes("pattern")));

    let importedRecords = [];
    let importedPatterns = [];

    if (dbRows) { const parsed = parseDatabaseSheet(dbRows); importedRecords = parsed.records; warnings.push(...parsed.warnings); }
    else { warnings.push("Non ho trovato un foglio 'Database'. Ho mantenuto i dati attuali."); }

    if (patRows) { const parsedP = parsePatternSheet(patRows); importedPatterns = parsedP.patterns; warnings.push(...parsedP.warnings); }
    else { warnings.push("Non ho trovato un foglio 'Pattern' (o equivalente). Ho mantenuto i pattern attuali."); }

    if (importedRecords.length) setRecords(importedRecords);
    if (importedPatterns.length) setPatterns(importedPatterns);
    setImportInfo({ ok: true, warnings, sheets: sheetNames });
  }

  function exportJSON() { downloadText("cruscotto_nps_export.json", JSON.stringify({ version: 1, exportedAt: new Date().toISOString(), records, patterns }, null, 2)); }
  function exportCSV() {
    const headers = ["categoria","famiglia","sottofamiglia","nome","cues","note","fonte","rischio"];
    const lines = [headers.join(",")];
    for (const r of records) lines.push(headers.map((h) => `"${safeStr(r[h] ?? "").replace(/"/g, '""')}"`).join(","));
    downloadText("cruscotto_nps_records.csv", lines.join("\n"), "text/csv");
  }
  function exportDatasetJSON() { downloadText("dataset.json", JSON.stringify({ version: 1, exportedAt: new Date().toISOString(), records, patterns }, null, 2)); }
  function addPatternFromUI(obj) { setPatterns((prev) => [{ id: `pat_${Date.now()}`, ...obj }, ...prev]); }
  function deletePattern(id) { setPatterns((prev) => prev.filter((p) => p.id !== id)); }

  const tabDefs = [
    { value: "dashboard", label: "Dashboard" },
    { value: "tree", label: "Albero" },
    { value: "records", label: "Record" },
    { value: "triage", label: "Triage" },
    { value: "patterns", label: "Pattern" },
  ];

  return (
    <div className="page">
      <div className="container">
        <header className="header">
          <div className="headerLeft">
            <div className="badges">
              <Badge variant="secondary">NPS • Europa</Badge>
              <Badge variant="outline">Cruscotto Detection</Badge>
            </div>
            <h1>Cruscotto NPS — classificazione per famiglie</h1>
            <p className="sub">
              Triage e classificazione per FFOO/Lab/QC. Progettato per essere robusto a naming variabile e mis-selling.{" "}
              <span className="muted">Non include funzioni di “design/elusione”.</span>
            </p>
          </div>

          <div className="headerRight">
            <Button variant="outline" onClick={() => fileRef.current?.click()}>
              <Upload size={16} style={{ marginRight: 8 }} /> Importa XLSX
            </Button>
            <input ref={fileRef} type="file" accept=".xlsx,.xls" className="hidden"
              onChange={(e) => { const f = e.target.files?.[0]; if (f) handleFile(f); e.currentTarget.value = ""; }} />

            <Button variant="outline" onClick={exportJSON}><Download size={16} style={{ marginRight: 8 }} /> Export JSON</Button>
            <Button variant="outline" onClick={exportCSV}><Download size={16} style={{ marginRight: 8 }} /> Export CSV</Button>
            <Button variant="outline" onClick={exportDatasetJSON} title="Esporta un dataset.json pronto da mettere in /public">
              <Download size={16} style={{ marginRight: 8 }} /> dataset.json
            </Button>

            <Button variant="danger" onClick={handleResetLocal}><RefreshCcw size={16} style={{ marginRight: 8 }} /> Reset</Button>
          </div>
        </header>

        <Card>
          <CardHeader>
            <CardTitle><span className="inlineIcon"><Info size={16} /></span> Stato import / dati</CardTitle>
            <CardDescription>
              Importa XLSX (foglio <b>Database</b> e opzionale <b>Pattern</b>). In alternativa puoi distribuire un <b>dataset.json</b> in <code>/public</code>.
              I dati restano in locale (localStorage), salvo dataset.json.
            </CardDescription>
          </CardHeader>
          <CardContent>
            <div className="row">
              <Badge variant="secondary">Record: {records.length}</Badge>
              <Badge variant="secondary">Pattern: {patterns.length}</Badge>
              {importInfo.ok ? (
                <Badge variant="outline"><span className="inlineIcon"><FileSpreadsheet size={14} /></span> Dati caricati</Badge>
              ) : (
                <Badge variant="outline">Demo data</Badge>
              )}
            </div>

            {importInfo.ok && (importInfo.warnings?.length > 0) && (
              <div className="callout">
                <div className="calloutTitle"><ShieldAlert size={16} /> Note import</div>
                <ul>{importInfo.warnings.map((w, i) => (<li key={i}>{w}</li>))}</ul>
              </div>
            )}
          </CardContent>
        </Card>

        <div className="layout">
          <aside className="sidebar">
            <Card>
              <CardHeader><CardTitle>Filtri</CardTitle><CardDescription>Applica filtri globali ai record.</CardDescription></CardHeader>
              <CardContent>
                <div className="field">
                  <div className="label">Categoria</div>
                  <Select value={categoryFilter} onChange={setCategoryFilter}
                    options={[{ value: "all", label: "Tutte" }, ...categories.map((c) => ({ value: c, label: c }))]} />
                </div>

                <div className="field">
                  <div className="label">Ricerca</div>
                  <div className="searchWrap">
                    <Search size={16} className="searchIcon" />
                    <Input value={q} onChange={(e) => setQ(e.target.value)} placeholder="nome, famiglia, cues…" />
                  </div>
                </div>

                <Separator />
                <div className="tiny muted">Suggerimento: usa “Triage” per classificare un nome commerciale/sigla e ottenere una famiglia probabile.</div>
              </CardContent>
            </Card>
          </aside>

          <main className="main">
            <Tabs value={tab} onValueChange={setTab} tabs={tabDefs} />

            {tab === "dashboard" && (
              <Card className="mt">
                <CardHeader><CardTitle>Distribuzione per famiglie</CardTitle><CardDescription>Conteggi per famiglia (in base alla categoria selezionata).</CardDescription></CardHeader>
                <CardContent>
                  <div className="chartWrap">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={dashboardData} margin={{ left: 8, right: 8, top: 10, bottom: 30 }}>
                        <CartesianGrid strokeDasharray="3 3" />
                        <XAxis dataKey="famiglia" angle={-15} textAnchor="end" height={60} interval={0} />
                        <YAxis allowDecimals={false} />
                        <Tooltip />
                        <Bar dataKey="count" />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                  <div className="tiny muted">Nota: i conteggi dipendono dalla completezza del dataset importato.</div>
                </CardContent>
              </Card>
            )}

            {tab === "tree" && (
              <Card className="mt">
                <CardHeader><CardTitle>Albero categorie → famiglie → sottofamiglie</CardTitle><CardDescription>Espandi/contrai per navigare tutte le voci filtrate.</CardDescription></CardHeader>
                <CardContent>
                  {Object.keys(tree).length === 0 ? (
                    <div className="muted">Nessun record con questi filtri.</div>
                  ) : (
                    <div className="tree">
                      {Object.entries(tree).map(([cat, famObj]) => {
                        const catKey = `cat:${cat}`;
                        const catOpen = expanded.has(catKey);
                        const catCount = Object.values(famObj).reduce((acc, subObj) => acc + Object.values(subObj).reduce((a2, arr) => a2 + arr.length, 0), 0);

                        return (
                          <div key={cat} className="treeNode">
                            <button className="treeBtn" onClick={() => toggleExpanded(catKey)}>
                              <span className="treeBtnLeft">
                                {catOpen ? <ChevronDown size={16} /> : <ChevronRight size={16} />}
                                <span className="treeTitle">{cat}</span>
                                <Badge variant="secondary">{catCount}</Badge>
                              </span>
                            </button>

                            {catOpen && (
                              <div className="treeChildren">
                                {Object.entries(famObj).map(([fam, subObj]) => {
                                  const famKey = `fam:${cat}::${fam}`;
                                  const famOpen = expanded.has(famKey);
                                  const famCount = Object.values(subObj).reduce((a, arr) => a + arr.length, 0);

                                  return (
                                    <div key={famKey} className="treeNode inner">
                                      <button className="treeBtn" onClick={() => toggleExpanded(famKey)}>
                                        <span className="treeBtnLeft">
                                          {famOpen ? <ChevronDown size={16} /> : <ChevronRight size={16} />}
                                          <span className="treeTitle">{fam}</span>
                                          <Badge variant="secondary">{famCount}</Badge>
                                        </span>
                                      </button>

                                      {famOpen && (
                                        <div className="treeChildren">
                                          {Object.entries(subObj).map(([sub, arr]) => {
                                            const subKey = `sub:${cat}::${fam}::${sub}`;
                                            const subOpen = expanded.has(subKey);
                                            return (
                                              <div key={subKey} className="treeNode inner2">
                                                <button className="treeBtn" onClick={() => toggleExpanded(subKey)}>
                                                  <span className="treeBtnLeft">
                                                    {subOpen ? <ChevronDown size={16} /> : <ChevronRight size={16} />}
                                                    <span className="treeTitle">{sub}</span>
                                                    <Badge variant="outline">{arr.length}</Badge>
                                                  </span>
                                                </button>

                                                {subOpen && (
                                                  <div className="grid">
                                                    {arr.slice(0, 200).map((r) => (
                                                      <div key={r.id} className="itemCard">
                                                        <div className="itemTop">
                                                          <div>
                                                            <div className="itemName">{r.nome}</div>
                                                            <div className="tiny muted">{[r.rischio, r.fonte].filter(Boolean).join(" • ")}</div>
                                                          </div>
                                                          {r.rischio ? <Badge variant="secondary">{r.rischio}</Badge> : null}
                                                        </div>
                                                        {r.note ? <div className="tiny muted" style={{ marginTop: 8 }}>{r.note}</div> : null}
                                                      </div>
                                                    ))}
                                                    {arr.length > 200 && (<div className="tiny muted">Mostro solo i primi 200 record per prestazioni.</div>)}
                                                  </div>
                                                )}
                                              </div>
                                            );
                                          })}
                                        </div>
                                      )}
                                    </div>
                                  );
                                })}
                              </div>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  )}
                </CardContent>
              </Card>
            )}

            {tab === "records" && (
              <Card className="mt">
                <CardHeader><CardTitle>Record</CardTitle><CardDescription>Elenco filtrato e ricercabile.</CardDescription></CardHeader>
                <CardContent>
                  <div className="tableWrap">
                    <table className="table">
                      <thead>
                        <tr>
                          <th>Nome</th>
                          <th className="hideSm">Categoria</th>
                          <th className="hideSm">Famiglia</th>
                          <th className="hideMd">Sottofamiglia</th>
                          <th className="hideMd">Rischio</th>
                        </tr>
                      </thead>
                      <tbody>
                        {filteredRecords.slice(0, 250).map((r) => (
                          <tr key={r.id}>
                            <td>
                              <div className="itemName">{r.nome}</div>
                              <div className="tiny muted">{[r.fonte, r.cues].filter(Boolean).join(" • ")}</div>
                            </td>
                            <td className="hideSm">{r.categoria}</td>
                            <td className="hideSm">{r.famiglia}</td>
                            <td className="hideMd">{r.sottofamiglia}</td>
                            <td className="hideMd">{r.rischio}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  {filteredRecords.length > 250 && (<div className="tiny muted">Mostro i primi 250 risultati. Restringi con filtri/ricerca.</div>)}
                </CardContent>
              </Card>
            )}

            {tab === "triage" && (
              <div className="grid2 mt">
                <Card>
                  <CardHeader><CardTitle>Triage rapido</CardTitle>
                    <CardDescription>Inserisci un nome/brand/sigla: il sistema prova a ricondurre a una famiglia (solo indicazione; serve conferma analitica).</CardDescription>
                  </CardHeader>
                  <CardContent>
                    <Textarea value={triageInput} onChange={(e) => setTriageInput(e.target.value)} rows={8}
                      placeholder={`Esempi:\n- "Spice MDMB-4en-PINACA"\n- "HHC gummies"\n- "3-CMC"\n- "isotonitazene"\n- "bromazolam"`} />
                    <div className="tiny muted" style={{ marginTop: 8 }}>Il triage usa pattern regex. Puoi aggiungerne di nuovi nella tab “Pattern”.</div>
                  </CardContent>
                </Card>

                <Card>
                  <CardHeader><CardTitle>Risultato</CardTitle><CardDescription>Ipotesi ordinate per confidenza.</CardDescription></CardHeader>
                  <CardContent>
                    {triageHits.length === 0 ? (
                      <div className="muted">Nessuna corrispondenza. Aggiungi pattern o prova con più dettagli.</div>
                    ) : (
                      <div className="stack">
                        {triageHits.slice(0, 10).map((h) => (
                          <div key={h.id} className="resultCard">
                            <div className="resultTop">
                              <div>
                                <div className="itemName">{h.categoria || "(categoria)"}</div>
                                <div className="muted">{h.famiglia || "(famiglia)"}</div>
                              </div>
                              <Badge variant="secondary">Score {Math.round(h.score * 100)}%</Badge>
                            </div>
                            <div className="tiny muted" style={{ marginTop: 6 }}>Pattern: <code>{h.pattern}</code>{h.note ? ` • ${h.note}` : ""}</div>
                          </div>
                        ))}
                        <div className="tiny muted">Suggerimento: se “score alto” su classi ad alto rischio (es. nitazeni), alza la priorità di conferma in laboratorio.</div>
                      </div>
                    )}
                  </CardContent>
                </Card>
              </div>
            )}

            {tab === "patterns" && (
              <div className="grid2 mt">
                <Card>
                  <CardHeader><CardTitle>Aggiungi pattern (triage)</CardTitle><CardDescription>Regex → categoria/famiglia. Mantienilo descrittivo e orientato al riconoscimento.</CardDescription></CardHeader>
                  <CardContent>
                    <PatternForm categories={categories} onAdd={(obj) => setPatterns((prev) => [{ id: `pat_${Date.now()}`, ...obj }, ...prev])} />
                    <div className="tiny muted" style={{ marginTop: 10 }}>Esempio regex: <code>pinaca|binaca|inaca</code></div>
                  </CardContent>
                </Card>

                <Card>
                  <CardHeader><CardTitle>Pattern attivi</CardTitle><CardDescription>Gestisci la lista (cancella quelli errati).</CardDescription></CardHeader>
                  <CardContent>
                    {patterns.length === 0 ? (
                      <div className="muted">Nessun pattern.</div>
                    ) : (
                      <div className="stack">
                        {patterns.slice(0, 120).map((p) => (
                          <div key={p.id} className="resultCard">
                            <div className="resultTop">
                              <div>
                                <div className="itemName">{p.categoria || "(categoria)"}</div>
                                <div className="muted">{p.famiglia || "(famiglia)"}</div>
                              </div>
                              <div className="row">
                                <Badge variant="secondary">{Math.round((p.peso ?? 0.7) * 100)}%</Badge>
                                <Button variant="ghost" size="sm" title="Rimuovi" onClick={() => setPatterns((prev) => prev.filter((x) => x.id !== p.id))}>
                                  <Trash2 size={16} />
                                </Button>
                              </div>
                            </div>
                            <div className="tiny muted" style={{ marginTop: 6 }}>Regex: <code>{p.pattern}</code>{p.note ? ` • ${p.note}` : ""}</div>
                          </div>
                        ))}
                        {patterns.length > 120 && <div className="tiny muted">Mostro i primi 120 pattern.</div>}
                      </div>
                    )}
                  </CardContent>
                </Card>

                <Card className="mtWide">
                  <CardHeader><CardTitle>Nota operativa</CardTitle>
                    <CardDescription>Il cruscotto è un supporto: qualifica giuridica e identificazione chimica richiedono metodi ufficiali (laboratorio, standard, catena di custodia, ecc.).</CardDescription>
                  </CardHeader>
                  <CardContent>
                    <div className="muted">Per distribuzione istituzionale: dataset.json versionato + deploy con password/SSO.</div>
                  </CardContent>
                </Card>
              </div>
            )}
          </main>
        </div>

        <footer className="footer">Dati/pattern restano in locale nel browser. Per condivisione tra utenti: distribuisci un <code>dataset.json</code> in <code>/public</code> o collega un backend.</footer>
      </div>
    </div>
  );
}

function PatternForm({ categories, onAdd }) {
  const [pattern, setPattern] = useState("");
  const [categoria, setCategoria] = useState("");
  const [famiglia, setFamiglia] = useState("");
  const [peso, setPeso] = useState("0.75");
  const [note, setNote] = useState("");
  const [error, setError] = useState("");

  function submit() {
    setError("");
    if (!pattern.trim()) return setError("Inserisci una regex/pattern");
    try { new RegExp(pattern, "i"); } catch { return setError("Regex non valida"); }
    const w = Math.max(0, Math.min(1, Number(peso)));
    onAdd({ pattern: pattern.trim(), categoria: categoria.trim(), famiglia: famiglia.trim(), peso: Number.isFinite(w) ? w : 0.75, note: note.trim() });
    setPattern(""); setCategoria(""); setFamiglia(""); setPeso("0.75"); setNote("");
  }

  return (
    <div className="stack">
      <div className="field"><div className="label">Regex / Pattern</div>
        <Input value={pattern} onChange={(e) => setPattern(e.target.value)} placeholder="es. pinaca|binaca|inaca" />
      </div>

      <div className="grid2small">
        <div className="field">
          <div className="label">Categoria (testo)</div>
          <Input value={categoria} onChange={(e) => setCategoria(e.target.value)} placeholder="es. SCRA (cannabinoidi sintetici)" />
          {categories?.length ? (<div className="tiny muted">Suggerimenti: {categories.slice(0, 3).join(" • ")}{categories.length > 3 ? " …" : ""}</div>) : null}
        </div>
        <div className="field">
          <div className="label">Famiglia (testo)</div>
          <Input value={famiglia} onChange={(e) => setFamiglia(e.target.value)} placeholder="es. Indazole/Indole-3-carbossammidi" />
        </div>
      </div>

      <div className="grid2small">
        <div className="field"><div className="label">Peso (0–1)</div>
          <Input value={peso} onChange={(e) => setPeso(e.target.value)} placeholder="0.75" />
        </div>
        <div className="field"><div className="label">Note</div>
          <Input value={note} onChange={(e) => setNote(e.target.value)} placeholder="es. cues naming" />
        </div>
      </div>

      {error ? <div className="error">{error}</div> : null}
      <Button onClick={submit}>Aggiungi pattern</Button>
    </div>
  );
}
