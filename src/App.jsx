import { useState, useEffect, useCallback } from "react";

// ── Palette & helpers ──────────────────────────────────────────────────────
const C = {
  bg: "#0A0E1A",
  surface: "#111827",
  card: "#151D2E",
  border: "#1E2D45",
  accent: "#3B82F6",
  accentDim: "#1D4ED8",
  green: "#10B981",
  amber: "#F59E0B",
  red: "#EF4444",
  text: "#F1F5F9",
  muted: "#64748B",
  subtle: "#1E293B",
};

const style = (obj) => obj;

// Parse Hevy CSV
function parseHevy(csv) {
  const lines = csv.trim().split("\n");
  const headers = lines[0].split(",").map(h => h.replace(/"/g, "").trim());
  const rows = lines.slice(1).map(line => {
    const vals = line.match(/(".*?"|[^,]+|(?<=,)(?=,)|(?<=,)$|^(?=,))/g) || line.split(",");
    const obj = {};
    headers.forEach((h, i) => { obj[h] = (vals[i] || "").replace(/"/g, "").trim(); });
    return obj;
  });
  return rows;
}

// Parse Garmin/Strava CSV
function parseGenericCSV(csv) {
  const lines = csv.trim().split("\n");
  const headers = lines[0].split(",").map(h => h.replace(/"/g, "").trim());
  return lines.slice(1).map(line => {
    const vals = [];
    let cur = "", inQ = false;
    for (const c of line) {
      if (c === '"') inQ = !inQ;
      else if (c === "," && !inQ) { vals.push(cur.trim()); cur = ""; }
      else cur += c;
    }
    vals.push(cur.trim());
    const obj = {};
    headers.forEach((h, i) => { obj[h] = (vals[i] || "").replace(/"/g, "").trim(); });
    return obj;
  });
}

// Load SheetJS dynamically
function loadXLSX() {
  return new Promise((resolve, reject) => {
    if (window.XLSX) return resolve(window.XLSX);
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.onload = () => resolve(window.XLSX);
    s.onerror = reject;
    document.head.appendChild(s);
  });
}

// Parse MacroFactor XLSX
async function parseMacroFactor(file) {
  const XLSX = await loadXLSX();
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: "array", cellDates: true });

  const qws = wb.Sheets["Quick Export"];
  const daily = qws ? XLSX.utils.sheet_to_json(qws, { defval: null }) : [];

  const fws = wb.Sheets["Food Log"];
  const foodLog = fws ? XLSX.utils.sheet_to_json(fws, { defval: null }) : [];

  const normalize = rows => rows.map(r => ({
    ...r,
    Date: r.Date instanceof Date
      ? r.Date.toISOString().split("T")[0]
      : String(r.Date || "").split("T")[0]
  }));

  return { daily: normalize(daily), foodLog: normalize(foodLog) };
}


async function storageGet(key) {
  try { const r = await window.storage.get(key); return r ? JSON.parse(r.value) : null; }
  catch { return null; }
}
async function storageSet(key, val) {
  try { await window.storage.set(key, JSON.stringify(val)); } catch {}
}

// ── Main App ───────────────────────────────────────────────────────────────
export default function App() {
  const [tab, setTab] = useState("dashboard");
  const [logs, setLogs] = useState([]);
  const [benchmarks, setBenchmarks] = useState([]);
  const [imports, setImports] = useState({ hevy: [], garmin: [], strava: [], macrofactor: { daily: [], foodLog: [] } });
  const [analysis, setAnalysis] = useState("");
  const [analyzing, setAnalyzing] = useState(false);
  const [logForm, setLogForm] = useState({ date: new Date().toISOString().split("T")[0], weight: "", bf: "", sleep_hrs: "", sleep_q: "", resting_hr: "", fatigue: "", calories: "", protein: "", nutrition_q: "", notes: "" });
  const [benchForm, setBenchForm] = useState({ date: new Date().toISOString().split("T")[0], bench_1rm: "", deadlift_1rm: "", pullups: "", mile_time: "", pushups: "", dead_hang: "", cooper_dist: "", squat_split: "" });
  const [saving, setSaving] = useState(false);
  const [importStatus, setImportStatus] = useState("");
  const [loaded, setLoaded] = useState(false);
  const [backupStatus, setBackupStatus] = useState("");

  useEffect(() => {
    (async () => {
      const l = await storageGet("logs") || [];
      const b = await storageGet("benchmarks") || [];
      const imp = await storageGet("imports") || { hevy: [], garmin: [], strava: [], macrofactor: { daily: [], foodLog: [] } };
      const an = await storageGet("analysis") || "";
      setLogs(l); setBenchmarks(b); setImports(imp); setAnalysis(an);
      setLoaded(true);
    })();
  }, []);

  const saveLog = async () => {
    if (!logForm.date) return;
    setSaving(true);
    const entry = { ...logForm, id: Date.now() };
    const updated = [...logs.filter(l => l.date !== logForm.date), entry].sort((a, b) => b.date.localeCompare(a.date));
    setLogs(updated);
    await storageSet("logs", updated);
    setSaving(false);
    setLogForm(f => ({ ...f, weight: "", bf: "", sleep_hrs: "", sleep_q: "", resting_hr: "", fatigue: "", calories: "", protein: "", nutrition_q: "", notes: "" }));
  };

  const saveBenchmark = async () => {
    if (!benchForm.date) return;
    setSaving(true);
    const entry = { ...benchForm, id: Date.now() };
    const updated = [...benchmarks, entry].sort((a, b) => b.date.localeCompare(a.date));
    setBenchmarks(updated);
    await storageSet("benchmarks", updated);
    setSaving(false);
  };

  const handleFileImport = async (type, file) => {
    setImportStatus(`Parsing ${type}...`);
    let updated;
    try {
      if (type === "macrofactor") {
        const parsed = await parseMacroFactor(file);
        updated = { ...imports, macrofactor: parsed };
        setImports(updated);
        await storageSet("imports", updated);
        setImportStatus(`✓ MacroFactor imported: ${parsed.daily.length} daily summaries, ${parsed.foodLog.length} food log entries`);
      } else {
        const text = await file.text();
        const parsed = type === "hevy" ? parseHevy(text) : parseGenericCSV(text);
        updated = { ...imports, [type]: parsed };
        setImports(updated);
        await storageSet("imports", updated);
        setImportStatus(`✓ ${type} imported: ${parsed.length} rows`);
      }
    } catch (e) {
      setImportStatus(`Error parsing ${type}: ${e.message}`);
      return;
    }
    setTimeout(() => setImportStatus(""), 4000);
  };

  const exportBackup = () => {
    const backup = {
      version: 1,
      exported_at: new Date().toISOString(),
      logs,
      benchmarks,
      imports,
      analysis,
    };
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `peaklab-backup-${new Date().toISOString().split("T")[0]}.json`;
    a.click();
    URL.revokeObjectURL(url);
    setBackupStatus("✓ Backup downloaded");
    setTimeout(() => setBackupStatus(""), 3000);
  };

  const restoreBackup = async (file) => {
    setBackupStatus("Restoring...");
    try {
      const text = await file.text();
      const backup = JSON.parse(text);
      if (!backup.version || !backup.logs) throw new Error("Invalid backup file");
      setLogs(backup.logs || []);
      setBenchmarks(backup.benchmarks || []);
      setImports(backup.imports || { hevy: [], garmin: [], strava: [] });
      setAnalysis(backup.analysis || "");
      await storageSet("logs", backup.logs || []);
      await storageSet("benchmarks", backup.benchmarks || []);
      await storageSet("imports", backup.imports || { hevy: [], garmin: [], strava: [] });
      await storageSet("analysis", backup.analysis || "");
      setBackupStatus(`✓ Restored: ${backup.logs?.length || 0} logs, ${backup.benchmarks?.length || 0} benchmarks, exported ${backup.exported_at?.split("T")[0] || "unknown"}`);
      setTimeout(() => setBackupStatus(""), 5000);
    } catch (e) {
      setBackupStatus(`Error: ${e.message}`);
      setTimeout(() => setBackupStatus(""), 4000);
    }
  };

  const runAnalysis = async () => {
    setAnalyzing(true);
    setAnalysis("");

    const recentLogs = logs.slice(0, 30);
    const recentHevy = imports.hevy.slice(0, 200);
    const recentGarmin = imports.garmin.slice(0, 100);
    const recentStrava = imports.strava.slice(0, 100);

    const recentMacroFactor = (imports.macrofactor?.daily || []).slice(0, 60);

    const prompt = `You are analyzing personal health and fitness data for Max, a 30-year-old in Vancouver.

PROFILE: 6'0", 182 lbs, 12-15% body fat, TDEE ~3300 kcal. Goals: hypertrophy, cut to ~10% bf, maintain sport performance (skiing, surfing, biking). Former Ironman athlete. Has a history of knee issues under heavy squat load. Target nutrition: 2900-3000 kcal/day cut, 190-200g protein.

MANUAL LOGS (most recent first):
${JSON.stringify(recentLogs, null, 2)}

BENCHMARK TEST HISTORY:
${JSON.stringify(benchmarks, null, 2)}

MACROFACTOR NUTRITION DATA (daily summaries, most recent first):
${JSON.stringify(recentMacroFactor, null, 2)}

HEVY LIFTING DATA (sample):
${JSON.stringify(recentHevy, null, 2)}

GARMIN ACTIVITY DATA (sample):
${JSON.stringify(recentGarmin, null, 2)}

STRAVA ACTIVITY DATA (sample):
${JSON.stringify(recentStrava, null, 2)}

Please provide a comprehensive analysis covering:
1. **Body Composition Trend** - weight and bf% direction, pace of change
2. **Training Load & Recovery** - are fatigue and resting HR tracking together? Signs of overtraining or undertraining?
3. **Nutrition Adherence** - is calorie/protein intake supporting the stated goals?
4. **Sleep Quality** - trends and impact on training performance
5. **Strength Progression** - key lift trends from Hevy data
6. **Sport Activity** - frequency and load from Garmin/Strava
7. **Correlations** - what combinations of variables predict better or worse outcomes? (e.g. does sleep quality predict next-day training intensity? Does high sport load reduce gym performance?)
8. **Recommendations** - 3-5 specific, actionable changes based on the data

Be specific, reference actual numbers from the data where possible, and focus on insights that wouldn't be obvious from looking at any single app. If data is sparse or missing, note what would be most valuable to start tracking.`;

    try {
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-20250514",
          max_tokens: 1000,
          messages: [{ role: "user", content: prompt }]
        })
      });
      const data = await res.json();
      const text = data.content?.map(b => b.text || "").join("") || "No response";
      setAnalysis(text);
      await storageSet("analysis", text);
    } catch (e) {
      setAnalysis(`Error: ${e.message}`);
    }
    setAnalyzing(false);
  };

  // ── Latest stats ──
  const latest = logs[0] || {};
  const prev = logs[1] || {};
  const weightDelta = latest.weight && prev.weight ? (parseFloat(latest.weight) - parseFloat(prev.weight)).toFixed(1) : null;
  const latestBench = benchmarks[0] || {};

  if (!loaded) return (
    <div style={{ background: C.bg, minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center" }}>
      <div style={{ color: C.muted, fontFamily: "'DM Mono', monospace", fontSize: 14 }}>Loading...</div>
    </div>
  );

  return (
    <div style={{ background: C.bg, minHeight: "100vh", fontFamily: "'DM Sans', 'Inter', sans-serif", color: C.text }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600;700&family=DM+Mono:wght@400;500&display=swap');
        * { box-sizing: border-box; margin: 0; padding: 0; }
        input, textarea, select { outline: none; }
        input:focus, textarea:focus { border-color: ${C.accent} !important; }
        ::-webkit-scrollbar { width: 4px; } ::-webkit-scrollbar-track { background: ${C.bg}; } ::-webkit-scrollbar-thumb { background: ${C.border}; border-radius: 2px; }
        .tab-btn { background: none; border: none; cursor: pointer; padding: 10px 20px; font-family: inherit; font-size: 13px; font-weight: 500; letter-spacing: 0.04em; transition: all 0.15s; border-bottom: 2px solid transparent; }
        .tab-btn:hover { color: ${C.text}; }
        .stat-card { background: ${C.card}; border: 1px solid ${C.border}; border-radius: 12px; padding: 20px; }
        .input-field { background: ${C.subtle}; border: 1px solid ${C.border}; border-radius: 8px; padding: 10px 14px; color: ${C.text}; font-family: inherit; font-size: 13px; width: 100%; transition: border-color 0.15s; }
        .btn-primary { background: ${C.accent}; border: none; border-radius: 8px; padding: 10px 20px; color: white; font-family: inherit; font-size: 13px; font-weight: 600; cursor: pointer; transition: all 0.15s; }
        .btn-primary:hover { background: ${C.accentDim}; }
        .btn-primary:disabled { opacity: 0.5; cursor: not-allowed; }
        .grid-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
        .grid-3 { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 12px; }
        .section-label { font-size: 10px; font-weight: 600; letter-spacing: 0.1em; text-transform: uppercase; color: ${C.muted}; margin-bottom: 8px; }
        .delta-pos { color: ${C.green}; } .delta-neg { color: ${C.red}; }
        .analysis-body { font-size: 13.5px; line-height: 1.8; color: #CBD5E1; white-space: pre-wrap; }
        .analysis-body strong { color: ${C.text}; }
        .pulse { animation: pulse 1.5s ease-in-out infinite; }
        @keyframes pulse { 0%,100% { opacity: 1; } 50% { opacity: 0.4; } }
        .upload-zone { border: 1.5px dashed ${C.border}; border-radius: 10px; padding: 24px; text-align: center; cursor: pointer; transition: all 0.15s; position: relative; }
        .upload-zone:hover { border-color: ${C.accent}; background: rgba(59,130,246,0.04); }
        .upload-zone input[type=file] { position: absolute; inset: 0; opacity: 0; cursor: pointer; width: 100%; height: 100%; }
        .bench-row { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 8px; padding: 10px 0; border-bottom: 1px solid ${C.border}; font-size: 13px; }
      `}</style>

      {/* Header */}
      <div style={{ background: C.surface, borderBottom: `1px solid ${C.border}`, padding: "0 32px" }}>
        <div style={{ maxWidth: 1100, margin: "0 auto", display: "flex", alignItems: "center", justifyContent: "space-between", height: 64 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
            <div style={{ width: 28, height: 28, background: `linear-gradient(135deg, ${C.accent}, #7C3AED)`, borderRadius: 7 }} />
            <span style={{ fontSize: 15, fontWeight: 700, letterSpacing: "-0.02em" }}>Peak Lab</span>
            <span style={{ fontSize: 11, color: C.muted, fontFamily: "'DM Mono', monospace", marginLeft: 4 }}>health intelligence</span>
          </div>
          <div style={{ display: "flex", gap: 4 }}>
            {["dashboard", "log", "benchmarks", "import", "analysis"].map(t => (
              <button key={t} className="tab-btn" onClick={() => setTab(t)}
                style={{ color: tab === t ? C.text : C.muted, borderBottomColor: tab === t ? C.accent : "transparent" }}>
                {t.charAt(0).toUpperCase() + t.slice(1)}
              </button>
            ))}
          </div>
        </div>
      </div>

      <div style={{ maxWidth: 1100, margin: "0 auto", padding: "32px 32px" }}>

        {/* ── DASHBOARD ── */}
        {tab === "dashboard" && (
          <div>
            <div style={{ marginBottom: 28 }}>
              <h1 style={{ fontSize: 24, fontWeight: 700, letterSpacing: "-0.03em" }}>Overview</h1>
              <p style={{ color: C.muted, fontSize: 13, marginTop: 4 }}>
                {logs.length > 0 ? `Last logged: ${latest.date}` : "No data yet — start by logging your stats or importing data."}
              </p>
            </div>

            {/* Stat cards */}
            <div className="grid-3" style={{ marginBottom: 24 }}>
              {[
                { label: "Body Weight", value: latest.weight ? `${latest.weight} lbs` : "—", delta: weightDelta, unit: "lbs", good: "neg" },
                { label: "Body Fat", value: latest.bf ? `${latest.bf}%` : "—", delta: null },
                { label: "Resting HR", value: latest.resting_hr ? `${latest.resting_hr} bpm` : "—", delta: null },
                { label: "Sleep", value: latest.sleep_hrs ? `${latest.sleep_hrs}h` : "—", sub: latest.sleep_q ? `Quality: ${latest.sleep_q}/10` : null },
                { label: "Fatigue", value: latest.fatigue ? `${latest.fatigue}/10` : "—", sub: "lower is better" },
                { label: "Protein", value: latest.protein ? `${latest.protein}g` : "—", sub: "target: 190–200g" },
              ].map(s => (
                <div key={s.label} className="stat-card">
                  <div className="section-label">{s.label}</div>
                  <div style={{ fontSize: 28, fontWeight: 700, letterSpacing: "-0.03em", marginTop: 4 }}>{s.value}</div>
                  {s.delta && <div className={`${parseFloat(s.delta) < 0 ? (s.good === "neg" ? "delta-pos" : "delta-neg") : (s.good === "neg" ? "delta-neg" : "delta-pos")}`} style={{ fontSize: 12, marginTop: 4 }}>
                    {parseFloat(s.delta) > 0 ? "+" : ""}{s.delta} since last log
                  </div>}
                  {s.sub && <div style={{ color: C.muted, fontSize: 11, marginTop: 4 }}>{s.sub}</div>}
                </div>
              ))}
            </div>

            {/* Recent logs table */}
            {logs.length > 0 && (
              <div className="stat-card" style={{ marginBottom: 24 }}>
                <div className="section-label" style={{ marginBottom: 16 }}>Recent Log History</div>
                <div style={{ overflowX: "auto" }}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                    <thead>
                      <tr style={{ color: C.muted }}>
                        {["Date", "Weight", "BF%", "Sleep", "Fatigue", "Calories", "Protein", "Notes"].map(h => (
                          <td key={h} style={{ padding: "6px 12px", textAlign: "left", fontWeight: 600, letterSpacing: "0.05em", fontSize: 10, textTransform: "uppercase" }}>{h}</td>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {logs.slice(0, 14).map((l, i) => (
                        <tr key={l.id} style={{ borderTop: `1px solid ${C.border}` }}>
                          {[l.date, l.weight ? `${l.weight} lbs` : "—", l.bf ? `${l.bf}%` : "—", l.sleep_hrs ? `${l.sleep_hrs}h (${l.sleep_q || "?"}⁄10)` : "—", l.fatigue ? `${l.fatigue}/10` : "—", l.calories || "—", l.protein ? `${l.protein}g` : "—", l.notes || "—"].map((v, j) => (
                            <td key={j} style={{ padding: "8px 12px", color: j === 0 ? C.muted : C.text }}>{v}</td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* MacroFactor latest nutrition */}
            {(imports.macrofactor?.daily?.length > 0) && (() => {
              const mf = imports.macrofactor.daily[0];
              const proteinPct = mf["Target Protein (g)"] ? Math.round((mf["Protein (g)"] / mf["Target Protein (g)"]) * 100) : null;
              const calPct = mf["Target Calories (kcal)"] ? Math.round((mf["Calories (kcal)"] / mf["Target Calories (kcal)"]) * 100) : null;
              return (
                <div className="stat-card" style={{ marginBottom: 24, borderColor: C.accent + "44" }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
                    <div className="section-label" style={{ marginBottom: 0 }}>MacroFactor — {mf.Date}</div>
                    <button style={{ background: "none", border: "none", color: C.muted, fontSize: 11, cursor: "pointer" }} onClick={() => setTab("import")}>Update →</button>
                  </div>
                  <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12 }}>
                    {[
                      { label: "Calories", val: mf["Calories (kcal)"], target: mf["Target Calories (kcal)"], unit: "kcal", pct: calPct },
                      { label: "Protein", val: mf["Protein (g)"], target: mf["Target Protein (g)"], unit: "g", pct: proteinPct },
                      { label: "Carbs", val: mf["Carbs (g)"], target: mf["Target Carbs (g)"], unit: "g" },
                      { label: "Fat", val: mf["Fat (g)"], target: mf["Target Fat (g)"], unit: "g" },
                    ].map(({ label, val, target, unit, pct }) => (
                      <div key={label} style={{ background: C.subtle, borderRadius: 8, padding: "12px 14px" }}>
                        <div style={{ fontSize: 10, fontWeight: 600, letterSpacing: "0.08em", textTransform: "uppercase", color: C.muted, marginBottom: 6 }}>{label}</div>
                        <div style={{ fontSize: 22, fontWeight: 700, letterSpacing: "-0.02em" }}>{val != null ? Math.round(val) : "—"}<span style={{ fontSize: 11, color: C.muted, marginLeft: 2 }}>{unit}</span></div>
                        {target != null && <div style={{ fontSize: 11, color: C.muted, marginTop: 3 }}>Target: {Math.round(target)}{unit}</div>}
                        {pct != null && <div style={{ fontSize: 11, marginTop: 4, color: pct >= 90 && pct <= 115 ? C.green : pct < 70 ? C.red : C.amber }}>{pct}% of target</div>}
                      </div>
                    ))}
                  </div>
                  {(mf["Trend Weight (lbs)"] || mf["Weight (lbs)"]) && (
                    <div style={{ marginTop: 10, display: "flex", gap: 20, fontSize: 12, color: C.muted }}>
                      {mf["Weight (lbs)"] && <span>Scale: <span style={{ color: C.text, fontWeight: 600 }}>{mf["Weight (lbs)"]} lbs</span></span>}
                      {mf["Trend Weight (lbs)"] && <span>Trend: <span style={{ color: C.text, fontWeight: 600 }}>{mf["Trend Weight (lbs)"]} lbs</span></span>}
                      {mf["Expenditure"] && <span>Expenditure: <span style={{ color: C.text, fontWeight: 600 }}>{Math.round(mf["Expenditure"])} kcal</span></span>}
                    </div>
                  )}
                </div>
              );
            })()}

            {/* Import summary */}
            <div className="grid-3">
              {[
                { label: "Hevy Sessions", count: new Set(imports.hevy.map(r => r.title || r.workout_title)).size, src: "hevy" },
                { label: "Garmin Activities", count: imports.garmin.length, src: "garmin" },
                { label: "Strava Activities", count: imports.strava.length, src: "strava" },
              ].map(s => (
                <div key={s.label} className="stat-card" style={{ cursor: "pointer" }} onClick={() => setTab("import")}>
                  <div className="section-label">{s.label}</div>
                  <div style={{ fontSize: 28, fontWeight: 700, letterSpacing: "-0.03em", marginTop: 4 }}>{s.count > 0 ? s.count : "—"}</div>
                  <div style={{ color: C.muted, fontSize: 11, marginTop: 4 }}>{s.count > 0 ? "rows imported" : "No data — click to import"}</div>
                </div>
              ))}
            </div>

            {/* Last analysis preview */}
            {analysis && (
              <div className="stat-card" style={{ marginTop: 24 }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
                  <div className="section-label">Latest AI Analysis</div>
                  <button className="btn-primary" style={{ fontSize: 11, padding: "6px 14px" }} onClick={() => setTab("analysis")}>View Full →</button>
                </div>
                <div style={{ color: C.muted, fontSize: 13, lineHeight: 1.7, maxHeight: 80, overflow: "hidden", maskImage: "linear-gradient(180deg, black 40%, transparent 100%)" }}>
                  {analysis.substring(0, 300)}...
                </div>
              </div>
            )}
          </div>
        )}

        {/* ── LOG ── */}
        {tab === "log" && (
          <div style={{ maxWidth: 640 }}>
            <h2 style={{ fontSize: 20, fontWeight: 700, marginBottom: 6, letterSpacing: "-0.03em" }}>Daily Log</h2>
            <p style={{ color: C.muted, fontSize: 13, marginBottom: 28 }}>Log today's stats. Previous entries for the same date will be overwritten.</p>

            <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
              <div>
                <div className="section-label">Date</div>
                <input className="input-field" type="date" value={logForm.date} onChange={e => setLogForm(f => ({ ...f, date: e.target.value }))} />
              </div>

              <div>
                <div className="section-label">Body Composition</div>
                <div className="grid-2">
                  <input className="input-field" placeholder="Weight (lbs)" value={logForm.weight} onChange={e => setLogForm(f => ({ ...f, weight: e.target.value }))} />
                  <input className="input-field" placeholder="Body fat %" value={logForm.bf} onChange={e => setLogForm(f => ({ ...f, bf: e.target.value }))} />
                </div>
              </div>

              <div>
                <div className="section-label">Sleep</div>
                <div className="grid-2">
                  <input className="input-field" placeholder="Hours slept" value={logForm.sleep_hrs} onChange={e => setLogForm(f => ({ ...f, sleep_hrs: e.target.value }))} />
                  <input className="input-field" placeholder="Quality (1–10)" value={logForm.sleep_q} onChange={e => setLogForm(f => ({ ...f, sleep_q: e.target.value }))} />
                </div>
              </div>

              <div>
                <div className="section-label">Recovery</div>
                <div className="grid-2">
                  <input className="input-field" placeholder="Resting HR (bpm)" value={logForm.resting_hr} onChange={e => setLogForm(f => ({ ...f, resting_hr: e.target.value }))} />
                  <input className="input-field" placeholder="Fatigue (1–10)" value={logForm.fatigue} onChange={e => setLogForm(f => ({ ...f, fatigue: e.target.value }))} />
                </div>
              </div>

              <div>
                <div className="section-label">Nutrition</div>
                <div className="grid-3">
                  <input className="input-field" placeholder="Calories" value={logForm.calories} onChange={e => setLogForm(f => ({ ...f, calories: e.target.value }))} />
                  <input className="input-field" placeholder="Protein (g)" value={logForm.protein} onChange={e => setLogForm(f => ({ ...f, protein: e.target.value }))} />
                  <input className="input-field" placeholder="Adherence (1–10)" value={logForm.nutrition_q} onChange={e => setLogForm(f => ({ ...f, nutrition_q: e.target.value }))} />
                </div>
              </div>

              <div>
                <div className="section-label">Notes</div>
                <textarea className="input-field" placeholder="Anything notable — sport day, stress, sick, etc." value={logForm.notes} onChange={e => setLogForm(f => ({ ...f, notes: e.target.value }))} style={{ minHeight: 80, resize: "vertical" }} />
              </div>

              <button className="btn-primary" onClick={saveLog} disabled={saving}>
                {saving ? "Saving..." : "Save Log Entry"}
              </button>
            </div>
          </div>
        )}

        {/* ── BENCHMARKS ── */}
        {tab === "benchmarks" && (
          <div>
            <h2 style={{ fontSize: 20, fontWeight: 700, marginBottom: 6, letterSpacing: "-0.03em" }}>Benchmark Tests</h2>
            <p style={{ color: C.muted, fontSize: 13, marginBottom: 28 }}>Log results every 8–10 weeks on a deload week, rested. Same gym, same time of day.</p>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1.5fr", gap: 32 }}>
              <div>
                <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: 20 }}>
                  <div className="section-label" style={{ marginBottom: 16 }}>Log New Test</div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                    <input className="input-field" type="date" value={benchForm.date} onChange={e => setBenchForm(f => ({ ...f, date: e.target.value }))} />
                    {[
                      ["bench_1rm", "Bench 1RM (lbs)"],
                      ["deadlift_1rm", "Trap Bar Deadlift 1RM (lbs)"],
                      ["pullups", "Max Pull Ups (reps)"],
                      ["mile_time", "1 Mile Time (mm:ss)"],
                      ["pushups", "Max Push Ups (reps)"],
                      ["dead_hang", "Dead Hang (seconds)"],
                      ["cooper_dist", "Cooper Test Distance (m)"],
                      ["squat_split", "Bulgarian Split Squat (reps @ weight)"],
                    ].map(([k, ph]) => (
                      <input key={k} className="input-field" placeholder={ph} value={benchForm[k]} onChange={e => setBenchForm(f => ({ ...f, [k]: e.target.value }))} />
                    ))}
                    <button className="btn-primary" onClick={saveBenchmark} disabled={saving}>
                      {saving ? "Saving..." : "Save Results"}
                    </button>
                  </div>
                </div>
              </div>

              <div>
                <div className="section-label" style={{ marginBottom: 16 }}>Reference Standards (182 lbs)</div>
                <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden" }}>
                  <div style={{ display: "grid", gridTemplateColumns: "1.5fr 1fr 1fr", padding: "10px 16px", background: C.subtle, fontSize: 10, fontWeight: 600, letterSpacing: "0.08em", color: C.muted, textTransform: "uppercase" }}>
                    <span>Test</span><span>Good</span><span>Elite</span>
                  </div>
                  {[
                    ["1 Mile Run", "<7:30", "<6:30"],
                    ["Pull Ups", "12+", "20+"],
                    ["Bench 1RM", "185 lbs", "275 lbs"],
                    ["Push Ups", "30+", "50+"],
                    ["Dead Hang", "60 sec", "90+ sec"],
                    ["Trap Bar DL", "365 lbs", "455 lbs"],
                    ["VO2 Max (Cooper)", "44–50", "57+"],
                  ].map(([t, g, e], i) => (
                    <div key={t} style={{ display: "grid", gridTemplateColumns: "1.5fr 1fr 1fr", padding: "10px 16px", borderTop: `1px solid ${C.border}`, fontSize: 13, background: i % 2 === 0 ? "transparent" : C.subtle }}>
                      <span style={{ color: C.muted }}>{t}</span>
                      <span style={{ color: C.green }}>{g}</span>
                      <span style={{ color: C.accent }}>{e}</span>
                    </div>
                  ))}
                </div>

                {benchmarks.length > 0 && (
                  <div style={{ marginTop: 24 }}>
                    <div className="section-label" style={{ marginBottom: 12 }}>Test History</div>
                    <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, overflow: "hidden" }}>
                      {benchmarks.map((b, i) => (
                        <div key={b.id} style={{ padding: "12px 16px", borderTop: i > 0 ? `1px solid ${C.border}` : "none" }}>
                          <div style={{ fontSize: 11, color: C.muted, fontFamily: "'DM Mono', monospace", marginBottom: 6 }}>{b.date}</div>
                          <div style={{ display: "flex", flexWrap: "wrap", gap: "6px 16px" }}>
                            {[
                              ["Bench", b.bench_1rm, "lbs"],
                              ["Deadlift", b.deadlift_1rm, "lbs"],
                              ["Pull Ups", b.pullups, ""],
                              ["Mile", b.mile_time, ""],
                              ["Push Ups", b.pushups, ""],
                              ["Hang", b.dead_hang, "s"],
                              ["Cooper", b.cooper_dist, "m"],
                            ].filter(([, v]) => v).map(([k, v, u]) => (
                              <span key={k} style={{ fontSize: 12 }}>
                                <span style={{ color: C.muted }}>{k}: </span>
                                <span style={{ fontWeight: 600 }}>{v}{u}</span>
                              </span>
                            ))}
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
        )}

        {/* ── IMPORT ── */}
        {tab === "import" && (
          <div style={{ maxWidth: 720 }}>
            <h2 style={{ fontSize: 20, fontWeight: 700, marginBottom: 6, letterSpacing: "-0.03em" }}>Data Import</h2>
            <p style={{ color: C.muted, fontSize: 13, marginBottom: 28 }}>Upload CSV exports from your apps. Data is stored locally and used for AI analysis.</p>

            {importStatus && (
              <div style={{ background: C.subtle, border: `1px solid ${C.border}`, borderRadius: 8, padding: "10px 16px", marginBottom: 20, fontSize: 13, color: C.green }}>
                {importStatus}
              </div>
            )}

            <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
              {[
                { key: "hevy", label: "Hevy (Lifting)", desc: "Export from Hevy app → Profile → Export Workout Data", count: new Set(imports.hevy.map(r => r.title || r.workout_title)).size, accept: ".csv" },
                { key: "garmin", label: "Garmin Connect", desc: "garmin.com/account/datamanagement/export-data → activities.csv", count: imports.garmin.length, accept: ".csv" },
                { key: "strava", label: "Strava", desc: "Settings → My Account → Download or Delete Your Account → activities.csv", count: imports.strava.length, accept: ".csv" },
                { key: "macrofactor", label: "MacroFactor (Nutrition)", desc: "MacroFactor app → Profile → Export Data → Quick Export .xlsx", count: imports.macrofactor?.daily?.length || 0, accept: ".xlsx", countLabel: "days" },
              ].map(({ key, label, desc, count, accept, countLabel }) => (
                <div key={key} className="stat-card">
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 12 }}>
                    <div>
                      <div style={{ fontWeight: 600, fontSize: 14 }}>{label}</div>
                      <div style={{ color: C.muted, fontSize: 12, marginTop: 3 }}>{desc}</div>
                    </div>
                    {count > 0 && <div style={{ background: C.subtle, borderRadius: 6, padding: "4px 10px", fontSize: 11, color: C.green, fontFamily: "'DM Mono', monospace" }}>{count} {countLabel || "rows"}</div>}
                  </div>
                  <div className="upload-zone">
                    <input type="file" accept={accept} onChange={e => e.target.files[0] && handleFileImport(key, e.target.files[0])} />
                    <div style={{ color: C.muted, fontSize: 13 }}>Drop CSV here or click to browse</div>
                    <div style={{ color: C.accent, fontSize: 11, marginTop: 4 }}>
                      {count > 0 ? "Re-upload to refresh data" : "Select file to import"}
                    </div>
                  </div>
                </div>
              ))}
            </div>

            {/* Backup & Restore */}
            <div style={{ marginTop: 32 }}>
              <h3 style={{ fontSize: 15, fontWeight: 600, marginBottom: 6, letterSpacing: "-0.02em" }}>Backup & Restore</h3>
              <p style={{ color: C.muted, fontSize: 13, marginBottom: 16 }}>Export all your data as a JSON file. Re-upload it on any device or browser to restore your full history.</p>

              {backupStatus && (
                <div style={{ background: C.subtle, border: `1px solid ${C.border}`, borderRadius: 8, padding: "10px 16px", marginBottom: 16, fontSize: 13, color: backupStatus.startsWith("Error") ? C.red : C.green }}>
                  {backupStatus}
                </div>
              )}

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div className="stat-card" style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                  <div style={{ fontWeight: 600, fontSize: 14 }}>Export Backup</div>
                  <div style={{ color: C.muted, fontSize: 12 }}>Downloads a .json file with all logs, benchmarks, and imported activity data.</div>
                  <div style={{ color: C.muted, fontSize: 11 }}>
                    {logs.length} logs · {benchmarks.length} benchmarks · {imports.hevy.length + imports.garmin.length + imports.strava.length + (imports.macrofactor?.daily?.length || 0)} activity rows
                  </div>
                  <button className="btn-primary" onClick={exportBackup} style={{ marginTop: 4 }}>
                    Download Backup
                  </button>
                </div>

                <div className="stat-card" style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                  <div style={{ fontWeight: 600, fontSize: 14 }}>Restore from Backup</div>
                  <div style={{ color: C.muted, fontSize: 12 }}>Upload a previously exported .json backup file. This will overwrite all current data.</div>
                  <div style={{ color: C.amber, fontSize: 11 }}>⚠ This replaces existing data</div>
                  <div className="upload-zone" style={{ marginTop: 4, padding: 16 }}>
                    <input type="file" accept=".json" onChange={e => e.target.files[0] && restoreBackup(e.target.files[0])} />
                    <div style={{ color: C.muted, fontSize: 13 }}>Drop .json backup here</div>
                  </div>
                </div>
              </div>
            </div>

            <div style={{ marginTop: 24, background: C.subtle, borderRadius: 10, padding: "16px 20px" }}>
              <div style={{ fontSize: 11, fontWeight: 600, letterSpacing: "0.08em", textTransform: "uppercase", color: C.muted, marginBottom: 8 }}>Privacy Note</div>
              <div style={{ fontSize: 12, color: C.muted, lineHeight: 1.7 }}>All data is stored in your browser and only sent to the AI when you explicitly run an analysis. Nothing is stored on external servers. Export backups regularly to avoid data loss if you clear your browser.</div>
            </div>
          </div>
        )}

        {/* ── ANALYSIS ── */}
        {tab === "analysis" && (
          <div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 28 }}>
              <div>
                <h2 style={{ fontSize: 20, fontWeight: 700, marginBottom: 6, letterSpacing: "-0.03em" }}>AI Analysis</h2>
                <p style={{ color: C.muted, fontSize: 13 }}>
                  {logs.length} manual logs · {imports.hevy.length} Hevy rows · {imports.garmin.length} Garmin rows · {imports.strava.length} Strava rows · {imports.macrofactor?.daily?.length || 0} MacroFactor days
                </p>
              </div>
              <button className="btn-primary" onClick={runAnalysis} disabled={analyzing} style={{ minWidth: 160 }}>
                {analyzing ? <span className="pulse">Analyzing...</span> : "Run Analysis"}
              </button>
            </div>

            {!analysis && !analyzing && (
              <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: 40, textAlign: "center" }}>
                <div style={{ fontSize: 32, marginBottom: 12 }}>🧠</div>
                <div style={{ fontWeight: 600, marginBottom: 8 }}>No analysis yet</div>
                <div style={{ color: C.muted, fontSize: 13, maxWidth: 400, margin: "0 auto" }}>
                  Import your data and log a few entries, then run an analysis to get cross-source insights and correlations.
                </div>
              </div>
            )}

            {analyzing && (
              <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: 40, textAlign: "center" }}>
                <div style={{ fontSize: 13, color: C.muted, marginBottom: 16 }} className="pulse">Analyzing your data across all sources...</div>
                <div style={{ color: C.muted, fontSize: 12 }}>This takes 15–30 seconds</div>
              </div>
            )}

            {analysis && !analyzing && (
              <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: 28 }}>
                <div className="analysis-body"
                  dangerouslySetInnerHTML={{
                    __html: analysis
                      .replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>")
                      .replace(/^##\s+(.+)$/gm, `<div style="color:${C.accent};font-weight:700;font-size:15px;margin-top:24px;margin-bottom:8px;letter-spacing:-0.01em">$1</div>`)
                      .replace(/^#\s+(.+)$/gm, `<div style="color:${C.text};font-weight:700;font-size:17px;margin-top:28px;margin-bottom:10px;letter-spacing:-0.02em">$1</div>`)
                      .replace(/^\d+\.\s+\*\*(.+?)\*\*/gm, `<div style="color:${C.text};font-weight:700;margin-top:20px;margin-bottom:4px">$1</div>`)
                  }}
                />
              </div>
            )}
          </div>
        )}

      </div>
    </div>
  );
}
