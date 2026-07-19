import React, { useState, useMemo, useRef, useCallback } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import _ from "lodash";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer,
  ScatterChart, Scatter, Cell,
} from "recharts";
import {
  Upload, FileSpreadsheet, X, Search, ArrowUp, ArrowDown, ArrowUpDown,
  Sparkles, Grid3x3, Beaker, ChevronLeft, ChevronRight, Copy,
} from "lucide-react";

// ---------- design tokens ----------
const T = {
  bg: "#0c1719",
  surface: "#16262a",
  surface2: "#1c2e33",
  border: "rgba(237,239,233,0.10)",
  borderStrong: "rgba(237,239,233,0.18)",
  ink: "#edefe9",
  muted: "#8fa3a0",
  faint: "#5c6f6c",
  teal: "#5eead4",
  tealDim: "rgba(94,234,212,0.15)",
  amber: "#f5a623",
  amberDim: "rgba(245,166,35,0.15)",
  coral: "#f2665e",
  coralDim: "rgba(242,102,94,0.15)",
  violet: "#b39ddb",
};

// ---------- stats helpers ----------
function quantile(sorted, q) {
  const pos = (sorted.length - 1) * q;
  const base = Math.floor(pos);
  const rest = pos - base;
  if (sorted[base + 1] !== undefined) return sorted[base] + rest * (sorted[base + 1] - sorted[base]);
  return sorted[base];
}

function numericStats(values) {
  const nums = values.filter((v) => typeof v === "number" && !isNaN(v)).sort((a, b) => a - b);
  const n = nums.length;
  if (n === 0) return null;
  const sum = nums.reduce((a, b) => a + b, 0);
  const mean = sum / n;
  const variance = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / n;
  const std = Math.sqrt(variance);
  const median = n % 2 === 0 ? (nums[n / 2 - 1] + nums[n / 2]) / 2 : nums[(n - 1) / 2];
  return { count: n, mean, median, std, min: nums[0], max: nums[n - 1], q1: quantile(nums, 0.25), q3: quantile(nums, 0.75) };
}

function categoricalStats(values) {
  const nonNull = values.filter((v) => v !== null && v !== undefined && v !== "");
  const counts = _.countBy(nonNull);
  const entries = Object.entries(counts).sort((a, b) => b[1] - a[1]);
  return {
    count: nonNull.length,
    unique: entries.length,
    top: entries[0] ? entries[0][0] : "—",
    topCount: entries[0] ? entries[0][1] : 0,
    entries,
  };
}

function pearson(xs, ys) {
  const n = xs.length;
  if (n < 2) return null;
  const mx = _.mean(xs), my = _.mean(ys);
  let num = 0, dx = 0, dy = 0;
  for (let i = 0; i < n; i++) {
    num += (xs[i] - mx) * (ys[i] - my);
    dx += (xs[i] - mx) ** 2;
    dy += (ys[i] - my) ** 2;
  }
  const denom = Math.sqrt(dx * dy);
  return denom === 0 ? null : num / denom;
}

function detectType(values) {
  const nonNull = values.filter((v) => v !== null && v !== undefined && v !== "");
  if (nonNull.length === 0) return "categorical";
  const numericCount = nonNull.filter((v) => typeof v === "number" && !isNaN(v)).length;
  if (numericCount / nonNull.length > 0.85) return "numeric";
  const dateCount = nonNull.filter((v) => typeof v === "string" && /\d{4}-\d{1,2}-\d{1,2}|\d{1,2}\/\d{1,2}\/\d{2,4}/.test(v) && !isNaN(Date.parse(v))).length;
  if (dateCount / nonNull.length > 0.85) return "date";
  return "categorical";
}

function histogramBins(nums, binCount = 10) {
  if (nums.length === 0) return [];
  const min = Math.min(...nums), max = Math.max(...nums);
  if (min === max) return [{ bin: String(min), count: nums.length }];
  const width = (max - min) / binCount;
  const bins = Array.from({ length: binCount }, (_, i) => ({
    lo: min + i * width,
    hi: min + (i + 1) * width,
    count: 0,
  }));
  nums.forEach((v) => {
    let idx = Math.floor((v - min) / width);
    if (idx >= binCount) idx = binCount - 1;
    if (idx < 0) idx = 0;
    bins[idx].count++;
  });
  return bins.map((b) => ({ bin: `${fmtShort(b.lo)}–${fmtShort(b.hi)}`, count: b.count }));
}

function fmtShort(n) {
  if (Math.abs(n) >= 1000) return (n / 1000).toFixed(1) + "k";
  if (Number.isInteger(n)) return String(n);
  return n.toFixed(1);
}

function fmtNum(n, d = 2) {
  if (n === null || n === undefined || isNaN(n)) return "—";
  if (Math.abs(n) >= 1000) return n.toLocaleString(undefined, { maximumFractionDigits: d });
  return Number(n.toFixed(d)).toString();
}

// ---------- sample dataset ----------
function makeSampleData() {
  const regions = ["North", "South", "East", "West"];
  const categories = ["Electronics", "Home", "Apparel", "Toys", "Sports"];
  const rows = [];
  let seed = 42;
  const rnd = () => { seed = (seed * 9301 + 49297) % 233280; return seed / 233280; };
  for (let i = 0; i < 180; i++) {
    const region = regions[Math.floor(rnd() * regions.length)];
    const category = categories[Math.floor(rnd() * categories.length)];
    const units = Math.round(5 + rnd() * 120);
    const price = Math.round((10 + rnd() * 90) * 100) / 100;
    const revenue = Math.round(units * price * 100) / 100;
    const rating = Math.round((2.5 + rnd() * 2.5) * 10) / 10;
    const day = 1 + Math.floor(rnd() * 27);
    const month = 1 + Math.floor(rnd() * 6);
    rows.push({
      Date: `2026-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`,
      Region: region,
      Category: category,
      UnitsSold: units,
      UnitPrice: price,
      Revenue: revenue,
      Rating: rating,
      Returned: rnd() > 0.88 ? "Yes" : "No",
    });
  }
  // seed in a few exact duplicate rows so the drill-down has something to show
  rows.push({ ...rows[10] });
  rows.push({ ...rows[10] });
  rows.push({ ...rows[47] });
  return rows;
}

// ---------- small UI atoms ----------
function CornerTicks() {
  const s = { position: "absolute", width: 7, height: 7, borderColor: T.faint, opacity: 0.6 };
  return (
    <>
      <span style={{ ...s, top: 6, left: 6, borderTop: "1px solid", borderLeft: "1px solid" }} />
      <span style={{ ...s, top: 6, right: 6, borderTop: "1px solid", borderRight: "1px solid" }} />
      <span style={{ ...s, bottom: 6, left: 6, borderBottom: "1px solid", borderLeft: "1px solid" }} />
      <span style={{ ...s, bottom: 6, right: 6, borderBottom: "1px solid", borderRight: "1px solid" }} />
    </>
  );
}

function StatCard({ label, value, sub, accent, onClick, clickable }) {
  const [hover, setHover] = useState(false);
  return (
    <div
      onClick={onClick}
      onMouseEnter={() => clickable && setHover(true)}
      onMouseLeave={() => setHover(false)}
      style={{
        position: "relative", background: hover ? T.surface2 : T.surface,
        border: `1px solid ${hover ? T.borderStrong : T.border}`,
        borderRadius: 4, padding: "16px 14px", minWidth: 0,
        cursor: clickable ? "pointer" : "default",
        transition: "background 0.15s, border-color 0.15s",
      }}
    >
      <CornerTicks />
      <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 10, letterSpacing: "0.08em", textTransform: "uppercase", color: T.muted, marginBottom: 8, display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        {label}
        {clickable && <Copy size={11} color={T.faint} />}
      </div>
      <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 24, fontWeight: 600, color: accent || T.ink, lineHeight: 1 }}>{value}</div>
      {sub && <div style={{ fontSize: 11, color: T.faint, marginTop: 6 }}>{sub}</div>}
    </div>
  );
}

function TypeBadge({ type }) {
  const map = {
    numeric: { c: T.teal, bg: T.tealDim, label: "NUM" },
    categorical: { c: T.amber, bg: T.amberDim, label: "CAT" },
    date: { c: T.violet, bg: "rgba(179,157,219,0.15)", label: "DATE" },
  };
  const m = map[type] || map.categorical;
  return (
    <span style={{
      fontFamily: "'IBM Plex Mono', monospace", fontSize: 9.5, padding: "2px 6px", borderRadius: 3,
      color: m.c, background: m.bg, letterSpacing: "0.05em", fontWeight: 600, whiteSpace: "nowrap",
    }}>{m.label}</span>
  );
}

function Panel({ title, eyebrow, children, right }) {
  return (
    <div style={{ background: T.surface, border: `1px solid ${T.border}`, borderRadius: 4, padding: 18, position: "relative" }}>
      <div style={{ display: "flex", alignItems: "baseline", justifyContent: "space-between", marginBottom: 14, gap: 12, flexWrap: "wrap" }}>
        <div>
          {eyebrow && <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase", color: T.faint, marginBottom: 3 }}>{eyebrow}</div>}
          <div style={{ fontFamily: "'Fraunces', serif", fontSize: 17, color: T.ink, fontWeight: 500 }}>{title}</div>
        </div>
        {right}
      </div>
      {children}
    </div>
  );
}

function Select({ value, onChange, options, placeholder }) {
  return (
    <select value={value || ""} onChange={(e) => onChange(e.target.value)} style={{
      background: T.surface2, color: T.ink, border: `1px solid ${T.borderStrong}`, borderRadius: 4,
      padding: "6px 10px", fontSize: 12.5, fontFamily: "'IBM Plex Mono', monospace", outline: "none", cursor: "pointer",
    }}>
      {placeholder && <option value="">{placeholder}</option>}
      {options.map((o) => <option key={o} value={o}>{o}</option>)}
    </select>
  );
}

const tooltipStyle = { background: T.surface2, border: `1px solid ${T.borderStrong}`, borderRadius: 4, fontSize: 12, fontFamily: "'IBM Plex Mono', monospace", color: T.ink };

// ---------- duplicates modal ----------
function DuplicatesModal({ columns, groups, onClose }) {
  return (
    <div
      onClick={onClose}
      style={{
        position: "fixed", inset: 0, background: "rgba(5,10,11,0.72)", backdropFilter: "blur(2px)",
        display: "flex", alignItems: "center", justifyContent: "center", zIndex: 50, padding: 24,
      }}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{
          background: T.surface, border: `1px solid ${T.borderStrong}`, borderRadius: 6,
          width: "min(880px, 100%)", maxHeight: "80vh", display: "flex", flexDirection: "column",
          boxShadow: "0 24px 60px rgba(0,0,0,0.45)",
        }}
      >
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "16px 20px", borderBottom: `1px solid ${T.border}` }}>
          <div>
            <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase", color: T.faint, marginBottom: 3 }}>
              {groups.length} duplicate set{groups.length === 1 ? "" : "s"}
            </div>
            <div style={{ fontFamily: "'Fraunces', serif", fontSize: 19, color: T.ink }}>Duplicate rows</div>
          </div>
          <button onClick={onClose} style={{ background: "transparent", border: "none", cursor: "pointer", color: T.muted, padding: 6 }}>
            <X size={18} />
          </button>
        </div>
        <div style={{ overflow: "auto", padding: "10px 20px 20px" }}>
          {groups.map((g, gi) => (
            <div key={gi} style={{ marginBottom: 18 }}>
              <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 10.5, color: T.amber, margin: "10px 0 6px" }}>
                SET {gi + 1} · appears {g.rows.length}× · row index {g.indices.join(", ")}
              </div>
              <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontFamily: "'IBM Plex Mono', monospace", fontSize: 11.5 }}>
                  <thead>
                    <tr>
                      {columns.map((c) => (
                        <th key={c} style={{ textAlign: "left", padding: "4px 8px", borderBottom: `1px solid ${T.border}`, color: T.faint, fontSize: 9.5, textTransform: "uppercase", letterSpacing: "0.05em", whiteSpace: "nowrap" }}>{c}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {g.rows.map((row, ri) => (
                      <tr key={ri}>
                        {columns.map((c) => (
                          <td key={c} style={{ padding: "5px 8px", borderBottom: `1px solid ${T.border}`, color: T.muted, whiteSpace: "nowrap" }}>
                            {row[c] === null || row[c] === undefined || row[c] === "" ? <span style={{ color: T.faint }}>—</span> : String(row[c])}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

// ---------- main component ----------
export default function DataDashboard() {
  const [rawData, setRawData] = useState(null);
  const [columns, setColumns] = useState([]);
  const [columnTypes, setColumnTypes] = useState({});
  const [fileName, setFileName] = useState("");
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const [dragOver, setDragOver] = useState(false);
  const [showDuplicates, setShowDuplicates] = useState(false);

  const [histCol, setHistCol] = useState("");
  const [barCol, setBarCol] = useState("");
  const [scatterX, setScatterX] = useState("");
  const [scatterY, setScatterY] = useState("");

  const [search, setSearch] = useState("");
  const [sortConfig, setSortConfig] = useState(null);
  const [page, setPage] = useState(0);
  const pageSize = 8;

  const fileInputRef = useRef(null);

  const loadDataset = useCallback((data, name) => {
    const cols = Object.keys(data[0] || {});
    const types = {};
    cols.forEach((c) => { types[c] = detectType(data.map((r) => r[c])); });
    const numericCols = cols.filter((c) => types[c] === "numeric");
    const catCols = cols.filter((c) => types[c] === "categorical");
    setRawData(data);
    setColumns(cols);
    setColumnTypes(types);
    setFileName(name);
    setHistCol(numericCols[0] || "");
    setBarCol(catCols[0] || "");
    setScatterX(numericCols[0] || "");
    setScatterY(numericCols[1] || numericCols[0] || "");
    setSearch(""); setSortConfig(null); setPage(0); setError(null); setShowDuplicates(false);
  }, []);

  const handleFile = useCallback(async (file) => {
    if (!file) return;
    setError(null); setLoading(true);
    try {
      const name = file.name.toLowerCase();
      let parsed;
      if (name.endsWith(".csv")) {
        const text = await file.text();
        const result = Papa.parse(text, { header: true, dynamicTyping: true, skipEmptyLines: true });
        parsed = result.data;
      } else if (name.endsWith(".xlsx") || name.endsWith(".xls")) {
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        parsed = XLSX.utils.sheet_to_json(sheet, { defval: null });
      } else {
        throw new Error("Unsupported file type. Upload a .csv, .xlsx, or .xls file.");
      }
      if (!parsed || parsed.length === 0) throw new Error("No rows found in that file.");
      loadDataset(parsed, file.name);
    } catch (e) {
      setError(e.message || "Couldn't read that file.");
    } finally {
      setLoading(false);
    }
  }, [loadDataset]);

  // ---- derived analytics ----
  const numericCols = useMemo(() => columns.filter((c) => columnTypes[c] === "numeric"), [columns, columnTypes]);
  const categoricalCols = useMemo(() => columns.filter((c) => columnTypes[c] === "categorical"), [columns, columnTypes]);

  const colStats = useMemo(() => {
    if (!rawData) return {};
    const out = {};
    columns.forEach((c) => {
      const values = rawData.map((r) => r[c]);
      const missing = values.filter((v) => v === null || v === undefined || v === "").length;
      if (columnTypes[c] === "numeric") {
        out[c] = { type: "numeric", missing, ...numericStats(values) };
      } else {
        out[c] = { type: columnTypes[c], missing, ...categoricalStats(values) };
      }
    });
    return out;
  }, [rawData, columns, columnTypes]);

  // groups of rows that are exact duplicates of each other (2+ occurrences)
  const duplicateGroups = useMemo(() => {
    if (!rawData) return [];
    const map = new Map();
    rawData.forEach((row, idx) => {
      const key = JSON.stringify(row);
      if (!map.has(key)) map.set(key, { rows: [], indices: [] });
      map.get(key).rows.push(row);
      map.get(key).indices.push(idx);
    });
    return [...map.values()].filter((g) => g.rows.length > 1);
  }, [rawData]);

  const duplicateRowCount = useMemo(
    () => duplicateGroups.reduce((acc, g) => acc + (g.rows.length - 1), 0),
    [duplicateGroups]
  );

  const kpis = useMemo(() => {
    if (!rawData) return null;
    const totalCells = rawData.length * columns.length;
    const missingCells = columns.reduce((acc, c) => acc + (colStats[c]?.missing || 0), 0);
    return {
      rows: rawData.length,
      cols: columns.length,
      missingPct: totalCells ? (missingCells / totalCells) * 100 : 0,
      dupes: duplicateRowCount,
      numericCount: numericCols.length,
      catCount: categoricalCols.length,
    };
  }, [rawData, columns, colStats, numericCols, categoricalCols, duplicateRowCount]);

  const correlationPairs = useMemo(() => {
    if (numericCols.length < 2 || !rawData) return [];
    const pairs = [];
    for (let i = 0; i < numericCols.length; i++) {
      for (let j = i + 1; j < numericCols.length; j++) {
        const a = numericCols[i], b = numericCols[j];
        const xs = [], ys = [];
        rawData.forEach((r) => {
          if (typeof r[a] === "number" && typeof r[b] === "number") { xs.push(r[a]); ys.push(r[b]); }
        });
        const r = pearson(xs, ys);
        if (r !== null) pairs.push({ a, b, r });
      }
    }
    return pairs;
  }, [rawData, numericCols]);

  const insight = useMemo(() => {
    if (!kpis) return null;
    const parts = [];
    if (correlationPairs.length) {
      const top = _.maxBy(correlationPairs, (p) => Math.abs(p.r));
      if (top && Math.abs(top.r) > 0.3) {
        parts.push(`Strongest relationship: ${top.a} × ${top.b} (r = ${fmtNum(top.r, 2)}).`);
      }
    }
    const worstMissing = _.maxBy(columns, (c) => colStats[c]?.missing || 0);
    if (worstMissing && colStats[worstMissing]?.missing > 0) {
      const pct = (colStats[worstMissing].missing / kpis.rows) * 100;
      if (pct > 5) parts.push(`${worstMissing} has the most gaps — ${fmtNum(pct, 0)}% missing.`);
    }
    if (kpis.dupes > 0) parts.push(`${kpis.dupes} duplicate row${kpis.dupes === 1 ? "" : "s"} detected — click the stat card to view them.`);
    return parts.length ? parts.join(" ") : "No strong correlations or data quality flags found — looks clean.";
  }, [kpis, correlationPairs, columns, colStats]);

  const histData = useMemo(() => {
    if (!rawData || !histCol) return [];
    const nums = rawData.map((r) => r[histCol]).filter((v) => typeof v === "number" && !isNaN(v));
    return histogramBins(nums, 10);
  }, [rawData, histCol]);

  const barData = useMemo(() => {
    if (!rawData || !barCol) return [];
    const stats = colStats[barCol];
    if (!stats) return [];
    return stats.entries.slice(0, 8).map(([name, count]) => ({ name, count }));
  }, [colStats, barCol]);

  const scatterData = useMemo(() => {
    if (!rawData || !scatterX || !scatterY) return [];
    return rawData
      .filter((r) => typeof r[scatterX] === "number" && typeof r[scatterY] === "number")
      .map((r) => ({ x: r[scatterX], y: r[scatterY] }));
  }, [rawData, scatterX, scatterY]);

  const scatterR = useMemo(() => {
    if (!scatterData.length) return null;
    return pearson(scatterData.map((d) => d.x), scatterData.map((d) => d.y));
  }, [scatterData]);

  // ---- table ----
  const filteredRows = useMemo(() => {
    if (!rawData) return [];
    let rows = rawData;
    if (search.trim()) {
      const q = search.toLowerCase();
      rows = rows.filter((r) => columns.some((c) => String(r[c] ?? "").toLowerCase().includes(q)));
    }
    if (sortConfig) {
      rows = [...rows].sort((a, b) => {
        const va = a[sortConfig.key], vb = b[sortConfig.key];
        if (va === vb) return 0;
        if (va === null || va === undefined) return 1;
        if (vb === null || vb === undefined) return -1;
        const cmp = typeof va === "number" && typeof vb === "number" ? va - vb : String(va).localeCompare(String(vb));
        return sortConfig.dir === "asc" ? cmp : -cmp;
      });
    }
    return rows;
  }, [rawData, search, sortConfig, columns]);

  const pageCount = Math.max(1, Math.ceil(filteredRows.length / pageSize));
  const pageRows = filteredRows.slice(page * pageSize, page * pageSize + pageSize);

  const toggleSort = (key) => {
    setPage(0);
    setSortConfig((prev) => {
      if (!prev || prev.key !== key) return { key, dir: "asc" };
      if (prev.dir === "asc") return { key, dir: "desc" };
      return null;
    });
  };

  // ---- correlation heatmap grid (cap at 7 cols) ----
  const heatCols = numericCols.slice(0, 7);
  const heatMap = useMemo(() => {
    const m = {};
    heatCols.forEach((a) => {
      m[a] = {};
      heatCols.forEach((b) => {
        if (a === b) { m[a][b] = 1; return; }
        const found = correlationPairs.find((p) => (p.a === a && p.b === b) || (p.a === b && p.b === a));
        m[a][b] = found ? found.r : null;
      });
    });
    return m;
  }, [heatCols, correlationPairs]);

  const heatColor = (r) => {
    if (r === null) return T.surface2;
    const mag = Math.min(Math.abs(r), 1);
    return r >= 0 ? `rgba(94,234,212,${0.12 + mag * 0.55})` : `rgba(242,102,94,${0.12 + mag * 0.55})`;
  };

  return (
    <div style={{ position: "relative", minHeight: "100vh", background: T.bg, overflow: "hidden" }}>
      {/* ambient background: soft glows + graph-paper grid */}
      <div style={{
        position: "absolute", inset: 0, pointerEvents: "none",
        background:
          "radial-gradient(600px 500px at 8% 0%, rgba(94,234,212,0.10), transparent 60%)," +
          "radial-gradient(700px 550px at 100% 30%, rgba(245,166,35,0.07), transparent 60%)," +
          "radial-gradient(900px 700px at 50% 120%, rgba(179,157,219,0.06), transparent 60%)",
      }} />
      <div style={{
        position: "absolute", inset: 0, pointerEvents: "none",
        backgroundImage:
          "linear-gradient(rgba(237,239,233,0.035) 1px, transparent 1px), linear-gradient(90deg, rgba(237,239,233,0.035) 1px, transparent 1px)",
        backgroundSize: "26px 26px",
        maskImage: "radial-gradient(1200px 900px at 50% 0%, black 40%, transparent 95%)",
        WebkitMaskImage: "radial-gradient(1200px 900px at 50% 0%, black 40%, transparent 95%)",
      }} />

      <div style={{ position: "relative", fontFamily: "'Inter', sans-serif", color: T.ink, maxWidth: 1180, margin: "0 auto", padding: "28px 24px 60px" }}>
        {/* header */}
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-end", flexWrap: "wrap", gap: 16, marginBottom: 26, borderBottom: `1px solid ${T.border}`, paddingBottom: 18 }}>
          <div>
            <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 11, letterSpacing: "0.15em", color: T.teal, textTransform: "uppercase", marginBottom: 6 }}>
              Statistical field notebook
            </div>
            <div style={{ fontFamily: "'Fraunces', serif", fontSize: 32, fontWeight: 500 }}>Dataset Dashboard</div>
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            {fileName && (
              <div style={{ display: "flex", alignItems: "center", gap: 6, fontFamily: "'IBM Plex Mono', monospace", fontSize: 12, color: T.muted, background: T.surface, border: `1px solid ${T.border}`, borderRadius: 4, padding: "6px 10px" }}>
                <FileSpreadsheet size={13} color={T.teal} />
                {fileName}
                <X size={13} style={{ cursor: "pointer", marginLeft: 4 }} onClick={() => { setRawData(null); setColumns([]); setFileName(""); }} />
              </div>
            )}
            <button onClick={() => fileInputRef.current?.click()} style={{
              display: "flex", alignItems: "center", gap: 7, background: T.teal, color: "#0a1513",
              border: "none", borderRadius: 4, padding: "9px 16px", fontSize: 12.5, fontWeight: 600, cursor: "pointer",
            }}>
              <Upload size={14} /> Upload file
            </button>
            <input ref={fileInputRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }}
              onChange={(e) => handleFile(e.target.files?.[0])} />
          </div>
        </div>

        {error && (
          <div style={{ background: T.coralDim, border: `1px solid ${T.coral}`, color: T.coral, borderRadius: 4, padding: "10px 14px", fontSize: 13, marginBottom: 20 }}>
            {error}
          </div>
        )}

        {!rawData && !loading && (
          <div
            onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => { e.preventDefault(); setDragOver(false); handleFile(e.dataTransfer.files?.[0]); }}
            style={{
              border: `1.5px dashed ${dragOver ? T.teal : T.borderStrong}`, borderRadius: 6,
              padding: "70px 30px", textAlign: "center", background: dragOver ? "rgba(94,234,212,0.04)" : T.surface,
            }}
          >
            <Upload size={30} color={T.faint} style={{ marginBottom: 16 }} />
            <div style={{ fontFamily: "'Fraunces', serif", fontSize: 22, marginBottom: 8 }}>Drop a CSV or Excel file</div>
            <div style={{ color: T.muted, fontSize: 13.5, marginBottom: 24 }}>
              Get row counts, column statistics, distributions and correlations — instantly, in your browser.
            </div>
            <div style={{ display: "flex", gap: 10, justifyContent: "center", flexWrap: "wrap" }}>
              <button onClick={() => fileInputRef.current?.click()} style={{
                display: "flex", alignItems: "center", gap: 7, background: T.teal, color: "#0a1513",
                border: "none", borderRadius: 4, padding: "10px 18px", fontSize: 13, fontWeight: 600, cursor: "pointer",
              }}><Upload size={14} /> Choose file</button>
              <button onClick={() => loadDataset(makeSampleData(), "sample_sales_data.csv")} style={{
                display: "flex", alignItems: "center", gap: 7, background: "transparent", color: T.ink,
                border: `1px solid ${T.borderStrong}`, borderRadius: 4, padding: "10px 18px", fontSize: 13, fontWeight: 500, cursor: "pointer",
              }}><Beaker size={14} /> Try sample data</button>
            </div>
          </div>
        )}

        {loading && <div style={{ color: T.muted, fontFamily: "'IBM Plex Mono', monospace", fontSize: 13, padding: 40, textAlign: "center" }}>Reading file…</div>}

        {rawData && kpis && (
          <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
            {/* KPI strip */}
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(140px, 1fr))", gap: 12 }}>
              <StatCard label="Rows" value={kpis.rows.toLocaleString()} />
              <StatCard label="Columns" value={kpis.cols} sub={`${kpis.numericCount} num · ${kpis.catCount} cat`} />
              <StatCard label="Missing cells" value={`${fmtNum(kpis.missingPct, 1)}%`} accent={kpis.missingPct > 5 ? T.coral : T.ink} />
              <StatCard
                label="Duplicate rows"
                value={kpis.dupes}
                accent={kpis.dupes > 0 ? T.amber : T.ink}
                sub={kpis.dupes > 0 ? "click to view" : undefined}
                clickable={kpis.dupes > 0}
                onClick={() => kpis.dupes > 0 && setShowDuplicates(true)}
              />
              <StatCard label="Numeric cols" value={kpis.numericCount} accent={T.teal} />
              <StatCard label="Categorical cols" value={kpis.catCount} accent={T.amber} />
            </div>

            {/* insight callout */}
            <div style={{
              display: "flex", gap: 12, alignItems: "flex-start", background: T.surface2,
              border: `1px dashed ${T.borderStrong}`, borderRadius: 4, padding: "13px 16px",
            }}>
              <Sparkles size={15} color={T.teal} style={{ flexShrink: 0, marginTop: 2 }} />
              <div style={{ fontSize: 13, color: T.ink, lineHeight: 1.5 }}>
                <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 10, color: T.faint, letterSpacing: "0.08em", marginRight: 8 }}>FIELD NOTE</span>
                {insight}
              </div>
            </div>

            {/* charts row */}
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
              <Panel eyebrow="Distribution" title="Histogram" right={
                numericCols.length > 0 && <Select value={histCol} onChange={setHistCol} options={numericCols} />
              }>
                {histData.length ? (
                  <ResponsiveContainer width="100%" height={220}>
                    <BarChart data={histData} margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
                      <CartesianGrid stroke={T.border} vertical={false} />
                      <XAxis dataKey="bin" tick={{ fill: T.muted, fontSize: 10 }} axisLine={{ stroke: T.border }} tickLine={false} />
                      <YAxis tick={{ fill: T.muted, fontSize: 10 }} axisLine={{ stroke: T.border }} tickLine={false} />
                      <Tooltip contentStyle={tooltipStyle} cursor={{ fill: "rgba(255,255,255,0.03)" }} />
                      <Bar dataKey="count" fill={T.teal} radius={[3, 3, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                ) : <EmptyChart text="No numeric columns available." />}
              </Panel>

              <Panel eyebrow="Frequency" title="Top categories" right={
                categoricalCols.length > 0 && <Select value={barCol} onChange={setBarCol} options={categoricalCols} />
              }>
                {barData.length ? (
                  <ResponsiveContainer width="100%" height={220}>
                    <BarChart data={barData} layout="vertical" margin={{ top: 4, right: 16, left: 8, bottom: 0 }}>
                      <CartesianGrid stroke={T.border} horizontal={false} />
                      <XAxis type="number" tick={{ fill: T.muted, fontSize: 10 }} axisLine={{ stroke: T.border }} tickLine={false} />
                      <YAxis type="category" dataKey="name" tick={{ fill: T.muted, fontSize: 10.5 }} axisLine={{ stroke: T.border }} tickLine={false} width={80} />
                      <Tooltip contentStyle={tooltipStyle} cursor={{ fill: "rgba(255,255,255,0.03)" }} />
                      <Bar dataKey="count" fill={T.amber} radius={[0, 3, 3, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                ) : <EmptyChart text="No categorical columns available." />}
              </Panel>
            </div>

            {/* correlation + scatter */}
            <div style={{ display: "grid", gridTemplateColumns: "0.85fr 1.15fr", gap: 16 }}>
              <Panel eyebrow={`${heatCols.length} of ${numericCols.length} numeric cols`} title="Correlation matrix">
                {heatCols.length >= 2 ? (
                  <div style={{ overflowX: "auto" }}>
                    <div style={{ display: "grid", gridTemplateColumns: `90px repeat(${heatCols.length}, 40px)`, gap: 3 }}>
                      <div />
                      {heatCols.map((c) => (
                        <div key={c} style={{ fontSize: 9, color: T.faint, textAlign: "center", writingMode: "vertical-rl", transform: "rotate(180deg)", fontFamily: "'IBM Plex Mono', monospace" }}>{c.slice(0, 10)}</div>
                      ))}
                      {heatCols.map((rowC) => (
                        <React.Fragment key={rowC}>
                          <div style={{ fontSize: 10, color: T.muted, fontFamily: "'IBM Plex Mono', monospace", display: "flex", alignItems: "center", paddingRight: 6, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{rowC.slice(0, 12)}</div>
                          {heatCols.map((colC) => {
                            const r = heatMap[rowC][colC];
                            return (
                              <div key={colC} title={`${rowC} × ${colC}: ${r === null ? "n/a" : fmtNum(r, 2)}`} style={{
                                background: heatColor(r), height: 32, display: "flex", alignItems: "center", justifyContent: "center",
                                fontSize: 9, color: T.ink, fontFamily: "'IBM Plex Mono', monospace", borderRadius: 2,
                              }}>{r === null ? "" : fmtNum(r, 1)}</div>
                            );
                          })}
                        </React.Fragment>
                      ))}
                    </div>
                  </div>
                ) : <EmptyChart text="Need at least 2 numeric columns." />}
              </Panel>

              <Panel eyebrow={scatterR !== null ? `r = ${fmtNum(scatterR, 3)}` : "Relationship"} title="Scatter plot" right={
                numericCols.length > 1 && (
                  <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                    <Select value={scatterX} onChange={setScatterX} options={numericCols} />
                    <span style={{ color: T.faint, fontSize: 11 }}>×</span>
                    <Select value={scatterY} onChange={setScatterY} options={numericCols} />
                  </div>
                )
              }>
                {scatterData.length ? (
                  <ResponsiveContainer width="100%" height={220}>
                    <ScatterChart margin={{ top: 4, right: 12, left: -12, bottom: 0 }}>
                      <CartesianGrid stroke={T.border} />
                      <XAxis type="number" dataKey="x" name={scatterX} tick={{ fill: T.muted, fontSize: 10 }} axisLine={{ stroke: T.border }} tickLine={false} />
                      <YAxis type="number" dataKey="y" name={scatterY} tick={{ fill: T.muted, fontSize: 10 }} axisLine={{ stroke: T.border }} tickLine={false} />
                      <Tooltip contentStyle={tooltipStyle} cursor={{ strokeDasharray: "3 3", stroke: T.borderStrong }} />
                      <Scatter data={scatterData} fill={T.violet}>
                        {scatterData.map((_, i) => <Cell key={i} fillOpacity={0.65} />)}
                      </Scatter>
                    </ScatterChart>
                  </ResponsiveContainer>
                ) : <EmptyChart text="Need at least 2 numeric columns." />}
              </Panel>
            </div>

            {/* column statistics */}
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
              <Panel eyebrow={`${numericCols.length} columns`} title="Numeric summary">
                {numericCols.length ? (
                  <div style={{ overflowX: "auto" }}>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontFamily: "'IBM Plex Mono', monospace", fontSize: 11.5 }}>
                      <thead>
                        <tr>
                          {["Column", "Mean", "Median", "Std", "Min", "Max", "Miss"].map((h) => (
                            <th key={h} style={{ textAlign: h === "Column" ? "left" : "right", color: T.faint, fontWeight: 500, padding: "4px 6px", borderBottom: `1px solid ${T.border}`, fontSize: 9.5, textTransform: "uppercase", letterSpacing: "0.05em" }}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {numericCols.map((c) => {
                          const s = colStats[c];
                          return (
                            <tr key={c}>
                              <td style={{ padding: "5px 6px", color: T.ink, borderBottom: `1px solid ${T.border}` }}>{c}</td>
                              <td style={{ padding: "5px 6px", textAlign: "right", color: T.muted, borderBottom: `1px solid ${T.border}` }}>{fmtNum(s.mean)}</td>
                              <td style={{ padding: "5px 6px", textAlign: "right", color: T.muted, borderBottom: `1px solid ${T.border}` }}>{fmtNum(s.median)}</td>
                              <td style={{ padding: "5px 6px", textAlign: "right", color: T.muted, borderBottom: `1px solid ${T.border}` }}>{fmtNum(s.std)}</td>
                              <td style={{ padding: "5px 6px", textAlign: "right", color: T.muted, borderBottom: `1px solid ${T.border}` }}>{fmtNum(s.min)}</td>
                              <td style={{ padding: "5px 6px", textAlign: "right", color: T.muted, borderBottom: `1px solid ${T.border}` }}>{fmtNum(s.max)}</td>
                              <td style={{ padding: "5px 6px", textAlign: "right", color: s.missing > 0 ? T.coral : T.faint, borderBottom: `1px solid ${T.border}` }}>{s.missing}</td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                ) : <EmptyChart text="No numeric columns detected." />}
              </Panel>

              <Panel eyebrow={`${categoricalCols.length} columns`} title="Categorical summary">
                {categoricalCols.length ? (
                  <div style={{ overflowX: "auto" }}>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontFamily: "'IBM Plex Mono', monospace", fontSize: 11.5 }}>
                      <thead>
                        <tr>
                          {["Column", "Unique", "Top value", "Count", "Miss"].map((h) => (
                            <th key={h} style={{ textAlign: h === "Column" || h === "Top value" ? "left" : "right", color: T.faint, fontWeight: 500, padding: "4px 6px", borderBottom: `1px solid ${T.border}`, fontSize: 9.5, textTransform: "uppercase", letterSpacing: "0.05em" }}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {categoricalCols.map((c) => {
                          const s = colStats[c];
                          return (
                            <tr key={c}>
                              <td style={{ padding: "5px 6px", color: T.ink, borderBottom: `1px solid ${T.border}` }}>{c}</td>
                              <td style={{ padding: "5px 6px", textAlign: "right", color: T.muted, borderBottom: `1px solid ${T.border}` }}>{s.unique}</td>
                              <td style={{ padding: "5px 6px", color: T.muted, borderBottom: `1px solid ${T.border}`, maxWidth: 100, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{String(s.top)}</td>
                              <td style={{ padding: "5px 6px", textAlign: "right", color: T.muted, borderBottom: `1px solid ${T.border}` }}>{s.topCount}</td>
                              <td style={{ padding: "5px 6px", textAlign: "right", color: s.missing > 0 ? T.coral : T.faint, borderBottom: `1px solid ${T.border}` }}>{s.missing}</td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                ) : <EmptyChart text="No categorical columns detected." />}
              </Panel>
            </div>

            {/* data table */}
            <Panel eyebrow={`${filteredRows.length.toLocaleString()} rows`} title="Data preview" right={
              <div style={{ display: "flex", alignItems: "center", gap: 6, background: T.surface2, border: `1px solid ${T.borderStrong}`, borderRadius: 4, padding: "5px 9px" }}>
                <Search size={12} color={T.faint} />
                <input value={search} onChange={(e) => { setSearch(e.target.value); setPage(0); }} placeholder="Search rows…" style={{
                  background: "transparent", border: "none", outline: "none", color: T.ink, fontSize: 12, fontFamily: "'IBM Plex Mono', monospace", width: 130,
                }} />
              </div>
            }>
              <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontFamily: "'IBM Plex Mono', monospace", fontSize: 11.5 }}>
                  <thead>
                    <tr>
                      {columns.map((c) => (
                        <th key={c} onClick={() => toggleSort(c)} style={{
                          textAlign: "left", padding: "6px 10px", borderBottom: `1px solid ${T.border}`, cursor: "pointer",
                          whiteSpace: "nowrap", userSelect: "none",
                        }}>
                          <div style={{ display: "flex", alignItems: "center", gap: 5 }}>
                            <span style={{ color: T.ink, fontSize: 11.5 }}>{c}</span>
                            <TypeBadge type={columnTypes[c]} />
                            {sortConfig?.key === c ? (sortConfig.dir === "asc" ? <ArrowUp size={10} color={T.teal} /> : <ArrowDown size={10} color={T.teal} />) : <ArrowUpDown size={10} color={T.faint} />}
                          </div>
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {pageRows.map((row, i) => (
                      <tr key={i}>
                        {columns.map((c) => (
                          <td key={c} style={{ padding: "6px 10px", borderBottom: `1px solid ${T.border}`, color: T.muted, whiteSpace: "nowrap" }}>
                            {row[c] === null || row[c] === undefined || row[c] === "" ? <span style={{ color: T.faint }}>—</span> : String(row[c])}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "flex-end", gap: 12, marginTop: 12 }}>
                <span style={{ fontSize: 11, color: T.faint, fontFamily: "'IBM Plex Mono', monospace" }}>
                  Page {page + 1} of {pageCount}
                </span>
                <button disabled={page === 0} onClick={() => setPage((p) => Math.max(0, p - 1))} style={navBtn(page === 0)}>
                  <ChevronLeft size={14} />
                </button>
                <button disabled={page >= pageCount - 1} onClick={() => setPage((p) => Math.min(pageCount - 1, p + 1))} style={navBtn(page >= pageCount - 1)}>
                  <ChevronRight size={14} />
                </button>
              </div>
            </Panel>
          </div>
        )}
      </div>

      {showDuplicates && (
        <DuplicatesModal columns={columns} groups={duplicateGroups} onClose={() => setShowDuplicates(false)} />
      )}
    </div>
  );
}

function navBtn(disabled) {
  return {
    background: "transparent", border: `1px solid ${T.borderStrong}`, borderRadius: 4,
    color: disabled ? T.faint : T.ink, padding: "4px 8px", cursor: disabled ? "default" : "pointer",
    display: "flex", alignItems: "center", opacity: disabled ? 0.4 : 1,
  };
}

function EmptyChart({ text }) {
  return (
    <div style={{ height: 220, display: "flex", alignItems: "center", justifyContent: "center", color: T.faint, fontSize: 12.5 }}>
      <Grid3x3 size={14} style={{ marginRight: 8 }} /> {text}
    </div>
  );
}
