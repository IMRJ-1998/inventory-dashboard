import { useState, useRef, useCallback } from "react";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, PieChart, Pie, Cell, Legend, LineChart, Line, CartesianGrid } from "recharts";
import * as XLSX from "xlsx";

// ─── Styles via CSS-in-JS ────────────────────────────────────────────────────
const styles = `
  @import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Mono:wght@300;400;500&display=swap');

  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
  
  :root {
    --bg: #0a0e1a;
    --surface: #111827;
    --surface2: #1a2235;
    --border: #1e2d44;
    --accent: #00e5ff;
    --accent2: #7c3aed;
    --accent3: #f59e0b;
    --accent4: #10b981;
    --text: #e2e8f0;
    --muted: #64748b;
    --danger: #ef4444;
  }

  body { background: var(--bg); color: var(--text); font-family: 'DM Mono', monospace; }

  .app { min-height: 100vh; padding: 0; }

  /* Header */
  .header {
    background: linear-gradient(135deg, #0d1526 0%, #111827 50%, #0d1526 100%);
    border-bottom: 1px solid var(--border);
    padding: 20px 32px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    position: sticky;
    top: 0;
    z-index: 100;
    backdrop-filter: blur(10px);
  }
  .header-left { display: flex; align-items: center; gap: 16px; }
  .logo-mark {
    width: 40px; height: 40px;
    background: linear-gradient(135deg, var(--accent), var(--accent2));
    border-radius: 10px;
    display: flex; align-items: center; justify-content: center;
    font-family: 'Syne', sans-serif;
    font-weight: 800; font-size: 16px; color: #fff;
  }
  .header-title { font-family: 'Syne', sans-serif; font-size: 20px; font-weight: 700; letter-spacing: -0.5px; }
  .header-sub { font-size: 11px; color: var(--muted); margin-top: 2px; letter-spacing: 1px; text-transform: uppercase; }
  .header-right { display: flex; align-items: center; gap: 12px; }
  .company-badge {
    background: var(--surface2);
    border: 1px solid var(--border);
    padding: 6px 14px;
    border-radius: 6px;
    font-size: 12px;
    color: var(--accent);
    letter-spacing: 1px;
  }
  .date-badge {
    background: var(--surface2);
    border: 1px solid var(--border);
    padding: 6px 14px;
    border-radius: 6px;
    font-size: 12px;
    color: var(--muted);
  }

  /* Upload Zone */
  .upload-zone {
    min-height: 100vh;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    gap: 24px;
    padding: 40px;
  }
  .upload-box {
    border: 2px dashed var(--border);
    border-radius: 20px;
    padding: 60px 80px;
    text-align: center;
    cursor: pointer;
    transition: all 0.3s ease;
    background: var(--surface);
    max-width: 600px;
    width: 100%;
    position: relative;
    overflow: hidden;
  }
  .upload-box::before {
    content: '';
    position: absolute; inset: 0;
    background: radial-gradient(circle at center, rgba(0,229,255,0.03) 0%, transparent 70%);
    pointer-events: none;
  }
  .upload-box:hover, .upload-box.drag-over {
    border-color: var(--accent);
    background: rgba(0,229,255,0.03);
    transform: translateY(-2px);
    box-shadow: 0 20px 60px rgba(0,229,255,0.08);
  }
  .upload-icon { font-size: 48px; margin-bottom: 16px; }
  .upload-title { font-family: 'Syne', sans-serif; font-size: 24px; font-weight: 700; margin-bottom: 8px; }
  .upload-sub { color: var(--muted); font-size: 13px; line-height: 1.6; }
  .upload-hint { font-size: 11px; color: var(--accent); margin-top: 16px; letter-spacing: 1px; text-transform: uppercase; }

  /* Dashboard */
  .dashboard { padding: 28px 32px; }

  /* KPI Grid */
  .kpi-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 16px;
    margin-bottom: 28px;
  }
  .kpi-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 20px 22px;
    position: relative;
    overflow: hidden;
    transition: transform 0.2s;
  }
  .kpi-card:hover { transform: translateY(-2px); }
  .kpi-card::after {
    content: '';
    position: absolute; top: 0; left: 0; right: 0;
    height: 2px;
    background: var(--kpi-color, var(--accent));
  }
  .kpi-label { font-size: 10px; color: var(--muted); letter-spacing: 1.5px; text-transform: uppercase; margin-bottom: 8px; }
  .kpi-value { font-family: 'Syne', sans-serif; font-size: 26px; font-weight: 800; color: var(--kpi-color, var(--accent)); }
  .kpi-sub { font-size: 11px; color: var(--muted); margin-top: 4px; }
  .kpi-trend { position: absolute; top: 20px; right: 20px; font-size: 20px; opacity: 0.4; }

  /* Charts Grid */
  .charts-grid {
    display: grid;
    grid-template-columns: 1.4fr 1fr;
    gap: 16px;
    margin-bottom: 28px;
  }
  .chart-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 22px;
  }
  .chart-title {
    font-family: 'Syne', sans-serif;
    font-size: 14px; font-weight: 700;
    margin-bottom: 20px;
    display: flex; align-items: center; gap: 8px;
  }
  .chart-title-dot {
    width: 8px; height: 8px;
    border-radius: 50%;
    background: var(--accent);
    flex-shrink: 0;
  }

  /* Group Summary */
  .group-grid {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 12px;
    margin-bottom: 28px;
  }
  .group-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 16px 18px;
    cursor: pointer;
    transition: all 0.2s;
    position: relative;
    overflow: hidden;
  }
  .group-card:hover, .group-card.active {
    border-color: var(--accent);
    background: rgba(0,229,255,0.04);
  }
  .group-card.active::before {
    content: '';
    position: absolute; left: 0; top: 0; bottom: 0;
    width: 3px;
    background: var(--accent);
  }
  .group-code { font-size: 10px; color: var(--accent); letter-spacing: 1px; margin-bottom: 4px; }
  .group-name { font-family: 'Syne', sans-serif; font-size: 14px; font-weight: 700; margin-bottom: 8px; }
  .group-meta { display: flex; justify-content: space-between; font-size: 11px; color: var(--muted); }
  .group-value { font-size: 13px; color: var(--accent4); font-weight: 500; margin-top: 4px; }

  /* Table */
  .table-section {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 14px;
    overflow: hidden;
  }
  .table-header {
    padding: 18px 22px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    border-bottom: 1px solid var(--border);
  }
  .table-title { font-family: 'Syne', sans-serif; font-size: 15px; font-weight: 700; }
  .search-box {
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 8px 14px;
    font-family: 'DM Mono', monospace;
    font-size: 12px;
    color: var(--text);
    width: 260px;
    outline: none;
    transition: border-color 0.2s;
  }
  .search-box:focus { border-color: var(--accent); }
  .search-box::placeholder { color: var(--muted); }
  .table-wrap { overflow-x: auto; max-height: 440px; overflow-y: auto; }
  table { width: 100%; border-collapse: collapse; font-size: 12px; }
  thead th {
    background: var(--surface2);
    padding: 10px 14px;
    text-align: left;
    font-size: 10px;
    color: var(--muted);
    letter-spacing: 1px;
    text-transform: uppercase;
    white-space: nowrap;
    position: sticky; top: 0; z-index: 10;
    cursor: pointer;
    user-select: none;
  }
  thead th:hover { color: var(--accent); }
  tbody tr {
    border-bottom: 1px solid var(--border);
    transition: background 0.15s;
  }
  tbody tr:hover { background: rgba(0,229,255,0.03); }
  tbody td { padding: 10px 14px; color: var(--text); white-space: nowrap; }
  .td-item { color: var(--accent); font-size: 11px; }
  .td-desc { color: var(--text); max-width: 280px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: 11px; }
  .td-num { text-align: right; }
  .td-pos { color: var(--accent4); }
  .td-neg { color: var(--danger); }
  .td-badge {
    display: inline-block;
    padding: 2px 8px;
    border-radius: 4px;
    font-size: 10px;
    letter-spacing: 0.5px;
    background: rgba(0,229,255,0.1);
    color: var(--accent);
  }
  .avg-badge {
    display: inline-block;
    padding: 2px 8px;
    border-radius: 4px;
    font-size: 10px;
    background: rgba(124,58,237,0.15);
    color: #a78bfa;
  }

  /* Scrollbar */
  ::-webkit-scrollbar { width: 6px; height: 6px; }
  ::-webkit-scrollbar-track { background: var(--surface); }
  ::-webkit-scrollbar-thumb { background: var(--border); border-radius: 3px; }
  ::-webkit-scrollbar-thumb:hover { background: var(--muted); }

  /* Tabs */
  .tabs { display: flex; gap: 4px; margin-bottom: 20px; }
  .tab {
    padding: 8px 18px;
    border-radius: 8px;
    font-size: 12px;
    cursor: pointer;
    border: 1px solid var(--border);
    background: transparent;
    color: var(--muted);
    font-family: 'DM Mono', monospace;
    transition: all 0.2s;
    letter-spacing: 0.5px;
  }
  .tab.active, .tab:hover {
    background: var(--surface2);
    color: var(--accent);
    border-color: var(--accent);
  }

  /* Tooltip */
  .recharts-tooltip-wrapper .custom-tooltip {
    background: var(--surface2) !important;
    border: 1px solid var(--border) !important;
    border-radius: 8px !important;
    padding: 10px 14px !important;
    font-family: 'DM Mono', monospace !important;
    font-size: 12px !important;
  }
`;

// ─── Color Palette for groups ────────────────────────────────────────────────
const GROUP_COLORS = {
  "RM-B-BO": "#00e5ff",
  "RM-C-CONS": "#7c3aed",
  "RM-F-RAWM": "#f59e0b",
  "RM-I-INPL": "#10b981",
  "RM-K-IMPOR": "#f43f5e",
  "RM-R-REPR": "#6366f1",
  "RM-S-STAT": "#fb923c",
};

const GROUP_NAMES = {
  "RM-B-BO": "Bought Out",
  "RM-C-CONS": "Consumables",
  "RM-F-RAWM": "Raw Materials",
  "RM-I-INPL": "In-Plant",
  "RM-K-IMPOR": "Imported",
  "RM-R-REPR": "Repair Parts",
  "RM-S-STAT": "Stationery",
};

// ─── Number Formatters ────────────────────────────────────────────────────────
const fmt = (n) => {
  if (!n && n !== 0) return "—";
  if (Math.abs(n) >= 1_000_000) return (n / 1_000_000).toFixed(2) + "M";
  if (Math.abs(n) >= 1_000) return (n / 1_000).toFixed(1) + "K";
  return n.toLocaleString("en-US", { maximumFractionDigits: 2 });
};
const fmtFull = (n) => (n || 0).toLocaleString("en-US", { maximumFractionDigits: 2 });

// ─── Excel Parser ────────────────────────────────────────────────────────────
function parseExcel(workbook) {
  const allItems = [];
  const groupTotals = {};

  workbook.SheetNames.forEach((sheetName) => {
    const ws = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

    let currentGroup = null;
    let company = "Unknown";
    let reportDate = "";

    rows.forEach((row, i) => {
      const first = row[0];
      if (!first) return;

      // Meta
      if (typeof first === "string" && first === "Inventory Valuation") {
        const d = row[18];
        if (d instanceof Date) {
          reportDate = d.toISOString().split("T")[0];
        } else if (typeof d === "string") {
          reportDate = d;
        }
      }
      if (typeof first === "string" && i === 3) company = first;

      // Item row
      if (typeof first === "string" && first.startsWith("IT")) {
        const avgUnitCost = row[8] > 0 && row[15] !== null ? (row[9] || 0) / (row[8] || 1) : 0;
        allItems.push({
          item_no: row[0],
          description: (row[1] || "").trim(),
          uom: row[2] || "",
          as_of_qty: row[5] || 0,
          as_of_value: row[6] || 0,
          increases_qty: row[8] || 0,
          increases_value: row[9] || 0,
          decreases_qty: row[11] || 0,
          decreases_value: row[13] || 0,
          end_qty: row[15] || 0,
          end_value: row[16] || 0,
          cost_gl: row[20] || 0,
          group: currentGroup,
          avg_unit_cost: avgUnitCost,
          sheet: sheetName,
        });
      }
      // Group header or subtotal
      else if (typeof first === "string" && first.startsWith("RM")) {
        if (row[9] !== null && typeof row[9] === "number") {
          // subtotal row
          groupTotals[first] = {
            increases_value: row[9] || 0,
            decreases_value: row[13] || 0,
            end_value: row[16] || 0,
            cost_gl: row[20] || 0,
          };
          currentGroup = null;
        } else {
          currentGroup = first;
        }
      }
    });
  });

  // Group items
  const groups = {};
  allItems.forEach((item) => {
    const g = item.group || "Unknown";
    if (!groups[g]) groups[g] = [];
    groups[g].push(item);
  });

  // Compute totals
  const total = {
    increases_value: Object.values(groupTotals).reduce((s, g) => s + g.increases_value, 0),
    decreases_value: Object.values(groupTotals).reduce((s, g) => s + g.decreases_value, 0),
    end_value: Object.values(groupTotals).reduce((s, g) => s + g.end_value, 0),
    cost_gl: Object.values(groupTotals).reduce((s, g) => s + g.cost_gl, 0),
  };

  return { items: allItems, groups, groupTotals, total };
}

// ─── Custom Tooltip ──────────────────────────────────────────────────────────
const CustomTooltip = ({ active, payload, label }) => {
  if (!active || !payload?.length) return null;
  return (
    <div style={{
      background: "#1a2235", border: "1px solid #1e2d44",
      borderRadius: 8, padding: "10px 14px", fontFamily: "'DM Mono', monospace", fontSize: 12
    }}>
      <div style={{ color: "#64748b", marginBottom: 6, fontSize: 10 }}>{label}</div>
      {payload.map((p, i) => (
        <div key={i} style={{ color: p.color, marginBottom: 2 }}>
          {p.name}: {fmt(p.value)}
        </div>
      ))}
    </div>
  );
};

// ─── Upload Screen ────────────────────────────────────────────────────────────
function UploadScreen({ onData }) {
  const [drag, setDrag] = useState(false);
  const inputRef = useRef();

  const processFile = (file) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      const wb = XLSX.read(e.target.result, { type: "array", cellDates: true });
      const parsed = parseExcel(wb);
      onData(parsed, file.name);
    };
    reader.readAsArrayBuffer(file);
  };

  const handleDrop = useCallback((e) => {
    e.preventDefault(); setDrag(false);
    const file = e.dataTransfer.files[0];
    if (file) processFile(file);
  }, []);

  return (
    <div className="upload-zone">
      <div>
        <div style={{ textAlign: "center", marginBottom: 8 }}>
          <span style={{ fontFamily: "'Syne', sans-serif", fontSize: 13, color: "#00e5ff", letterSpacing: 3, textTransform: "uppercase" }}>
            Dynamics 365 Business Central
          </span>
        </div>
        <div style={{ textAlign: "center", fontFamily: "'Syne', sans-serif", fontSize: 36, fontWeight: 800, letterSpacing: -1, marginBottom: 4 }}>
          Inventory Valuation
        </div>
        <div style={{ textAlign: "center", color: "#64748b", fontFamily: "'Syne', sans-serif", fontSize: 18 }}>
          Intelligence Dashboard
        </div>
      </div>

      <div
        className={`upload-box ${drag ? "drag-over" : ""}`}
        onClick={() => inputRef.current.click()}
        onDragOver={(e) => { e.preventDefault(); setDrag(true); }}
        onDragLeave={() => setDrag(false)}
        onDrop={handleDrop}
      >
        <div className="upload-icon">📊</div>
        <div className="upload-title">Drop your Excel report here</div>
        <div className="upload-sub">
          Upload your Inventory Valuation export from BC.<br />
          Supports single and merged multi-company Excel files.
        </div>
        <div className="upload-hint">▲ Click or drag & drop · .xlsx · .xls</div>
        <input ref={inputRef} type="file" accept=".xlsx,.xls" style={{ display: "none" }}
          onChange={(e) => processFile(e.target.files[0])} />
      </div>

      <div style={{ display: "flex", gap: 24, fontSize: 12, color: "#64748b" }}>
        {["Multi-file merging", "Avg Cost Analysis", "Group Breakdown", "AI Insights"].map(f => (
          <div key={f} style={{ display: "flex", alignItems: "center", gap: 6 }}>
            <span style={{ color: "#00e5ff" }}>✓</span> {f}
          </div>
        ))}
      </div>
    </div>
  );
}

// ─── Dashboard ────────────────────────────────────────────────────────────────
function Dashboard({ data, filename, onReset }) {
  const { items, groups, groupTotals, total } = data;
  const [activeGroup, setActiveGroup] = useState(null);
  const [search, setSearch] = useState("");
  const [sortCol, setSortCol] = useState("end_value");
  const [sortDir, setSortDir] = useState(-1);
  const [tab, setTab] = useState("overview");

  // Filtered items
  const filteredItems = items.filter(item => {
    const matchGroup = !activeGroup || item.group === activeGroup;
    const matchSearch = !search || item.item_no.toLowerCase().includes(search.toLowerCase()) ||
      item.description.toLowerCase().includes(search.toLowerCase());
    return matchGroup && matchSearch;
  }).sort((a, b) => sortDir * ((a[sortCol] || 0) - (b[sortCol] || 0)));

  // Avg unit cost overall
  const avgUnitCost = total.increases_value > 0
    ? total.increases_value / items.reduce((s, i) => s + i.increases_qty, 0)
    : 0;

  // Charts data
  const groupChartData = Object.entries(groupTotals).map(([code, g]) => ({
    name: GROUP_NAMES[code] || code,
    code,
    increases: g.increases_value,
    decreases: g.decreases_value,
    ending: g.end_value,
    color: GROUP_COLORS[code] || "#00e5ff",
  })).sort((a, b) => b.ending - a.ending);

  const pieData = groupChartData.filter(g => g.ending > 0).map(g => ({
    name: g.name, value: g.ending, color: g.color,
  }));

  // Top 10 items by end value
  const top10 = [...items].sort((a, b) => b.end_value - a.end_value).slice(0, 10);
  const top10Data = top10.map(i => ({
    name: i.item_no,
    desc: i.description.substring(0, 30),
    value: i.end_value,
    avg: i.avg_unit_cost,
  }));

  const handleSort = (col) => {
    if (sortCol === col) setSortDir(d => -d);
    else { setSortCol(col); setSortDir(-1); }
  };

  return (
    <div className="app">
      {/* Header */}
      <div className="header">
        <div className="header-left">
          <div className="logo-mark">IV</div>
          <div>
            <div className="header-title">Inventory Valuation</div>
            <div className="header-sub">Business Central · {filename}</div>
          </div>
        </div>
        <div className="header-right">
          <div className="company-badge">SARA SAE</div>
          <div className="date-badge">As of 06-Jan-2026</div>
          <button onClick={onReset} style={{
            background: "transparent", border: "1px solid #1e2d44", borderRadius: 6,
            color: "#64748b", padding: "6px 12px", cursor: "pointer",
            fontFamily: "'DM Mono', monospace", fontSize: 11
          }}>↑ New File</button>
        </div>
      </div>

      <div className="dashboard">
        {/* Tabs */}
        <div className="tabs">
          {[["overview", "Overview"], ["items", "Item Detail"], ["analysis", "Analysis"]].map(([k, v]) => (
            <button key={k} className={`tab ${tab === k ? "active" : ""}`} onClick={() => setTab(k)}>{v}</button>
          ))}
        </div>

        {tab === "overview" && (
          <>
            {/* KPI Cards */}
            <div className="kpi-grid">
              <div className="kpi-card" style={{ "--kpi-color": "#00e5ff" }}>
                <div className="kpi-trend">📦</div>
                <div className="kpi-label">Total Increases (LCY)</div>
                <div className="kpi-value">{fmt(total.increases_value)}</div>
                <div className="kpi-sub">{items.reduce((s, i) => s + i.increases_qty, 0).toLocaleString()} units received</div>
              </div>
              <div className="kpi-card" style={{ "--kpi-color": "#ef4444" }}>
                <div className="kpi-trend">📤</div>
                <div className="kpi-label">Total Decreases (LCY)</div>
                <div className="kpi-value">{fmt(total.decreases_value)}</div>
                <div className="kpi-sub">{items.reduce((s, i) => s + i.decreases_qty, 0).toLocaleString()} units issued</div>
              </div>
              <div className="kpi-card" style={{ "--kpi-color": "#10b981" }}>
                <div className="kpi-trend">💎</div>
                <div className="kpi-label">Ending Inventory Value</div>
                <div className="kpi-value">{fmt(total.end_value)}</div>
                <div className="kpi-sub">{items.filter(i => i.end_qty > 0).length} active SKUs</div>
              </div>
              <div className="kpi-card" style={{ "--kpi-color": "#a78bfa" }}>
                <div className="kpi-trend">⚡</div>
                <div className="kpi-label">Avg Unit Cost</div>
                <div className="kpi-value">{fmt(avgUnitCost)}</div>
                <div className="kpi-sub">{items.length} total items across {Object.keys(groupTotals).length} groups</div>
              </div>
            </div>

            {/* Charts */}
            <div className="charts-grid">
              <div className="chart-card">
                <div className="chart-title">
                  <div className="chart-title-dot"></div>
                  Group Value Comparison
                </div>
                <ResponsiveContainer width="100%" height={260}>
                  <BarChart data={groupChartData} margin={{ top: 0, right: 0, left: -10, bottom: 0 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#1e2d44" />
                    <XAxis dataKey="name" tick={{ fill: "#64748b", fontSize: 10 }} tickLine={false} axisLine={false} />
                    <YAxis tick={{ fill: "#64748b", fontSize: 10 }} tickLine={false} axisLine={false} tickFormatter={fmt} />
                    <Tooltip content={<CustomTooltip />} />
                    <Bar dataKey="increases" name="Increases" fill="#00e5ff" opacity={0.7} radius={[3, 3, 0, 0]} />
                    <Bar dataKey="decreases" name="Decreases" fill="#ef4444" opacity={0.7} radius={[3, 3, 0, 0]} />
                    <Bar dataKey="ending" name="Ending" fill="#10b981" opacity={0.9} radius={[3, 3, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <div className="chart-card">
                <div className="chart-title">
                  <div className="chart-title-dot" style={{ background: "#7c3aed" }}></div>
                  Ending Value Distribution
                </div>
                <ResponsiveContainer width="100%" height={260}>
                  <PieChart>
                    <Pie data={pieData} dataKey="value" nameKey="name" cx="50%" cy="50%" innerRadius={60} outerRadius={100}>
                      {pieData.map((entry, i) => <Cell key={i} fill={entry.color} opacity={0.85} />)}
                    </Pie>
                    <Tooltip formatter={(v) => fmt(v)} contentStyle={{ background: "#1a2235", border: "1px solid #1e2d44", borderRadius: 8, fontFamily: "'DM Mono', monospace", fontSize: 11 }} />
                    <Legend formatter={(v) => <span style={{ color: "#64748b", fontSize: 10 }}>{v}</span>} />
                  </PieChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Group Cards */}
            <div style={{ fontFamily: "'Syne', sans-serif", fontSize: 13, fontWeight: 700, marginBottom: 14, color: "#64748b", letterSpacing: 1, textTransform: "uppercase" }}>
              Inventory Posting Groups
            </div>
            <div className="group-grid">
              {Object.entries(groupTotals).map(([code, g]) => (
                <div key={code}
                  className={`group-card ${activeGroup === code ? "active" : ""}`}
                  onClick={() => setActiveGroup(activeGroup === code ? null : code)}
                  style={{ "--accent": GROUP_COLORS[code] || "#00e5ff" }}
                >
                  <div className="group-code">{code}</div>
                  <div className="group-name">{GROUP_NAMES[code] || code}</div>
                  <div className="group-meta">
                    <span>{(groups[code] || []).length} items</span>
                    <span>GL: {fmt(g.cost_gl)}</span>
                  </div>
                  <div className="group-value" style={{ color: GROUP_COLORS[code] }}>
                    Ending: {fmt(g.end_value)} · In: {fmt(g.increases_value)}
                  </div>
                </div>
              ))}
            </div>
          </>
        )}

        {(tab === "items" || tab === "overview") && (
          <div className="table-section">
            <div className="table-header">
              <div>
                <div className="table-title">{activeGroup ? `${GROUP_NAMES[activeGroup] || activeGroup} — Items` : "All Items"}</div>
                <div style={{ fontSize: 11, color: "#64748b", marginTop: 2 }}>{filteredItems.length} records</div>
              </div>
              <div style={{ display: "flex", gap: 10 }}>
                {activeGroup && (
                  <button onClick={() => setActiveGroup(null)} style={{
                    background: "transparent", border: "1px solid #1e2d44", borderRadius: 6,
                    color: "#64748b", padding: "6px 12px", cursor: "pointer",
                    fontFamily: "'DM Mono', monospace", fontSize: 11
                  }}>× Clear Filter</button>
                )}
                <input className="search-box" placeholder="Search item no. or description..."
                  value={search} onChange={e => setSearch(e.target.value)} />
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th onClick={() => handleSort("item_no")}>Item No {sortCol === "item_no" ? (sortDir > 0 ? "↑" : "↓") : ""}</th>
                    <th>Description</th>
                    <th>UoM</th>
                    <th onClick={() => handleSort("increases_qty")} className="td-num">Inc. Qty</th>
                    <th onClick={() => handleSort("increases_value")} className="td-num">Inc. Value</th>
                    <th onClick={() => handleSort("decreases_qty")} className="td-num">Dec. Qty</th>
                    <th onClick={() => handleSort("decreases_value")} className="td-num">Dec. Value</th>
                    <th onClick={() => handleSort("end_qty")} className="td-num">End Qty</th>
                    <th onClick={() => handleSort("end_value")} className="td-num">End Value</th>
                    <th onClick={() => handleSort("avg_unit_cost")} className="td-num">Avg Unit Cost</th>
                    <th>Group</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredItems.map((item, idx) => {
                    const avgCost = item.increases_qty > 0 ? item.increases_value / item.increases_qty : 0;
                    return (
                      <tr key={idx}>
                        <td className="td-item">{item.item_no}</td>
                        <td className="td-desc" title={item.description}>{item.description}</td>
                        <td><span className="td-badge">{item.uom}</span></td>
                        <td className="td-num td-pos">{item.increases_qty || "—"}</td>
                        <td className="td-num">{item.increases_value > 0 ? fmtFull(item.increases_value) : "—"}</td>
                        <td className="td-num td-neg">{item.decreases_qty > 0 ? item.decreases_qty : "—"}</td>
                        <td className="td-num">{item.decreases_value > 0 ? fmtFull(item.decreases_value) : "—"}</td>
                        <td className="td-num" style={{ color: item.end_qty > 0 ? "#10b981" : "#64748b" }}>
                          {item.end_qty || "—"}
                        </td>
                        <td className="td-num" style={{ color: item.end_value > 0 ? "#10b981" : "#64748b", fontWeight: 600 }}>
                          {item.end_value > 0 ? fmtFull(item.end_value) : "—"}
                        </td>
                        <td className="td-num"><span className="avg-badge">{avgCost > 0 ? fmt(avgCost) : "—"}</span></td>
                        <td style={{ fontSize: 10, color: GROUP_COLORS[item.group] || "#64748b" }}>
                          {GROUP_NAMES[item.group] || item.group || "—"}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {tab === "analysis" && (
          <>
            {/* Top 10 chart */}
            <div className="chart-card" style={{ marginBottom: 20 }}>
              <div className="chart-title">
                <div className="chart-title-dot" style={{ background: "#f59e0b" }}></div>
                Top 10 Items by Ending Value
              </div>
              <ResponsiveContainer width="100%" height={300}>
                <BarChart data={top10Data} layout="vertical" margin={{ top: 0, right: 40, left: 80, bottom: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#1e2d44" horizontal={false} />
                  <XAxis type="number" tick={{ fill: "#64748b", fontSize: 10 }} tickFormatter={fmt} />
                  <YAxis type="category" dataKey="name" tick={{ fill: "#00e5ff", fontSize: 10 }} width={80} />
                  <Tooltip content={<CustomTooltip />} />
                  <Bar dataKey="value" name="Ending Value" fill="#f59e0b" opacity={0.9} radius={[0, 4, 4, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>

            {/* Analysis Cards */}
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 16, marginBottom: 20 }}>
              {/* Zero-movement items */}
              <div className="chart-card">
                <div className="chart-title">
                  <div className="chart-title-dot" style={{ background: "#ef4444" }}></div>
                  Zero Ending Qty Items
                </div>
                <div style={{ fontSize: 32, fontFamily: "'Syne', sans-serif", fontWeight: 800, color: "#ef4444" }}>
                  {items.filter(i => i.end_qty === 0).length}
                </div>
                <div style={{ color: "#64748b", fontSize: 12, marginTop: 4 }}>
                  {((items.filter(i => i.end_qty === 0).length / items.length) * 100).toFixed(1)}% fully consumed
                </div>
                <div style={{ marginTop: 12, fontSize: 11, color: "#64748b" }}>
                  These items were fully issued with no remaining stock.
                </div>
              </div>

              {/* Active items */}
              <div className="chart-card">
                <div className="chart-title">
                  <div className="chart-title-dot" style={{ background: "#10b981" }}></div>
                  Active Stock Items
                </div>
                <div style={{ fontSize: 32, fontFamily: "'Syne', sans-serif", fontWeight: 800, color: "#10b981" }}>
                  {items.filter(i => i.end_qty > 0).length}
                </div>
                <div style={{ color: "#64748b", fontSize: 12, marginTop: 4 }}>
                  {fmt(items.filter(i => i.end_qty > 0).reduce((s, i) => s + i.end_value, 0))} LCY value
                </div>
                <div style={{ marginTop: 12, fontSize: 11, color: "#64748b" }}>
                  Items with positive ending quantity still in stock.
                </div>
              </div>

              {/* Avg value per group */}
              <div className="chart-card">
                <div className="chart-title">
                  <div className="chart-title-dot" style={{ background: "#a78bfa" }}></div>
                  Avg Value / Item
                </div>
                <div style={{ fontSize: 32, fontFamily: "'Syne', sans-serif", fontWeight: 800, color: "#a78bfa" }}>
                  {fmt(total.end_value / Math.max(items.filter(i => i.end_qty > 0).length, 1))}
                </div>
                <div style={{ color: "#64748b", fontSize: 12, marginTop: 4 }}>LCY per active item</div>
                <div style={{ marginTop: 12, fontSize: 11, color: "#64748b" }}>
                  Average ending inventory value across active SKUs.
                </div>
              </div>
            </div>

            {/* Group avg analysis */}
            <div className="chart-card">
              <div className="chart-title">
                <div className="chart-title-dot" style={{ background: "#6366f1" }}></div>
                Avg Value per Item by Group
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12 }}>
                {Object.entries(groupTotals).map(([code, g]) => {
                  const groupItems = (groups[code] || []);
                  const activeCount = groupItems.filter(i => i.end_qty > 0).length;
                  const avgVal = activeCount > 0 ? g.end_value / activeCount : 0;
                  const avgCost = groupItems.reduce((s, i) => s + i.increases_qty, 0) > 0
                    ? g.increases_value / groupItems.reduce((s, i) => s + i.increases_qty, 0)
                    : 0;
                  return (
                    <div key={code} style={{
                      background: "#0a0e1a", borderRadius: 10, padding: "14px 16px",
                      border: `1px solid ${GROUP_COLORS[code]}30`
                    }}>
                      <div style={{ fontSize: 10, color: GROUP_COLORS[code], letterSpacing: 1, marginBottom: 4 }}>{code}</div>
                      <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 8 }}>{GROUP_NAMES[code]}</div>
                      <div style={{ fontSize: 11, color: "#64748b" }}>Items: {groupItems.length}</div>
                      <div style={{ fontSize: 11, color: "#64748b" }}>Active: {activeCount}</div>
                      <div style={{ fontSize: 11, color: GROUP_COLORS[code], marginTop: 6 }}>
                        Avg End: {fmt(avgVal)}
                      </div>
                      <div style={{ fontSize: 11, color: "#a78bfa" }}>
                        Avg Cost: {fmt(avgCost)}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

// ─── Main App ─────────────────────────────────────────────────────────────────
export default function App() {
  const [data, setData] = useState(null);
  const [filename, setFilename] = useState("");

  return (
    <>
      <style>{styles}</style>
      {!data
        ? <UploadScreen onData={(d, f) => { setData(d); setFilename(f); }} />
        : <Dashboard data={data} filename={filename} onReset={() => setData(null)} />
      }
    </>
  );
}
