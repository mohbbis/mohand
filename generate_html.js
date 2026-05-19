const xlsx = require('../node_modules/xlsx');
const fs = require('fs');
const wb = xlsx.readFile('../Inegration Site.xlsx');
const ws = wb.Sheets['Sheet1'];
const data = xlsx.utils.sheet_to_json(ws, {defval:''});

const rows = data.map(r => ({
  siteCode: r['Site code'] || '',
  bbisName: r['BBIS SITE NAME'] || '',
  region: r['Region'] || '',
  his: r['HIS'] || '',
  status: (r['Integration  Status'] || r['Integration Status'] || '').toString().trim()
}));

function esc(s) {
  return String(s)
    .replace(/&/g,'&amp;')
    .replace(/</g,'&lt;')
    .replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;');
}

function statusClass(s) {
  const sl = s.toLowerCase();
  if (sl === 'done') return 'status-done';
  if (sl.includes('central blood bank') || sl === 'cbb') return 'status-cbb';
  if (sl === 'no his') return 'status-nohis';
  if (sl.includes('q1')) return 'status-q1';
  if (sl.includes('q2')) return 'status-q2';
  if (sl.includes('q3')) return 'status-q3';
  if (sl.includes('q4')) return 'status-q4';
  return 'status-other';
}

const tableRows = rows.map(r => `
  <tr
    data-name="${esc(r.bbisName.toLowerCase())}"
    data-code="${esc(String(r.siteCode).toLowerCase())}"
    data-region="${esc(r.region.toLowerCase())}"
    data-his="${esc(r.his.toLowerCase())}"
    data-status="${esc(r.status.toLowerCase())}">
    <td class="site-code">${esc(r.siteCode)}</td>
    <td class="bbis-name">${esc(r.bbisName)}</td>
    <td>${esc(r.region)}</td>
    <td><span class="his-badge">${esc(r.his)}</span></td>
    <td><span class="status-badge ${statusClass(r.status)}">${esc(r.status)}</span></td>
  </tr>`).join('');

const regions = [...new Set(rows.map(r => r.region))].filter(Boolean).sort();
const regionOptions = regions.map(r => `<option value="${esc(r)}">${esc(r)}</option>`).join('');

const statuses = [...new Set(rows.map(r => r.status))].filter(Boolean).sort();
const statusOptions = statuses.map(s => `<option value="${esc(s)}">${esc(s)}</option>`).join('');

const html = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>BBIS Integration Sites Dashboard</title>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=Tajawal:wght@300;400;500;700&display=swap" rel="stylesheet">
<style>
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  :root {
    --slate-900: #0f172a;
    --slate-800: #1e293b;
    --slate-700: #334155;
    --slate-600: #475569;
    --slate-400: #94a3b8;
    --slate-300: #cbd5e1;
    --slate-100: #f1f5f9;
    --accent: #6366f1;
    --accent-light: #818cf8;
    --accent-glow: rgba(99,102,241,0.15);
    --done: #10b981;
    --done-bg: rgba(16,185,129,0.12);
    --q1: #f59e0b;
    --q1-bg: rgba(245,158,11,0.12);
    --q2: #3b82f6;
    --q2-bg: rgba(59,130,246,0.12);
    --q3: #8b5cf6;
    --q3-bg: rgba(139,92,246,0.12);
    --q4: #ec4899;
    --q4-bg: rgba(236,72,153,0.12);
    --nohis: #ef4444;
    --nohis-bg: rgba(239,68,68,0.12);
    --cbb: #06b6d4;
    --cbb-bg: rgba(6,182,212,0.12);
  }

  body {
    font-family: 'Inter', sans-serif;
    background: var(--slate-900);
    color: var(--slate-300);
    min-height: 100vh;
  }

  /* Subtle grid background */
  body::before {
    content: '';
    position: fixed;
    inset: 0;
    background-image:
      linear-gradient(rgba(99,102,241,0.03) 1px, transparent 1px),
      linear-gradient(90deg, rgba(99,102,241,0.03) 1px, transparent 1px);
    background-size: 44px 44px;
    pointer-events: none;
    z-index: 0;
  }

  /* ── Header ── */
  .header {
    position: relative;
    z-index: 1;
    background: linear-gradient(135deg, #12172b 0%, #1a1f3a 60%, var(--slate-800) 100%);
    border-bottom: 1px solid rgba(99,102,241,0.3);
    padding: 36px 48px 28px;
    overflow: hidden;
  }
  .header::after {
    content: '';
    position: absolute;
    top: -80px; right: -80px;
    width: 360px; height: 360px;
    background: radial-gradient(circle, rgba(99,102,241,0.2) 0%, transparent 68%);
    pointer-events: none;
  }
  .header-inner { position: relative; z-index: 1; }
  .header h1 {
    font-size: clamp(1.5rem, 3vw, 2.1rem);
    font-weight: 700;
    color: #fff;
    letter-spacing: -0.025em;
    line-height: 1.2;
    margin-bottom: 8px;
  }
  .header h1 em { font-style: normal; color: var(--accent-light); }
  .header p { font-size: 0.875rem; color: var(--slate-400); }
  .header-chips {
    display: flex; gap: 10px; flex-wrap: wrap; margin-top: 18px;
  }
  .chip {
    display: inline-flex; align-items: center; gap: 6px;
    background: rgba(99,102,241,0.1);
    border: 1px solid rgba(99,102,241,0.22);
    color: var(--accent-light);
    font-size: 0.72rem; font-weight: 600; letter-spacing: 0.04em;
    padding: 4px 12px; border-radius: 20px;
  }
  .chip-dot {
    width: 6px; height: 6px; border-radius: 50%;
    background: var(--accent-light);
    animation: blink 2.4s ease-in-out infinite;
  }
  @keyframes blink { 0%,100%{opacity:1} 50%{opacity:0.3} }

  /* ── Controls bar ── */
  .controls {
    position: sticky; top: 0; z-index: 100;
    background: rgba(30,41,59,0.95);
    backdrop-filter: blur(12px);
    border-bottom: 1px solid rgba(255,255,255,0.06);
    padding: 16px 48px;
    display: flex; gap: 12px; align-items: center; flex-wrap: wrap;
  }

  .search-wrap {
    position: relative;
    flex: 1; min-width: 200px; max-width: 400px;
  }
  .search-icon {
    position: absolute; left: 13px; top: 50%; transform: translateY(-50%);
    color: var(--slate-400); pointer-events: none;
  }
  #searchInput {
    width: 100%;
    background: var(--slate-700);
    border: 1px solid rgba(255,255,255,0.08);
    color: #fff;
    font-family: 'Inter', sans-serif; font-size: 0.875rem;
    padding: 9px 14px 9px 40px;
    border-radius: 8px; outline: none;
    transition: border-color 0.2s, box-shadow 0.2s;
  }
  #searchInput:focus {
    border-color: var(--accent);
    box-shadow: 0 0 0 3px var(--accent-glow);
  }
  #searchInput::placeholder { color: var(--slate-400); }

  .filter-select {
    background: var(--slate-700);
    border: 1px solid rgba(255,255,255,0.08);
    color: #fff;
    font-family: 'Inter', sans-serif; font-size: 0.875rem;
    padding: 9px 34px 9px 12px;
    border-radius: 8px; outline: none; cursor: pointer;
    appearance: none;
    background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='6' viewBox='0 0 10 6'%3E%3Cpath d='M1 1l4 4 4-4' stroke='%2394a3b8' stroke-width='1.5' fill='none' stroke-linecap='round'/%3E%3C/svg%3E");
    background-repeat: no-repeat;
    background-position: right 12px center;
    transition: border-color 0.2s;
    min-width: 148px;
  }
  .filter-select:focus { border-color: var(--accent); }

  .counter {
    margin-left: auto; font-size: 0.78rem; color: var(--slate-400);
    white-space: nowrap;
  }
  .counter strong { color: var(--accent-light); font-weight: 600; }

  /* ── Legend ── */
  .legend {
    position: relative; z-index: 1;
    padding: 14px 48px;
    background: rgba(15,23,42,0.6);
    border-bottom: 1px solid rgba(255,255,255,0.04);
    display: flex; gap: 8px; flex-wrap: wrap; align-items: center;
  }
  .legend-lbl {
    font-size: 0.68rem; font-weight: 700; letter-spacing: 0.07em;
    text-transform: uppercase; color: var(--slate-400); margin-right: 4px;
  }

  /* ── Table area ── */
  .table-wrap {
    position: relative; z-index: 1;
    padding: 28px 48px 48px;
    overflow-x: auto;
  }

  table {
    width: 100%; border-collapse: collapse;
    font-size: 0.875rem; min-width: 640px;
  }

  thead tr {
    background: rgba(30,41,59,0.9);
    border-bottom: 2px solid rgba(99,102,241,0.35);
  }
  th {
    text-align: left;
    padding: 13px 16px;
    font-size: 0.69rem; font-weight: 700;
    text-transform: uppercase; letter-spacing: 0.09em;
    color: var(--accent-light);
    white-space: nowrap; cursor: pointer; user-select: none;
  }
  th:hover { color: #e0e7ff; }
  th .si { margin-left: 4px; opacity: 0.35; }
  th.asc .si::after { content: ' ↑'; opacity: 1; color: var(--accent-light); }
  th.desc .si::after { content: ' ↓'; opacity: 1; color: var(--accent-light); }
  th:not(.asc):not(.desc) .si::after { content: ' ↕'; }

  tbody tr {
    border-bottom: 1px solid rgba(255,255,255,0.038);
    transition: background 0.12s;
  }
  tbody tr:hover { background: rgba(99,102,241,0.07); }
  tbody tr.hidden { display: none; }

  td { padding: 12px 16px; vertical-align: middle; }

  .site-code {
    font-family: 'Courier New', monospace;
    font-size: 0.8rem; font-weight: 700;
    color: var(--accent-light); white-space: nowrap;
  }
  .bbis-name { font-weight: 500; color: #e2e8f0; }
  .region-cell { color: var(--slate-300); white-space: nowrap; }

  .his-badge {
    display: inline-block;
    background: rgba(100,116,139,0.18);
    border: 1px solid rgba(100,116,139,0.28);
    color: #cbd5e1;
    font-size: 0.7rem; font-weight: 600;
    padding: 3px 9px; border-radius: 4px;
    white-space: nowrap;
  }

  .status-badge {
    display: inline-flex; align-items: center; gap: 5px;
    font-size: 0.73rem; font-weight: 600;
    padding: 4px 11px; border-radius: 20px; white-space: nowrap;
  }
  .status-badge::before {
    content: ''; width: 5px; height: 5px;
    border-radius: 50%; flex-shrink: 0;
  }
  .status-done  { background:var(--done-bg); color:var(--done); border:1px solid rgba(16,185,129,0.3); }
  .status-done::before  { background:var(--done); box-shadow:0 0 5px var(--done); animation:blink 1.8s ease infinite; }
  .status-q1    { background:var(--q1-bg);   color:var(--q1);   border:1px solid rgba(245,158,11,0.28); }
  .status-q1::before    { background:var(--q1); }
  .status-q2    { background:var(--q2-bg);   color:var(--q2);   border:1px solid rgba(59,130,246,0.28); }
  .status-q2::before    { background:var(--q2); }
  .status-q3    { background:var(--q3-bg);   color:var(--q3);   border:1px solid rgba(139,92,246,0.28); }
  .status-q3::before    { background:var(--q3); }
  .status-q4    { background:var(--q4-bg);   color:var(--q4);   border:1px solid rgba(236,72,153,0.28); }
  .status-q4::before    { background:var(--q4); }
  .status-nohis { background:var(--nohis-bg);color:var(--nohis);border:1px solid rgba(239,68,68,0.28); }
  .status-nohis::before { background:var(--nohis); }
  .status-cbb   { background:var(--cbb-bg);  color:var(--cbb);  border:1px solid rgba(6,182,212,0.28); }
  .status-cbb::before   { background:var(--cbb); }
  .status-other { background:rgba(100,116,139,0.12); color:var(--slate-400); border:1px solid rgba(100,116,139,0.2); }
  .status-other::before { background:var(--slate-400); }

  /* No results */
  .empty { display:none; text-align:center; padding:56px 20px; color:var(--slate-400); }
  .empty svg { opacity:0.25; margin-bottom:14px; }
  .empty p { font-size:0.9rem; }

  /* Scrollbar */
  ::-webkit-scrollbar { width:5px; height:5px; }
  ::-webkit-scrollbar-track { background: var(--slate-800); }
  ::-webkit-scrollbar-thumb { background: var(--slate-600); border-radius:3px; }
  ::-webkit-scrollbar-thumb:hover { background: var(--accent); }

  /* Responsive */
  @media (max-width: 700px) {
    .header, .controls, .table-wrap, .legend { padding-left:16px; padding-right:16px; }
    .search-wrap { max-width:100%; min-width:0; flex:1 1 100%; }
    .filter-select { flex:1; min-width:0; }
    .counter { flex:1 1 100%; margin-left:0; text-align:right; }
    .header h1 { font-size:1.3rem; }
  }
</style>
</head>
<body>

<header class="header">
  <div class="header-inner">
    <h1>BBIS <em>Integration</em> Sites Dashboard</h1>
    <p>Hospital Information System &mdash; Integration Status Tracker</p>
    <div class="header-chips">
      <span class="chip"><span class="chip-dot"></span>Live Data</span>
      <span class="chip">273 Sites Total</span>
      <span class="chip">23 Regions</span>
    </div>
  </div>
</header>

<div class="controls">
  <div class="search-wrap">
    <svg class="search-icon" width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2">
      <circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>
    </svg>
    <input type="text" id="searchInput" placeholder="Search by site name, code, region, HIS..." autocomplete="off" spellcheck="false">
  </div>
  <select id="regionFilter" class="filter-select">
    <option value="">All Regions</option>
    ${regionOptions}
  </select>
  <select id="statusFilter" class="filter-select">
    <option value="">All Statuses</option>
    ${statusOptions}
  </select>
  <div class="counter">Showing <strong id="visCount">273</strong> of <strong>273</strong> sites</div>
</div>

<div class="legend">
  <span class="legend-lbl">Status Key:</span>
  <span class="status-badge status-done">Done</span>
  <span class="status-badge status-q1">Q1 2026</span>
  <span class="status-badge status-q2">Q2 2026</span>
  <span class="status-badge status-q3">Q3 2026</span>
  <span class="status-badge status-q4">Q4 2026</span>
  <span class="status-badge status-nohis">No HIS</span>
  <span class="status-badge status-cbb">Central Blood Bank</span>
</div>

<div class="table-wrap">
  <table>
    <thead>
      <tr>
        <th data-col="0"><span>Site Code</span><span class="si"></span></th>
        <th data-col="1"><span>BBIS Site Name</span><span class="si"></span></th>
        <th data-col="2"><span>Region</span><span class="si"></span></th>
        <th data-col="3"><span>HIS</span><span class="si"></span></th>
        <th data-col="4"><span>Integration Status</span><span class="si"></span></th>
      </tr>
    </thead>
    <tbody id="tbody">
      ${tableRows}
    </tbody>
  </table>
  <div class="empty" id="empty">
    <svg width="52" height="52" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.4">
      <circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>
      <line x1="8" y1="11" x2="14" y2="11"/>
    </svg>
    <p>No sites match your search. Try adjusting your filters.</p>
  </div>
</div>

<script>
(function(){
  var searchInput  = document.getElementById('searchInput');
  var regionFilter = document.getElementById('regionFilter');
  var statusFilter = document.getElementById('statusFilter');
  var tbody        = document.getElementById('tbody');
  var empty        = document.getElementById('empty');
  var visCount     = document.getElementById('visCount');
  var table        = tbody.closest('table');
  var rows         = Array.from(tbody.rows);

  function run(){
    var q  = searchInput.value.trim().toLowerCase();
    var rg = regionFilter.value.toLowerCase();
    var st = statusFilter.value.toLowerCase();
    var n  = 0;
    rows.forEach(function(row){
      var show =
        (!q  || row.dataset.name.includes(q) || row.dataset.code.includes(q) || row.dataset.region.includes(q) || row.dataset.his.includes(q) || row.dataset.status.includes(q)) &&
        (!rg || row.dataset.region === rg) &&
        (!st || row.dataset.status === st);
      row.classList.toggle('hidden', !show);
      if(show) n++;
    });
    visCount.textContent = n;
    empty.style.display  = n ? 'none' : 'block';
    table.style.display  = n ? ''     : 'none';
  }

  searchInput .addEventListener('input',  run);
  regionFilter.addEventListener('change', run);
  statusFilter.addEventListener('change', run);

  /* Sorting */
  var sortCol = -1, sortAsc = true;
  document.querySelectorAll('th[data-col]').forEach(function(th){
    th.addEventListener('click', function(){
      var col = +th.dataset.col;
      sortAsc = (sortCol === col) ? !sortAsc : true;
      sortCol = col;
      document.querySelectorAll('th[data-col]').forEach(function(h){ h.className = ''; });
      th.className = sortAsc ? 'asc' : 'desc';
      rows.slice().sort(function(a,b){
        var av = a.cells[col].textContent.trim();
        var bv = b.cells[col].textContent.trim();
        var r  = av.localeCompare(bv, undefined, {numeric:true, sensitivity:'base'});
        return sortAsc ? r : -r;
      }).forEach(function(r){ tbody.appendChild(r); });
    });
  });
})();
</script>
</body>
</html>`;

fs.writeFileSync('Integration_Sites_Dashboard.html', html, 'utf8');
console.log('Done. Rows embedded:', rows.length);
