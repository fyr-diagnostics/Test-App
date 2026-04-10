/* ── Wait for libraries then boot ──────────────────────────────────────── */
(window._libsReady || Promise.resolve()).then(init).catch(err => {
  document.body.innerHTML = `<div style="color:#f06a6a;padding:40px;font-family:sans-serif"><b>Failed to load libraries:</b><br>${err}</div>`;
});

function init() {

/* ── Demo dataset ───────────────────────────────────────────────────────── */
const DEMO_DATA = (() => {
  const genes   = ['BRCA1','TP53','EGFR','MYC','PTEN','KRAS','VHL','RB1','APC','CDH1'];
  const samples = ['Sample_A','Sample_B','Sample_C','Sample_D','Sample_E','Sample_F','Sample_G','Sample_H'];
  const seed = (i) => parseFloat((Math.sin(i * 127.1 + 311.7) * 4).toFixed(3));
  const rows = [];
  genes.forEach((gene, gi) => samples.forEach((sample, si) => {
    rows.push({ Gene: gene, Sample: sample,
      Expression: seed(gi * 8 + si),
      Variance: Math.abs(seed(gi + si * 13)).toFixed(3),
      PValue: (Math.abs(seed(gi * 3 + si * 7)) * 0.05).toFixed(4) });
  }));
  return { rows, columns: ['Gene','Sample','Expression','Variance','PValue'] };
})();

/* ── State ─────────────────────────────────────────────────────────────── */
const state = { rows: [], columns: [], chartType: 'heatmap', theme: 'dark' };

/* ── DOM refs ──────────────────────────────────────────────────────────── */
const btnLoad       = document.getElementById('btn-load');
const fileInput     = document.getElementById('file-input');
const fileNameEl    = document.getElementById('file-name');
const dataSummaryEl = document.getElementById('data-summary');
const colControls   = document.getElementById('column-controls');
const chartTitle    = document.getElementById('chart-title');
const colorscale    = document.getElementById('colorscale');
const themeSelect   = document.getElementById('theme');
const btnExportPng  = document.getElementById('btn-export-png');
const btnExportSvg  = document.getElementById('btn-export-svg');
const plotContainer = document.getElementById('plot-container');
const statusMsg     = document.getElementById('status-msg');

const isElectron = !!(window.electronAPI);

/* ── Utility ────────────────────────────────────────────────────────────── */
function setStatus(msg, type = '') { statusMsg.textContent = msg; statusMsg.className = 'status-msg' + (type ? ` ${type}` : ''); }
function basename(p) { return (p || '').replace(/\\/g, '/').split('/').pop(); }
function isNumericColumn(col) {
  const s = state.rows.slice(0, 50).map(r => r[col]).filter(v => v !== '' && v != null);
  return s.length > 0 && s.every(v => !isNaN(parseFloat(v)));
}
function numericCols()     { return state.columns.filter(isNumericColumn); }
function categoricalCols() { return state.columns; }

/* ── Ingest ─────────────────────────────────────────────────────────────── */
function ingestParsed(rows, columns, name) {
  if (!rows.length) { setStatus('File appears to be empty.', 'error'); return; }
  state.rows = rows; state.columns = columns;
  fileNameEl.textContent    = name;
  dataSummaryEl.textContent = `${rows.length.toLocaleString()} rows · ${columns.length} columns`;
  buildColumnControls();
  renderChart();
  setStatus('File loaded.', 'success');
  setTimeout(() => setStatus(''), 3000);
}

function parseCsvText(text, ext) {
  const r = Papa.parse(text, { header: true, skipEmptyLines: true, dynamicTyping: false, delimiter: ext === '.tsv' ? '\t' : undefined });
  return { rows: r.data, columns: r.meta.fields || [] };
}
function parseExcelBuffer(buffer) {
  const wb = XLSX.read(new Uint8Array(buffer), { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
  return { rows, columns: rows.length ? Object.keys(rows[0]) : [] };
}

/* ── Load: Electron ─────────────────────────────────────────────────────── */
async function loadViaElectron() {
  setStatus('Opening…');
  const result = await window.electronAPI.openFile();
  if (!result) { setStatus(''); return; }
  try {
    let rows, columns;
    if (result.encoding === 'base64') {
      const bin = atob(result.data); const buf = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) buf[i] = bin.charCodeAt(i);
      ({ rows, columns } = parseExcelBuffer(buf.buffer));
    } else {
      ({ rows, columns } = parseCsvText(result.data, result.ext));
    }
    ingestParsed(rows, columns, basename(result.filePath));
  } catch (e) { setStatus(`Error: ${e.message}`, 'error'); }
}

/* ── Load: Browser ──────────────────────────────────────────────────────── */
function loadViaBrowser(file) {
  const ext = '.' + file.name.split('.').pop().toLowerCase();
  const reader = new FileReader();
  reader.onload = e => {
    try {
      let rows, columns;
      if (ext === '.xlsx' || ext === '.xls') ({ rows, columns } = parseExcelBuffer(e.target.result));
      else ({ rows, columns } = parseCsvText(e.target.result, ext));
      ingestParsed(rows, columns, file.name);
    } catch (err) { setStatus(`Error: ${err.message}`, 'error'); }
  };
  if (ext === '.xlsx' || ext === '.xls') reader.readAsArrayBuffer(file);
  else reader.readAsText(file);
}

btnLoad.addEventListener('click', () => {
  if (isElectron) { loadViaElectron(); } else { fileInput.value = ''; fileInput.click(); }
});
fileInput.addEventListener('change', () => { if (fileInput.files.length) loadViaBrowser(fileInput.files[0]); });

document.querySelector('.canvas').addEventListener('dragover', e => e.preventDefault());
document.querySelector('.canvas').addEventListener('drop', e => { e.preventDefault(); if (e.dataTransfer.files[0]) loadViaBrowser(e.dataTransfer.files[0]); });

/* ── Chart type buttons ─────────────────────────────────────────────────── */
document.querySelectorAll('.chart-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.chart-btn').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    state.chartType = btn.dataset.type;
    document.getElementById('colorscale-row').style.display = state.chartType === 'heatmap' ? '' : 'none';
    buildColumnControls();
    if (state.rows.length) renderChart();
  });
});

chartTitle.addEventListener('input',   () => { if (state.rows.length) renderChart(); });
colorscale.addEventListener('change',  () => { if (state.rows.length) renderChart(); });
themeSelect.addEventListener('change', () => {
  state.theme = themeSelect.value;
  document.body.classList.toggle('light', state.theme === 'light');
  if (state.rows.length) renderChart();
});

/* ── Column selector UI ─────────────────────────────────────────────────── */
function makeSelect(id, label, options, value) {
  const wrap = document.createElement('div'); wrap.className = 'field-group';
  const lbl = document.createElement('label'); lbl.className = 'field-label'; lbl.textContent = label; lbl.setAttribute('for', id);
  const sel = document.createElement('select'); sel.id = id; sel.className = 'select-input';
  options.forEach(opt => { const o = document.createElement('option'); o.value = opt; o.textContent = opt; if (opt === value) o.selected = true; sel.appendChild(o); });
  sel.addEventListener('change', () => { if (state.rows.length) renderChart(); });
  wrap.appendChild(lbl); wrap.appendChild(sel); return wrap;
}
function getVal(id) { const el = document.getElementById(id); return el ? el.value : null; }

function buildColumnControls() {
  colControls.innerHTML = '';
  const nc = numericCols(), cc = categoricalCols(), t = state.chartType;
  if (t === 'heatmap') {
    colControls.appendChild(makeSelect('hm-row', 'Row Axis',    ['(auto: correlation)', ...cc], '(auto: correlation)'));
    colControls.appendChild(makeSelect('hm-col', 'Column Axis', ['(auto: correlation)', ...cc], cc.length > 1 ? cc[1] : cc[0]));
    colControls.appendChild(makeSelect('hm-val', 'Value',       ['(count)', ...nc], nc[0] || '(count)'));
  } else if (t === 'line' || t === 'scatter') {
    colControls.appendChild(makeSelect('xy-x',     'X Axis',                 cc,                cc[0]));
    colControls.appendChild(makeSelect('xy-y',     'Y Axis',                 [...nc, ...cc.filter(c => !nc.includes(c))], nc[0] || cc[0]));
    colControls.appendChild(makeSelect('xy-color', 'Color Group (optional)', ['(none)', ...cc], '(none)'));
  } else if (t === 'bar') {
    colControls.appendChild(makeSelect('bar-x',     'X Axis (categories)',   cc,                cc[0]));
    colControls.appendChild(makeSelect('bar-y',     'Y Axis (values)',       [...nc, ...cc.filter(c => !nc.includes(c))], nc[0] || cc[0]));
    colControls.appendChild(makeSelect('bar-color', 'Color Group (optional)',['(none)', ...cc], '(none)'));
  } else if (t === 'histogram') {
    colControls.appendChild(makeSelect('hist-x', 'Column', [...nc, ...cc.filter(c => !nc.includes(c))], nc[0] || cc[0]));
  }
}

/* ── Layout & render ────────────────────────────────────────────────────── */
function plotLayout(title) {
  const dark = state.theme === 'dark';
  return {
    title: { text: title || '', font: { color: dark ? '#e0e0f0' : '#1a1a2e', size: 15 } },
    paper_bgcolor: dark ? '#0f0f1a' : '#f4f4f8',
    plot_bgcolor:  dark ? '#12122a' : '#ffffff',
    font: { color: dark ? '#b0b0d0' : '#333', size: 12 },
    xaxis: { gridcolor: dark ? '#2a2a4a' : '#e0e0ee', zerolinecolor: dark ? '#3a3a5a' : '#c0c0d0' },
    yaxis: { gridcolor: dark ? '#2a2a4a' : '#e0e0ee', zerolinecolor: dark ? '#3a3a5a' : '#c0c0d0' },
    margin: { t: 60, r: 30, b: 60, l: 60 },
    autosize: true,
  };
}
const CFG = { responsive: true, displayModeBar: true, displaylogo: false };

function renderChart() {
  let traces = [];
  const t = state.chartType, scale = colorscale.value;
  try {
    if      (t === 'heatmap')   traces = buildHeatmap(scale);
    else if (t === 'line')      traces = buildLineSeries();
    else if (t === 'scatter')   traces = buildScatterSeries();
    else if (t === 'bar')       traces = buildBarSeries();
    else if (t === 'histogram') traces = buildHistogram();
  } catch (err) { setStatus(`Chart error: ${err.message}`, 'error'); return; }
  if (!traces || !traces.length) return;
  Plotly.react(plotContainer, traces, plotLayout(chartTitle.value.trim()), CFG);
}

/* ── Chart builders ─────────────────────────────────────────────────────── */
function buildHeatmap(scale) {
  const rowCol = getVal('hm-row'), colCol = getVal('hm-col'), valCol = getVal('hm-val');
  if (!rowCol || rowCol === '(auto: correlation)') {
    const nc = numericCols();
    if (nc.length < 2) throw new Error('Need ≥2 numeric columns for correlation matrix.');
    return [{ type:'heatmap', z: nc.map(a => nc.map(b => pearson(a,b))), x: nc, y: nc, colorscale: scale, zmin:-1, zmax:1 }];
  }
  const rowVals = [...new Set(state.rows.map(r => String(r[rowCol])))].sort();
  const colVals = [...new Set(state.rows.map(r => String(r[colCol])))].sort();
  const matrix = rowVals.map(rv => colVals.map(cv => {
    const m = state.rows.filter(r => String(r[rowCol])===rv && String(r[colCol])===cv);
    if (valCol === '(count)') return m.length;
    const nums = m.map(r => parseFloat(r[valCol])).filter(v => !isNaN(v));
    return nums.length ? nums.reduce((a,b)=>a+b,0)/nums.length : null;
  }));
  return [{ type:'heatmap', z: matrix, x: colVals, y: rowVals, colorscale: scale }];
}

function pearson(colA, colB) {
  const pairs = state.rows.map(r=>[parseFloat(r[colA]),parseFloat(r[colB])]).filter(([a,b])=>!isNaN(a)&&!isNaN(b));
  const n = pairs.length; if (n<2) return 0;
  const ma = pairs.reduce((s,p)=>s+p[0],0)/n, mb = pairs.reduce((s,p)=>s+p[1],0)/n;
  let num=0,da2=0,db2=0;
  for (const [a,b] of pairs) { const da=a-ma,db=b-mb; num+=da*db; da2+=da*da; db2+=db*db; }
  const d = Math.sqrt(da2*db2); return d===0?0:Math.round((num/d)*1000)/1000;
}

function buildLineSeries()    { return buildXySeries('lines'); }
function buildScatterSeries() { return buildXySeries('markers'); }
function buildXySeries(mode) {
  const xCol=getVal('xy-x'), yCol=getVal('xy-y'), cCol=getVal('xy-color');
  if (!xCol||!yCol) return [];
  if (!cCol||cCol==='(none)') return [{ type:'scatter', mode, x:state.rows.map(r=>r[xCol]), y:state.rows.map(r=>parseFloat(r[yCol])), name:yCol }];
  return Object.entries(groupBy(state.rows,cCol)).map(([grp,rows])=>({ type:'scatter', mode, name:grp, x:rows.map(r=>r[xCol]), y:rows.map(r=>parseFloat(r[yCol])) }));
}

function buildBarSeries() {
  const xCol=getVal('bar-x'), yCol=getVal('bar-y'), cCol=getVal('bar-color');
  if (!xCol||!yCol) return [];
  const agg = rows => { const a={}; rows.forEach(r=>{ const k=String(r[xCol]); const v=parseFloat(r[yCol]); a[k]=(a[k]||0)+(isNaN(v)?0:v); }); const ks=Object.keys(a).sort(); return {keys:ks,vals:ks.map(k=>a[k])}; };
  if (!cCol||cCol==='(none)') { const {keys,vals}=agg(state.rows); return [{type:'bar',x:keys,y:vals,name:yCol}]; }
  return Object.entries(groupBy(state.rows,cCol)).map(([grp,rows])=>{ const {keys,vals}=agg(rows); return {type:'bar',name:grp,x:keys,y:vals}; });
}

function buildHistogram() {
  const col=getVal('hist-x'); if(!col) return [];
  return [{ type:'histogram', x:state.rows.map(r=>r[col]), name:col, marker:{color:'rgba(124,106,247,0.75)',line:{color:'rgba(124,106,247,1)',width:1}} }];
}

function groupBy(rows,col) { return rows.reduce((acc,r)=>{ const k=String(r[col]); (acc[k]=acc[k]||[]).push(r); return acc; },{}); }

/* ── Export ─────────────────────────────────────────────────────────────── */
async function exportFigure(format) {
  if (!state.rows.length) { setStatus('No chart to export.', 'error'); return; }
  setStatus('Exporting…');
  const title = (chartTitle.value.trim()||'figure').replace(/[^a-z0-9_\-]/gi,'_');
  try {
    if (isElectron) {
      let dataUrl;
      if (format==='svg') { dataUrl = atob((await Plotly.toImage(plotContainer,{format:'svg',width:1200,height:800})).replace('data:image/svg+xml;base64,','')); }
      else { dataUrl = await Plotly.toImage(plotContainer,{format:'png',width:1200,height:800,scale:2}); }
      const r = await window.electronAPI.saveImage({defaultName:`${title}.${format}`,format,dataUrl});
      setStatus(r.success ? `Saved: ${basename(r.filePath)}` : (r.error||'Cancelled.'), r.success?'success':r.error?'error':'');
    } else {
      const dataUrl = await Plotly.toImage(plotContainer,{format:format==='svg'?'svg':'png',width:1200,height:800,scale:2});
      const a=document.createElement('a'); a.href=dataUrl; a.download=`${title}.${format}`; a.click();
      setStatus(`Downloaded: ${title}.${format}`,'success');
    }
  } catch (err) { setStatus(`Export error: ${err.message}`,'error'); }
  setTimeout(()=>setStatus(''),4000);
}

btnExportPng.addEventListener('click', () => exportFigure('png'));
btnExportSvg.addEventListener('click', () => exportFigure('svg'));
window.addEventListener('resize', () => { if (state.rows.length) Plotly.Plots.resize(plotContainer); });

/* ── Auto-load demo on startup ──────────────────────────────────────────── */
ingestParsed(DEMO_DATA.rows, DEMO_DATA.columns, 'demo_gene_expression.csv');
chartTitle.value = 'Gene Expression Heatmap (Demo)';
setTimeout(() => {
  const r=document.getElementById('hm-row'), c=document.getElementById('hm-col'), v=document.getElementById('hm-val');
  if (r) r.value='Gene'; if (c) c.value='Sample'; if (v) v.value='Expression';
  renderChart();
}, 0);

} // end init()
