{
/* ZF Supplier Scorecard – section 8 dashboard.
   Data: data.json exported (values only) from ZF_Supplier_Database.xlsx; map.json = pre-projected country shapes.
   Modules are registered in MODULES; a future "Sourcing simulation" module plugs in the same way. */
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const QUADS = ['Strategic','Leverage','Bottleneck','Non-critical'];
const TIERS = ['A','B','C','D'];
const AREAS = ['Quality','Delivery','Cost','Innovation','Compliance & ESG','Risk'];
const TCOL = {A:'var(--tA)',B:'var(--tB)',C:'var(--tC)',D:'var(--tD)'};
const QCOL = {Strategic:'var(--strat)',Leverage:'var(--lev)',Bottleneck:'var(--bot)','Non-critical':'var(--non)'};
const RCOL = {Green:'var(--g)',Amber:'var(--a)',Red:'var(--r)'};
const PLANTS = ['Korea','Argentina','Hungary'];
const TAGS = {
  R:['Research','Team research from public sources: supplier names, countries, parent companies, products, raw materials, plant countries.'],
  A:['Assumption','Market-based assumption or team judgement: unit prices, volumes, budgets, country risk, Kraljic judgement scores, weights and thresholds. Not ZF data.'],
  C:['Calculated','Calculated by the workbook formulas from the inputs (spend, shares, scores, quadrants, Supplier Performance Index, classifications, risk index).'],
  S:['Simulated demo','Illustrative performance data simulated within public benchmark ranges (deliveries, incidents, KPI inputs, certificates, contracts). It does not describe the real company.']};
const ic = t => `<span class="src" tabindex="0" data-tip="${esc(t)}">ⓘ</span>`;
const tag = (...k) => ic('<b>Data types</b><br>' + k.map(x => '● ' + TAGS[x][0]).join('<br>'));
const tagFull = (...k) => `<span class="tags">${k.map(x => `<span class="tag ${x}" data-tip="${esc(TAGS[x][1])}">${TAGS[x][0]}</span>`).join('')}</span>`;
const money = v => v == null || isNaN(v) ? '—' : Math.abs(v) >= 1e9 ? '$' + (v/1e9).toFixed(2) + 'B' : Math.abs(v) >= 1e6 ? '$' + (v/1e6).toFixed(1) + 'M' : Math.abs(v) >= 1e3 ? '$' + Math.round(v/1e3) + 'k' : '$' + Math.round(v);
const pct = (v, d = 1) => v == null || isNaN(v) ? '—' : (v*100).toFixed(d) + '%';
const num = (v, d = 0) => v == null || isNaN(v) ? '—' : Number(v).toLocaleString('en-US', {minimumFractionDigits:d, maximumFractionDigits:d});
const qp = q => q ? `<span class="pill q-${q}">${esc(q)}</span>` : '<span class="pend">—</span>';
const tp = t => t ? `<span class="pill t-${t}">Classification ${t}</span>` : '—';
const rp = r => r ? `<span class="pill r-${r}">${r}</span>` : '—';
const zp = z => z ? `<span class="pill ${z === 'A' ? 'z-A' : z === 'R' ? 'z-R' : 'z-Rs'}">${esc(z)}</span>` : '—';
const pend = (t = 'Pending Assessment') => `<span class="pend" data-tip="Not rated yet. Soft factors are judgements by people (at ZF, the buyer and engineer of the part-family team). We have no such judgement, so nothing is scored.">${t}</span>`;
const supLink = s => `<a data-go="supplier-${s.id}">${esc(s.name)}</a>`;
const catId = code => 'category-' + code.replace('.', '-');
const catLink = code => `<a data-go="${catId(code)}">${esc(C[code]?.name || code)}</a>`;
const prodLink = p => p ? `<a data-go="product-${p.id}">${esc(p.name)}</a>` : '<span class="mini">Plant service (indirect)</span>';
const sum = (a, f) => a.reduce((t, x) => t + (+f(x) || 0), 0);
const by = (f, dir = 1) => (a, b) => { const x = f(a), y = f(b); return (x == null) - (y == null) || (x < y ? -dir : x > y ? dir : 0); };
const tierOf = spi => spi >= 85 ? 'A' : spi >= 70 ? 'B' : spi >= 55 ? 'C' : 'D';

let D, MAP, S = {}, C = {}, P = {}, LBS = {}, LBP = {}, DEL = {}, INC = {}, PLK = {}, LOGBY = {}, ELIG = {}, MONTHS = [], KPI = {};
const ST = {f:{plant:'',country:'',l1:'',l2:'',kq:'',cq:'',tier:'',risk:'',period:'12M',q:''}, sort:{}, open:{}, ui:{bub:'cat',trend:'del',drv:'All',cell:null,act:'All',spendq:'both'}};
const OBS = [];

/* ---------- data load ---------- */
Promise.all([fetch('data.json').then(r => r.json()), fetch('map.json').then(r => r.json())]).then(([d, m]) => {
  D = d; MAP = m;
  D.suppliers.forEach(s => S[s.id] = s);
  D.categories.forEach(c => C[c.code] = c);
  D.products.forEach(p => P[p.id] = p);
  D.kpis.forEach((k, i) => { k.i = i; KPI[k.key] = k; });
  D.lines.forEach(l => { (LBS[l.sup] ||= []).push(l); (LBP[l.prod] ||= []).push(l); });
  const ci = Object.fromEntries(D.deliveriesCols.map((c, i) => [c, i]));
  D.deliveries.forEach(r => { const o = {}; for (const k in ci) o[k] = r[ci[k]]; (DEL[o.sup] ||= []).push(o); });
  Object.values(DEL).forEach(a => a.sort(by(x => x.month)));
  MONTHS = [...new Set(D.deliveries.map(r => r[0]))].sort();
  D.incidents.forEach(i => (INC[i.sup] ||= []).push(i));
  D.productLineKpis.forEach(k => (PLK[k.sup] ||= []).push(k));
  D.actionLog.forEach(a => (LOGBY[a.sup] ||= []).push(a));
  D.eligibility.forEach(e => ELIG[e.id] = e);
  D.suppliers.forEach(s => { s.alerts = alertsOf(s); s.catQ = C[s.l2]?.quadrant; });
  buildNav(); buildFilters(); route();
}).catch(e => { $('#view').innerHTML = `<div class="warnbox">The data files could not be loaded (${esc(e.message)}).</div>`; });

/* ---------- filters ---------- */
const mLabel = m => new Date(m + '-01T00:00:00').toLocaleString('en-US', {month:'short', year:'2-digit'});
const PERIODS = () => [['12M','Last 12 months'],['6M','Last 6 months'],['3M','Last 3 months'],
  ['Q1', `${mLabel(MONTHS[0])} – ${mLabel(MONTHS[2])}`],['Q2', `${mLabel(MONTHS[3])} – ${mLabel(MONTHS[5])}`],['Q3', `${mLabel(MONTHS[6])} – ${mLabel(MONTHS[8])}`],['Q4', `${mLabel(MONTHS[9])} – ${mLabel(MONTHS[11])}`]];
function periodMonths() {
  const p = ST.f.period, n = MONTHS.length;
  if (p === '6M') return MONTHS.slice(n - 6);
  if (p === '3M') return MONTHS.slice(n - 3);
  if (/^Q\d$/.test(p)) { const q = +p[1] - 1; return MONTHS.slice(q * 3, q * 3 + 3); }
  return MONTHS;
}
const periodLabel = () => PERIODS().find(p => p[0] === ST.f.period)[1];
function buildFilters() {
  const uniq = a => [...new Set(a.filter(Boolean))].sort();
  const opt = (id, label, list, all = 'All') => `<label>${label}<select id="f-${id}" data-f="${id}"><option value="">${all}</option>${list.map(o => Array.isArray(o) ? `<option value="${esc(o[0])}">${esc(o[1])}</option>` : `<option>${esc(o)}</option>`).join('')}</select></label>`;
  const l2 = D.categories.filter(c => !ST.f.l1 || c.l1 === ST.f.l1).map(c => [c.code, c.code + ' ' + c.name]);
  $('#filters').innerHTML =
    opt('plant', 'ZF plant', PLANTS) + opt('country', 'Supplier country', uniq(D.suppliers.map(s => s.country))) +
    opt('l1', 'Category L1', uniq(D.categories.map(c => c.l1))) + opt('l2', 'Category L2', l2) +
    opt('cq', 'Category quadrant', QUADS) + opt('kq', 'Supplier Kraljic', QUADS) +
    opt('tier', 'Performance classification', TIERS.map(t => [t, 'Classification ' + t])) + opt('risk', 'Risk level', ['Green','Amber','Red']) +
    `<label>Period<select id="f-period" data-f="period">${PERIODS().map(p => `<option value="${p[0]}">${p[1]}</option>`).join('')}</select></label>` +
    `<label>Find supplier<input id="f-q" data-f="q" type="search" placeholder="Name or ID"></label><button class="reset" id="resetF">Reset</button>`;
  for (const k in ST.f) { const el = $('#f-' + k); if (el) el.value = ST.f[k]; }
}
document.addEventListener('change', e => {
  if (e.target.id === 'catSel') { location.hash = e.target.value ? catId(e.target.value) : 'category'; return; }
  const k = e.target.dataset.f; if (!k) return;
  ST.f[k] = e.target.value;
  if (k === 'l1') { ST.f.l2 = ''; buildFilters(); }
  ST.ui.cell = null; render();
});
document.addEventListener('input', e => { if (e.target.id === 'f-q') { ST.f.q = e.target.value.trim(); clearTimeout(window.__qt); window.__qt = setTimeout(render, 220); } });
document.addEventListener('click', e => {
  const cl = e.target.closest('[data-clr]');
  if (cl) { const k = cl.dataset.clr; ST.f[k] = ''; if (k === 'l1') ST.f.l2 = ''; buildFilters(); render(); return; }
  if (e.target.id === 'resetF') { ST.f = {plant:'',country:'',l1:'',l2:'',kq:'',cq:'',tier:'',risk:'',period:'12M',q:''}; buildFilters(); render(); }
  const g = e.target.closest('[data-go]'); if (g) { e.preventDefault(); location.hash = g.dataset.go; $('#side').classList.remove('open'); }
  const u = e.target.closest('[data-ui]'); if (u) { const [k, v] = u.dataset.ui.split(':'); ST.ui[k] = v === '' ? null : v; if (k === 'drv') ST.ui.cell = null; render(true); }
  const t = e.target.closest('th[data-sort]'); if (t) { const [id, k] = t.dataset.sort.split('|'); const o = ST.sort[id] || {}; ST.sort[id] = {k, d: o.k === k ? -o.d : (TBL[id].cols.find(c => c.k === k).n ? -1 : 1)}; drawTable(id); }
  if (e.target.id === 'menuBtn') $('#side').classList.toggle('open');
  if (e.target.id === 'fBtn') document.querySelector('.topbar').classList.toggle('fopen');
});
function supOK(s, skip = '') {
  const f = ST.f;
  if (f.plant && skip !== 'plant' && !(LBS[s.id] || []).some(l => l.plant === f.plant)) return false;
  if (f.country && s.country !== f.country) return false;
  if (f.l1 && skip !== 'l1' && s.l1 !== f.l1) return false;
  if (f.l2 && skip !== 'l2' && s.l2 !== f.l2) return false;
  if (f.cq && skip !== 'cq' && s.catQ !== f.cq) return false;
  if (f.kq && s.kraljic !== f.kq) return false;
  if (f.tier && s.tier !== f.tier) return false;
  if (f.risk && s.riskLevel !== f.risk) return false;
  if (f.q) { const q = f.q.toLowerCase(); if (!s.name.toLowerCase().includes(q) && !s.id.toLowerCase().includes(q)) return false; }
  return true;
}
const sups = () => D.suppliers.filter(s => supOK(s));
const spendOf = s => ST.f.plant ? sum((LBS[s.id] || []).filter(l => l.plant === ST.f.plant), l => l.spend) : s.spend;
function activeText() {
  const f = ST.f, a = [];
  const nm = {plant:'Plant',country:'Country',l1:'L1',l2:'L2',cq:'Category quadrant',kq:'Supplier Kraljic',tier:'Classification',risk:'Risk',q:'Search'};
  for (const k in nm) if (f[k]) a.push(`<span class="ftag"><span><i>${nm[k]}</i> ${esc(k === 'l2' ? f.l2 + ' ' + (C[f.l2]?.name || '') : f[k])}</span><button data-clr="${k}" aria-label="Remove filter ${nm[k]}">×</button></span>`);
  const n = sups().length;
  return `<span class="cnt">${n} of ${D.suppliers.length} suppliers</span>${a.join('')}<span class="note2">Period: ${periodLabel()}${f.plant ? ' · spend shown for the ' + esc(f.plant) + ' plant only' : ''}</span>`;
}

/* ---------- period performance (recomputed from the monthly delivery history with the workbook's formulas) ---------- */
function perf(s, months = periodMonths()) {
  const rows = (DEL[s.id] || []).filter(r => months.includes(r.month));
  const dv = sum(rows, r => r.deliveries), un = sum(rows, r => r.units), df = sum(rows, r => r.defects);
  const inc = (INC[s.id] || []).filter(i => months.includes(i.month));
  return {deliveries: dv, otd: dv ? sum(rows, r => r.onTime) / dv * 100 : null, otif: dv ? sum(rows, r => r.otif) / dv * 100 : null,
    lt: dv ? sum(rows, r => r.ltOk) / dv * 100 : null, ppm: un ? df / un * 1e6 : null, pf: sum(rows, r => r.pf), pfCost: sum(rows, r => r.pfCost), inc: inc.length};
}

/* ---------- alerts (brief 8d) – thresholds from the workbook (KPI Catalogue: automatic alerts) ---------- */
function alertsOf(s) {
  const a = [];
  if (s.knockout) a.push({t:'Knockout', sev:'hi', d:`${s.knockout} – classification D regardless of Supplier Performance Index`, src:'Scorecard knockout rule (brief 7f)'});
  if (s.spiChg != null && s.spiChg <= -10) a.push({t:'Performance drop', sev:'hi', d:`Estimated Supplier Performance Index ${s.spiChg} pts Jul→Oct (threshold −10)`, src:'Scorecard alert (estimate)'});
  if (s.ppmAbove === 'Yes') a.push({t:'PPM above target', sev:'md', d:`PPM above the ${KPI.ppm.target} target in Sep and Oct`, src:'Scorecard alert'});
  if (s.otdOct != null && s.otdOct < 90) a.push({t:'Low OTD', sev:'md', d:`OTD ${s.otdOct}% in Oct (threshold 90%)`, src:'Scorecard alert'});
  if (s.iatfDays != null && s.iatfDays >= 0 && s.iatfDays <= 60) a.push({t:'Certificate expiring', sev:'md', d:`IATF 16949 expires in ${s.iatfDays} days`, src:'Scorecard alert'});
  if (s.riskAlert === 'ALERT') a.push({t:'Supply-risk ALERT', sev:'hi', d:`A single risk scores ≥ 15 (P×I); top driver: ${s.topDriver}`, src:'Supply Risk (section 6)'});
  return a;
}

/* ---------- navigation & routing ---------- */
const ICONS = {overview:'<rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/>',
 category:'<path d="m12 3 9 5-9 5-9-5z"/><path d="m3 13 9 5 9-5"/>', supplier:'<rect x="4" y="3" width="16" height="18" rx="1"/><path d="M8 8h8M8 12h8M8 16h5"/>',
 risk:'<path d="M12 3 2 20h20z"/><path d="M12 10v4M12 17.5v.01"/>', plans:'<path d="M9 4h6v3H9z"/><path d="M7 5.5H5V21h14V5.5h-2"/><path d="m9 14 2 2 4-4"/>',
 governance:'<path d="M12 3 4 6v6c0 4.5 3.2 7.8 8 9 4.8-1.2 8-4.5 8-9V6z"/>', process:'<circle cx="5" cy="6" r="2"/><circle cx="19" cy="12" r="2"/><circle cx="5" cy="18" r="2"/><path d="M7 6h6a4 4 0 0 1 4 4v0M7 18h6a4 4 0 0 0 4-4"/>',
 roadmap:'<path d="M5 21V4"/><path d="M5 4h12l-2 4 2 4H5"/>', results:'<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
 suppliers:'<circle cx="9" cy="8" r="3.2"/><path d="M3 20c0-3.3 2.7-6 6-6s6 2.7 6 6"/><path d="M16 5.5a3 3 0 0 1 0 5.5M18 14.5c1.9.8 3 2.7 3 5.5"/>',
 products:'<path d="m12 3 8 4.5v9L12 21l-8-4.5v-9z"/><path d="m4 7.5 8 4.5 8-4.5M12 12v9"/>', method:'<circle cx="12" cy="12" r="9"/><path d="M12 11v6M12 7.5v.01"/>',
 portal:'<rect x="3" y="4" width="18" height="14" rx="1"/><path d="M3 9h18M8 21h8M12 18v3"/>', simulation:'<path d="M4 7h10M18 7h2M4 17h2M10 17h10"/><circle cx="16" cy="7" r="2"/><circle cx="8" cy="17" r="2"/>'};
const MODULES = [
  {grp:'Brief 8b – required pages'},
  {id:'overview', n:'1', label:'Executive overview', render:viewOverview},
  {id:'category', n:'2', label:'Category view', render:viewCategory},
  {id:'supplier', n:'3', label:'Supplier scorecard', render:viewSupplier},
  {id:'risk', n:'4', label:'Risk & actions', render:viewRisk},
  {grp:'Brief 9 – Supplier development'},
  {id:'plans', n:'5', label:'Development plans', render:viewPlans},
  {grp:'Brief 10 – Governance'},
  {id:'governance', n:'6', label:'Governance', render:viewGovernance},
  {grp:'Brief 11 – Process integration'},
  {id:'process', n:'7', label:'Process integration', render:viewProcess},
  {grp:'Brief 12 – Roadmap'},
  {id:'roadmap', n:'8', label:'Implementation roadmap', render:viewRoadmap},
  {grp:'Brief 13 – Results'},
  {id:'results', n:'9', label:'Results & recommendations', render:viewResults},
  {grp:'Explore'},
  {id:'suppliers', n:'S', label:'Supplier directory', render:viewDirectory},
  {id:'products', n:'P', label:'Products & lines', render:viewProducts},
  {id:'method', n:'i', label:'Data & method', render:viewMethod},
  {grp:'Simulation'},
  {id:'simulation', n:'+', label:'Sourcing simulation', render:viewSimulation},
  {id:'portal', n:'+', label:'Supplier portal (concept)', render:viewPortal}];
function buildNav() {
  $('#nav').innerHTML = MODULES.map(m => m.grp ? `<div class="grp">${m.grp}</div>` : `<a data-go="${m.id}" id="nav-${m.id}" class="${m.plan ? 'plan' : ''}"><svg class="ni" viewBox="0 0 24 24" aria-hidden="true">${ICONS[m.id] || ''}</svg>${m.label}${m.plan ? '<span class="soon">later</span>' : ''}</a>`).join('');
  $('#sideFoot').innerHTML = `Baseline ${esc(D.meta.baseline)}<br>As of 31-Oct-2026`;
  const lg = document.querySelector('.brand span'); if (lg) lg.textContent = 'Supplier Classification';
  $('#foot').innerHTML = `<span>Data types</span>${['R', 'A', 'C', 'S'].map(k => `<span class="lg" data-tip="${esc(TAGS[k][1])}"><i class="dot" style="background:var(--s${k})"></i>${TAGS[k][0]}</span>`).join('')}<a data-go="method">Details</a>`;
}
function parseHash() {
  const h = location.hash.slice(1) || 'overview';
  let m;
  if ((m = h.match(/^supplier-(S\d+)$/))) return {page:'supplier', id:m[1]};
  if ((m = h.match(/^category-([DI]\d+)-(\d+)$/))) return {page:'category', id:m[1] + '.' + m[2]};
  if ((m = h.match(/^product-(P\d+)$/))) return {page:'product', id:m[1]};
  return {page: MODULES.some(x => x.id === h) ? h : 'overview'};
}
window.addEventListener('hashchange', () => route());
function route() { render(); $('#view').focus({preventScroll:true}); window.scrollTo(0, 0); }
function render(keepScroll) {
  if (!D) return;
  const y = window.scrollY;
  OBS.splice(0).forEach(o => o.disconnect());
  const r = parseHash();
  document.querySelectorAll('nav a').forEach(a => a.classList.toggle('on', a.dataset.go === (r.page === 'product' ? 'products' : r.page)));
  $('#activeFilters').innerHTML = activeText();
  const mod = r.page === 'product' ? {render:viewProduct} : MODULES.find(m => m.id === r.page);
  $('#view').innerHTML = mod.render(r.id);
  chrome(r);
  document.querySelectorAll('[data-draw]').forEach(el => { const fn = DRAW[el.dataset.draw]; if (fn) { const ro = new ResizeObserver(() => fn(el)); ro.observe(el); OBS.push(ro); } });
  Object.keys(TBL).forEach(id => document.getElementById('tb-' + id) && drawTable(id));
  if (keepScroll) window.scrollTo(0, y);
}
const DRAW = {};
const TABS = [['overview', 'Overview'], ['category', 'Kraljic matrix'], ['suppliers', 'Supplier directory'], ['risk', 'Risk & spend']];
function chrome(r) {
  const v = $('#view');
  v.querySelectorAll('table').forEach(t => { if (!t.closest('.scroll')) { const w = document.createElement('div'); w.className = 'scroll'; t.before(w); w.append(t); } });
  const h = v.querySelector('h1'); if (!h) return;
  const old = v.querySelector('.crumb'); if (old) old.remove();
  const page = r.page, parent = page === 'supplier' ? 'suppliers' : page === 'product' ? 'products' : null;
  const lab = id => (MODULES.find(m => m.id === id) || {}).label || '';
  const cr = `<a data-go="overview">Supplier Scorecard</a> / ${parent ? `<a data-go="${parent}">${lab(parent)}</a>` : lab(page)}`;
  const ph = document.createElement('div'); ph.className = 'phead';
  ph.innerHTML = `<div><div class="cr">${cr}</div></div><div class="pact"><button class="btn pri" data-export title="Download the suppliers in the current selection as CSV">Export CSV</button></div>`;
  h.before(ph); ph.firstElementChild.append(h);
  if (TABS.some(t => t[0] === page)) { const t = document.createElement('div'); t.className = 'tabs'; t.setAttribute('aria-label', 'Views');
    t.innerHTML = TABS.map(x => `<a data-go="${x[0]}" class="${x[0] === page ? 'on' : ''}">${x[1]}</a>`).join(''); ph.after(t); }
}
function exportCSV() {
  const L = sups(), q = v => '"' + String(v ?? '').replace(/"/g, '""') + '"';
  const rows = [['Supplier ID', 'Supplier', 'Country', 'Category code', 'Category', 'Supplier Kraljic', 'Category quadrant', 'Classification', 'Supplier Performance Index', 'Risk level', 'Spend (USD)']]
    .concat(L.map(s => [s.id, s.name, s.country, s.l2, s.l2name, s.kraljic, s.catQ, s.tier, s.spi, s.riskLevel, Math.round(spendOf(s))]));
  const blob = new Blob(['\ufeff' + rows.map(r => r.map(q).join(',')).join('\n')], {type:'text/csv;charset=utf-8'});
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'zf_suppliers_selection.csv'; document.body.appendChild(a); a.click(); a.remove();
}
document.addEventListener('click', e => { if (e.target.closest('[data-export]')) exportCSV(); });
function arcG(frac, color, val, sub) {
  const R = 72, cx = 90, cy = 88, f = Math.max(0, Math.min(.9999, frac || 0)), a = Math.PI * (1 - f), x = cx + R * Math.cos(a), y = cy - R * Math.sin(a);
  return `<svg class="arc" viewBox="0 0 180 108" role="img" aria-label="${esc(val + ' ' + sub)}"><path d="M${cx - R} ${cy} A${R} ${R} 0 0 1 ${cx + R} ${cy}" fill="none" stroke="#E2E6EC" stroke-width="7"/>${f > 0 ? `<path d="M${cx - R} ${cy} A${R} ${R} 0 0 1 ${x.toFixed(2)} ${y.toFixed(2)}" fill="none" stroke="${color}" stroke-width="7"/>` : ''}<text class="gv" x="90" y="78" text-anchor="middle">${val}</text><text class="gs" x="90" y="98" text-anchor="middle">${sub}</text></svg>`;
}
const gcard = (title, arc, foot, link) => `<div class="gc"><div class="gt">${title}</div>${arc}<div class="gf">${foot.map(f => `<div>${f[0]}<b>${f[1]}</b></div>`).join('')}</div>${link ? `<a class="gl" data-go="${link[0]}">${link[1]}</a>` : ''}</div>`;

/* ---------- tables ---------- */
const TBL = {};
function table(id, cols, rows, def) {
  TBL[id] = {cols, rows, click: def?.click};
  if (!ST.sort[id] && def?.sort) ST.sort[id] = def.sort;
  return `<div class="scroll ${def?.box ? 'tbox' : ''}" id="tb-${id}"></div>`;
}
function drawTable(id) {
  const t = TBL[id], el = document.getElementById('tb-' + id); if (!el) return;
  const so = ST.sort[id];
  let rows = t.rows.slice();
  if (so) { const c = t.cols.find(c => c.k === so.k); const f = c.v || (r => r[c.k]); rows.sort(by(f, so.d)); }
  if (!rows.length) { el.innerHTML = '<p class="empty">Nothing matches the current filters.</p>'; return; }
  el.innerHTML = `<table><thead><tr>${t.cols.map(c => `<th class="${c.n ? 'n ' : ''}${c.nosort ? '' : 'sort'}" ${c.nosort ? '' : `data-sort="${id}|${c.k}"`} ${c.tip ? `data-tip="${esc(c.tip)}"` : ''}>${c.l}${so && so.k === c.k ? (so.d > 0 ? ' ▲' : ' ▼') : ''}</th>`).join('')}</tr></thead><tbody>${
    rows.map(r => `<tr ${t.click ? `class="click" data-go="${t.click(r)}"` : ''}>${t.cols.map(c => `<td class="${c.n ? 'n' : ''}">${c.f ? c.f(r) : esc(r[c.k] ?? '')}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
}

/* ---------- small renderers ---------- */
const rateChip = v => v === 'High' || v === 'Medium' || v === 'Low'
  ? `<span class="pill" data-tip="Calculated proxy from our scorecard scores (simulated data). Not a ZF or buyer rating." style="background:color-mix(in srgb,${v === 'High' ? 'var(--g)' : v === 'Medium' ? 'var(--a)' : 'var(--r)'} 16%,var(--panel));color:${v === 'High' ? 'var(--g)' : v === 'Medium' ? 'var(--a)' : 'var(--r)'};font-weight:600">${v}</span> <span class="mini">proxy</span>`
  : pend();
const softTable = (sup) => { const rows = []; let blk = '';
  D.softFactors.forEach((q, i) => { if (q.block !== blk) { blk = q.block; rows.push(`<tr class="sfh"><td colspan="3"><b>${esc(blk)}</b></td></tr>`); }
    const basis = String(q.basis || '').replace(/^Proxy: /, 'Calculated from: ').replace(/^Pending: /, 'Pending – ');
    rows.push(`<tr><td>${esc(q.n)}</td><td>${esc(q.plain)} <span class="mini">${esc(q.q)}</span></td><td>${sup ? rateChip(sup.soft[i]) : `<span class="mini">${esc(basis)}</span>`}</td></tr>`); });
  rows.push(`<tr class="sfh"><td colspan="3"><b>Team criteria (our suggestion, not ZF's)</b></td></tr>`);
  for (const c of D.softCriteria) rows.push(`<tr><td></td><td>${esc(c.name)} <span class="mini">${esc(c.asks)}</span></td><td>${pend()}</td></tr>`);
  return `<div class="scroll"><table><thead><tr><th>#</th><th>Question</th><th>${sup ? 'Rating (Low / Medium / High)' : 'How we get the rating'}</th></tr></thead><tbody>${rows.join('')}</tbody></table></div>`; };
const zfCross = () => { const T = ['A','B','C','D'], Z = ['A','R','R with SBH']; const n = {};
  D.suppliers.forEach(s => { const k = s.tier + '|' + s.zfClass; n[k] = (n[k] || 0) + 1; });
  const rng = {A:'85–100', B:'70–84', C:'55–69', D:'0–54 or a knockout'};
  return `<div class="scroll"><table><thead><tr><th>Our classification</th><th>Performance Index</th>${Z.map(z => `<th class="n">ZF ${z === 'R with SBH' ? 'R with SBH' : z}</th>`).join('')}<th class="n">Total</th></tr></thead><tbody>${T.map(t => `<tr><td>${tp(t)}</td><td>${rng[t]}</td>${Z.map(z => `<td class="n">${n[t + '|' + z] ? '<b>' + n[t + '|' + z] + '</b>' : '<span class="mini">–</span>'}</td>`).join('')}<td class="n"><b>${Z.reduce((a, z) => a + (n[t + '|' + z] || 0), 0)}</b></td></tr>`).join('')}</tbody></table></div>`; };
const panel = (cls, title, sub, tags, body, id = '') => `<section class="p ${cls}" ${id ? `id="${id}"` : ''}>${title || sub || tags ? `<div class="ph"><div>${title ? `<h2>${title}</h2>` : ''}${sub ? `<p>${sub}</p>` : ''}</div><div class="phr">${tags || ''}</div></div>` : ''}${body}</section>`;
const card = (k, v, s, _t, hero = false) => `<div class="card ${hero ? 'hero' : ''}"><div class="k"><span>${k}</span></div><div class="v">${v}</div><div class="s">${s}</div></div>`;
const fold = (id, title, meta, body, open = false) => `<details class="p fold" id="${id}" ${(ST.open[id] ?? open) ? 'open' : ''}><summary><h2>${title}</h2><span class="meta">${meta || ''}</span><span class="car">›</span></summary><div class="fb">${body}</div></details>`;
function bars(items, {fmt = money, max} = {}) {
  const mx = max || Math.max(...items.map(i => i.v), 1);
  return `<div class="bars">${items.map(i => `<div class="bar" ${i.go ? `data-go="${i.go}" style="cursor:pointer"` : ''} data-tip="${esc(i.tip || '')}"><span class="lb">${i.l}</span><span class="tr"><i style="width:${Math.max(0, i.v / mx * 100)}%;background:${i.c || 'var(--blue)'}"></i></span><span class="vl">${i.vl ?? fmt(i.v)}</span></div>`).join('')}</div>`;
}
function stack(items, total) {
  return `<div class="stackbar">${items.filter(i => i.v > 0).map(i => `<i style="width:${i.v / total * 100}%;background:${i.c}" data-tip="${esc(i.tip)}">${i.v / total > .06 ? i.l : ''}</i>`).join('')}</div>`;
}
const heatCls = v => v == null ? 'h0' : 'h' + Math.max(1, Math.min(5, Math.round(v)));
function topBottom(list) {
  const r = list.filter(s => s.spi != null).sort(by(s => s.spi, -1));
  const n = r.length, nt = Math.min(5, Math.ceil(n / 2)), nb = Math.min(5, Math.floor(n / 2));
  return {top: r.slice(0, nt), bottom: r.slice(n - nb).reverse(), n};
}
const rankList = (a, cls) => a.length ? `<ol style="margin:0;padding-left:20px">${a.map(s => `<li>${supLink(s)} <span class="mini">${s.spi} ${s.knockout ? '· knockout' : ''}</span> <span class="pill t-${s.tier}" style="font-size:11px">${s.tier}</span></li>`).join('')}</ol>` : '<p class="mini">—</p>';

/* ---------- charts ---------- */
function kraljicSVG(el) {
  const items = JSON.parse(el.dataset.items), W = el.clientWidth, H = el.clientHeight, m = {l:44, r:14, t:14, b:38};
  const X = v => m.l + (v - 1) / 4 * (W - m.l - m.r), Y = v => H - m.b - (v - 1) / 4 * (H - m.t - m.b);
  const mx = Math.max(...items.map(i => i.z), 1), R = v => 4 + Math.sqrt(v / mx) * Math.min(34, W / 18);
  const lab = W > 520;
  const qr = (x1, x2, y1, y2, fill) => `<rect x="${X(x1)}" y="${Y(y2)}" width="${X(x2) - X(x1)}" height="${Y(y1) - Y(y2)}" fill="${fill}"/>`;
  let s = qr(3, 5, 3, 5, '#EFF6FF') + qr(1, 3, 3, 5, '#F0FDFA') + qr(3, 5, 1, 3, '#FFFBEB') + qr(1, 3, 1, 3, '#F8FAFC');
  for (let v = 1; v <= 5; v++) s += `<line x1="${X(v)}" x2="${X(v)}" y1="${Y(1)}" y2="${Y(5)}" stroke="var(--line)"/><line x1="${X(1)}" x2="${X(5)}" y1="${Y(v)}" y2="${Y(v)}" stroke="var(--line)"/><text class="mono" x="${X(v)}" y="${H - m.b + 16}" text-anchor="middle">${v}</text><text class="mono" x="${m.l - 8}" y="${Y(v) + 4}" text-anchor="end">${v}</text>`;
  s += `<line x1="${X(3)}" x2="${X(3)}" y1="${Y(1)}" y2="${Y(5)}" stroke="#94A3B8"/><line x1="${X(1)}" x2="${X(5)}" y1="${Y(3)}" y2="${Y(3)}" stroke="#94A3B8"/><rect x="${X(1)}" y="${Y(5)}" width="${X(5) - X(1)}" height="${Y(1) - Y(5)}" fill="none" stroke="#CBD5E1"/>`;
  s += `<text x="${(X(1) + X(5)) / 2}" y="${H - 4}" text-anchor="middle">Supply risk (1–5) →</text><text transform="translate(12 ${(Y(1) + Y(5)) / 2}) rotate(-90)" text-anchor="middle">Profit impact (1–5) →</text>`;
  [['Leverage', X(1) + 6, Y(5) + 16, 'start'], ['Strategic', X(5) - 6, Y(5) + 16, 'end'], ['Non-critical', X(1) + 6, Y(1) - 8, 'start'], ['Bottleneck', X(5) - 6, Y(1) - 8, 'end']].forEach(q => s += `<text x="${q[1]}" y="${q[2]}" text-anchor="${q[3]}" class="qt" style="fill:${QCOL[q[0]]};opacity:.85">${q[0]}</text>`);
  const sorted = items.slice().sort(by(i => i.z, -1));
  sorted.forEach(i => s += `<circle cx="${X(i.x)}" cy="${Y(i.y)}" r="${R(i.z)}" fill="${i.c}" fill-opacity="${i.sel === false ? .2 : .82}" stroke="${i.sel ? 'var(--ink)' : '#fff'}" stroke-width="${i.sel ? 2 : 1}" data-tip="${esc(i.tip)}" ${i.go ? `data-go="${i.go}" style="cursor:pointer"` : ''}/>`);
  if (lab) sorted.filter((i, k) => i.sel || (k < 6 && i.sel !== false)).forEach(i => s += `<text class="lbl" x="${X(i.x) + R(i.z) + 4}" y="${Y(i.y) + 4}" style="font-size:11.5px">${esc(i.l)}</text>`);
  el.innerHTML = `<svg>${s}</svg>`;
}
DRAW.kraljic = kraljicSVG;
DRAW.scatter = el => {
  const items = JSON.parse(el.dataset.items), W = el.clientWidth, H = el.clientHeight, m = {l:44, r:14, t:14, b:38};
  const [x0, x1, y0, y1] = [40, 100, 30, 100];
  const X = v => m.l + (v - x0) / (x1 - x0) * (W - m.l - m.r), Y = v => H - m.b - (v - y0) / (y1 - y0) * (H - m.t - m.b);
  const mx = Math.max(...items.map(i => i.z), 1), R = v => 3 + Math.sqrt(v / mx) * Math.min(22, W / 30);
  let s = '';
  for (let v = x0; v <= x1; v += 10) s += `<line x1="${X(v)}" x2="${X(v)}" y1="${Y(y0)}" y2="${Y(y1)}" stroke="var(--line)"/><text x="${X(v)}" y="${H - m.b + 16}" text-anchor="middle">${v}</text>`;
  for (let v = y0; v <= y1; v += 10) s += `<line x1="${X(x0)}" x2="${X(x1)}" y1="${Y(v)}" y2="${Y(v)}" stroke="var(--line)"/><text x="${m.l - 8}" y="${Y(v) + 4}" text-anchor="end">${v}</text>`;
  s += `<rect x="${X(x0)}" y="${Y(70)}" width="${X(65) - X(x0)}" height="${Y(y0) - Y(70)}" fill="var(--r)" opacity=".08"/>`;
  s += `<line x1="${X(65)}" x2="${X(65)}" y1="${Y(y0)}" y2="${Y(y1)}" stroke="var(--a)" stroke-dasharray="4 3"/><line x1="${X(75)}" x2="${X(75)}" y1="${Y(y0)}" y2="${Y(y1)}" stroke="var(--g)" stroke-dasharray="4 3"/><line x1="${X(x0)}" x2="${X(x1)}" y1="${Y(70)}" y2="${Y(70)}" stroke="var(--mute)" stroke-dasharray="4 3"/>`;
  s += `<text x="${X(x0) + 6}" y="${Y(y0) - 8}" style="font-weight:700;fill:var(--r)">Watch first: risky and below classification B</text>`;
  s += `<text x="${(X(x0) + X(x1)) / 2}" y="${H - 4}" text-anchor="middle">Supply Risk Index (higher = safer) →</text><text transform="translate(12 ${(Y(y0) + Y(y1)) / 2}) rotate(-90)" text-anchor="middle">Supplier Performance Index (0–100) →</text>`;
  items.forEach(i => s += `<circle cx="${X(Math.max(x0, i.x))}" cy="${Y(Math.max(y0, i.y))}" r="${R(i.z)}" fill="${i.c}" fill-opacity=".75" stroke="#fff" data-tip="${esc(i.tip)}" data-go="${i.go}" style="cursor:pointer"/>`);
  el.innerHTML = `<svg>${s}</svg>`;
};
DRAW.trend = el => {
  const d = JSON.parse(el.dataset.items), W = el.clientWidth, H = el.clientHeight, m = {l:46, r:16, t:16, b:30};
  const n = d.x.length, X = i => m.l + (n === 1 ? 0 : i / (n - 1)) * (W - m.l - m.r);
  const Y = v => H - m.b - (v - d.min) / (d.max - d.min) * (H - m.t - m.b);
  let s = '';
  const step = (d.max - d.min) / 4;
  for (let k = 0; k <= 4; k++) { const v = d.min + k * step; s += `<line x1="${m.l}" x2="${W - m.r}" y1="${Y(v)}" y2="${Y(v)}" stroke="var(--line)"/><text x="${m.l - 8}" y="${Y(v) + 4}" text-anchor="end">${+v.toFixed(d.dec || 0)}</text>`; }
  d.x.forEach((x, i) => { if (W > 520 || i % 2 === 0) s += `<text x="${X(i)}" y="${H - 10}" text-anchor="middle">${x}</text>`; });
  if (d.target != null) s += `<line x1="${m.l}" x2="${W - m.r}" y1="${Y(d.target)}" y2="${Y(d.target)}" stroke="var(--ink)" stroke-dasharray="5 4" opacity=".6"/><text class="lbl" x="${W - m.r}" y="${Y(d.target) - 6}" text-anchor="end">Target ${d.target}${d.unit || ''}</text>`;
  if (d.band) d.band.forEach(b => s += `<rect x="${X(b[0]) - 4}" y="${m.t}" width="${X(b[1]) - X(b[0]) + 8}" height="${H - m.t - m.b}" fill="var(--blue)" opacity=".07"/>`);
  d.series.forEach(sr => {
    const pts = sr.v.map((v, i) => v == null ? null : [X(i), Y(Math.min(d.max, Math.max(d.min, v)))]);
    if (sr.bar) { const bw = Math.max(4, (W - m.l - m.r) / n * .55); pts.forEach((p, i) => p && (s += `<rect x="${p[0] - bw / 2}" y="${p[1]}" width="${bw}" height="${Y(d.min) - p[1]}" fill="${sr.c}" opacity=".85" data-tip="${esc(d.x[i] + ': ' + sr.name + ' ' + num(sr.v[i], d.dec || 0))}"/>`)); return; }
    s += `<polyline points="${pts.filter(Boolean).map(p => p.join(',')).join(' ')}" fill="none" stroke="${sr.c}" stroke-width="2.4"/>`;
    pts.forEach((p, i) => p && (s += `<circle cx="${p[0]}" cy="${p[1]}" r="3.5" fill="${sr.c}" data-tip="${esc(d.x[i] + ': ' + sr.name + ' ' + num(sr.v[i], d.dec || 0) + (d.unit || ''))}"/>`));
  });
  el.innerHTML = `<svg>${s}</svg>`;
};
function mapSVG(byCountry) {
  const mx = Math.max(...Object.values(byCountry), 1);
  const plantSet = new Set(PLANTS);
  let s = `<path d="${MAP.base}" fill="var(--soft)" stroke="var(--line)" stroke-width=".6"/>`;
  for (const [c, o] of Object.entries(MAP.c)) {
    const v = byCountry[c] || 0;
    if (o.d) s += `<path d="${o.d}" fill="${v ? `color-mix(in srgb,var(--blue) ${18 + 70 * Math.sqrt(v / mx)}%,var(--panel))` : 'var(--soft)'}" stroke="var(--panel)" stroke-width=".7" data-tip="${esc(`<b>${c}</b><br>${v ? money(v) + ' supplier spend' : 'No spend in filter'}${plantSet.has(c) ? '<br>ZF plant country' : ''}`)}"/>`;
  }
  for (const [c, o] of Object.entries(MAP.c)) {
    const v = byCountry[c] || 0;
    if (v) s += `<circle cx="${o.xy[0]}" cy="${o.xy[1]}" r="${3 + Math.sqrt(v / mx) * 20}" fill="#0057B8" fill-opacity=".5" stroke="#fff" stroke-width="1" data-tip="${esc(`<b>${c}</b><br>${money(v)}`)}"/>`;
  }
  PLANTS.forEach(p => { const o = MAP.c[p]; s += `<g><rect x="${o.xy[0] - 5}" y="${o.xy[1] - 5}" width="10" height="10" fill="var(--cyan)" stroke="#fff" transform="rotate(45 ${o.xy[0]} ${o.xy[1]})"/><text class="lbl" x="${o.xy[0] + 10}" y="${o.xy[1] + 18}" style="font-size:13px;font-weight:600">ZF ${p}</text></g>`; });
  return `<div class="mapw"><svg viewBox="0 0 ${MAP.W} ${MAP.H}" role="img" aria-label="Spend by supplier country">${s}</svg></div>`;
}

/* ---------- shared view helpers ---------- */
const scaleBar = (v, segs, marks) => `<div class="scale">${segs.map(g => `<i style="width:${g[1] - g[0]}%;background:${g[2]}"></i>`).join('')}<b style="left:${Math.min(100, Math.max(0, v))}%"></b></div><div class="sticks">${marks.map(m => `<span style="left:${m}%">${m}</span>`).join('')}</div>`;
const TIERSEG = [[0, 55, 'var(--tD)'], [55, 70, 'var(--tC)'], [70, 85, 'var(--tB)'], [85, 100, 'var(--tA)']];
const ZFSEG = [[0, 41, 'var(--tD)'], [41, 75, '#94A3B8'], [75, 100, 'var(--blue)']];
const TIERACT = {A:'Preferred partner: first choice for new business', B:'Approved: agree targeted improvements', C:'Conditional: formal improvement plan', D:'At risk: escalate and hold new business'};
function recAction(s) {
  const k = s.knockout;
  if (k === 'IATF expired') return 'Secure IATF 16949 renewal; hold new business';
  if (k === 'Safety defect at OEM') return 'Containment and 8D; hold new business';
  if (k) return 'Escalate; hold new business';
  if (s.riskAlert === 'ALERT' || s.riskLevel === 'Red') {
    const m = (s.mitigation || '').replace(/^[^:]+:\s*/, '').split(';')[0].trim();
    return m && !/^Monitor/i.test(m) ? (m.length > 90 ? m.slice(0, 88) + '…' : m) : `Review ${s.topDriver} risk`;
  }
  if (s.tier === 'D') return 'Escalate; hold new business';
  if (s.iatfDays != null && s.iatfDays >= 0 && s.iatfDays <= 60) return 'Confirm IATF 16949 renewal';
  if (s.spiChg != null && s.spiChg <= -10) return `Review ${s.weakArea || 'performance'} with the supplier`;
  if (s.otdOct != null && s.otdOct < 90) return 'Agree a delivery recovery plan';
  if (s.ppmAbove === 'Yes') return 'Request 8D on recurring defects';
  return 'Monitor';
}
const prio = s => (s.knockout ? 1000 : 0) + (s.riskAlert ? 300 : 0) + (s.riskLevel === 'Red' ? 200 : 0) + (s.tier === 'D' ? 150 : 0) + s.alerts.filter(a => a.sev === 'hi').length * 50 + s.alerts.filter(a => a.sev === 'md').length * 20 + (s.kraljic === 'Strategic' || s.kraljic === 'Bottleneck' ? 30 : 0);
const issueChips = s => `<span class="chips2">${s.alerts.map(a => `<span class="ic ${a.sev}" data-tip="${esc(a.d)}">${a.t}</span>`).join('')}${s.riskLevel === 'Red' && !s.riskAlert ? '<span class="ic hi" data-tip="Risk index below 65">Red risk</span>' : ''}</span>`;
function attRows(list) {
  if (!list.length) return '<p class="empty">No supplier needs attention in this selection.</p>';
  return `<div class="att-head"><span>Supplier</span><span>Issues</span><span>Recommended action</span><span>Status</span></div>` + list.map(s => `<div class="att ${prio(s) >= 200 ? 'hi' : 'md'}" data-go="supplier-${s.id}"><div class="an"><b>${esc(s.name)}</b><small>${esc(s.l2name)} · ${esc(s.country)}</small></div><div>${issueChips(s)}</div><div class="rec">${esc(recAction(s))}</div><div class="st">${tp(s.tier)} ${rp(s.riskLevel)}</div></div>`).join('');
}
const rkRows = a => a.length ? a.map((s, i) => `<div class="rk" data-go="supplier-${s.id}"><span class="rn">${i + 1}</span><span class="rname">${esc(s.name)}<small>${esc(s.l2name)}${s.knockout ? ' · knockout' : ''}</small></span><span class="rbar"><i style="width:${s.spi}%;background:${TCOL[s.tier]}"></i></span><b>${s.spi}</b><span class="pill t-${s.tier}">${s.tier}</span></div>`).join('') : '<p class="mini">—</p>';

/* ---------- 1 · Executive overview ---------- */
function viewOverview() {
  const L = sups(), tot = sum(L, spendOf), n = L.length;
  if (!n) return '<h1>Executive overview</h1><p class="empty">No supplier matches the filters.</p>';
  const target = s => D.savingsTarget[s.kraljic] || 0;
  const sav = sum(L, s => spendOf(s) * (s.savingsPct || 0)), savT = sum(L, s => spendOf(s) * target(s));
  const avg = sum(L, s => s.spi) / n, wavg = sum(L, s => s.spi * spendOf(s)) / (tot || 1);
  const tc = Object.fromEntries(TIERS.map(t => [t, L.filter(s => s.tier === t)]));
  const withA = L.filter(s => s.alerts.length || s.riskLevel === 'Red');
  const supLevel = ST.f.country || ST.f.kq || ST.f.tier || ST.f.risk || ST.f.q || ST.f.plant;
  const cats = D.categories.filter(c => (!ST.f.l1 || c.l1 === ST.f.l1) && (!ST.f.l2 || c.code === ST.f.l2) && (!ST.f.cq || c.quadrant === ST.f.cq));
  const bud = sum(cats, c => c.budget), cs = sum(cats, c => c.spend);
  const cd = tc.C.length + tc.D.length;
  const per = periodMonths(), dv = sum(L, s => sum((DEL[s.id] || []).filter(x => per.includes(x.month)), x => x.deliveries));
  const otd = dv ? sum(L, s => sum((DEL[s.id] || []).filter(x => per.includes(x.month)), x => x.onTime)) / dv * 100 : null;
  const qBars = key => bars(QUADS.map(q => { const v = sum(L.filter(s => s[key] === q), spendOf); return {l:`${q} <span class="mini">${L.filter(s => s[key] === q).length}</span>`, v, c:QCOL[q], vl:`${money(v)} · ${pct(v / (tot || 1), 0)}`, tip:`<b>${q}</b><br>${money(v)} · ${pct(v / tot)}`}; }));
  const byC = {}; L.forEach(s => byC[s.country] = (byC[s.country] || 0) + spendOf(s));
  const topC = Object.entries(byC).sort((a, b) => b[1] - a[1]);
  const byPlant = PLANTS.map(p => ({l:p, v:sum(L, s => sum((LBS[s.id] || []).filter(l => l.plant === p), l => l.spend)), c:'var(--cyan)'}));
  const tb = topBottom(L);
  const matrix = `<table class="mx"><thead><tr><th></th>${TIERS.map(t => `<th class="n">${t}</th>`).join('')}</tr></thead><tbody>${QUADS.map(q => `<tr><td>${qp(q)}</td>${TIERS.map(t => { const k = L.filter(s => s.kraljic === q && s.tier === t).length; return `<td class="n" style="${k && (t === 'C' || t === 'D') && (q === 'Strategic' || q === 'Bottleneck') ? 'font-weight:700;color:var(--r)' : ''}">${k || '·'}</td>`; }).join('')}</tr>`).join('')}</tbody></table>`;
  const att = withA.slice().sort(by(s => prio(s) * 1e10 + spendOf(s), -1));
  const budTxt = supLevel ? `${n} suppliers` : `${cs - bud >= 0 ? '+' : ''}${pct((cs - bud) / bud)} vs budget`;
  return `<h1>Executive overview</h1>
  <p class="lede">${cd} of ${n} suppliers are below classification B; ${withA.length} need attention.</p>
  <div class="kstrip">
   <div class="ks big"><div class="k">Total spend</div><div class="v">${money(tot)}${supLevel ? '' : `<span class="dl ${cs - bud >= 0 ? 'up' : 'dn'}">${cs - bud >= 0 ? '↑' : '↓'} ${pct(Math.abs((cs - bud) / bud))} vs budget</span>`}</div><div class="s">${n} suppliers · ${pct(sum(L.filter(s => s.di === 'Direct'), spendOf) / (tot || 1), 0)} direct</div></div>
   <div class="ks"><div class="k">Below classification B</div><div class="v">${cd}</div><div class="s">${tc.C.length} classification C · ${tc.D.length} classification D</div></div>
   <div class="ks"><div class="k">Knockouts</div><div class="v">${L.filter(s => s.knockout).length}</div><div class="s">classification D whatever the Supplier Performance Index</div></div>
  </div>
  <div class="cards gauges">
   ${gcard('Average Supplier Performance Index', arcG(avg / 100, 'var(--blue)', num(avg, 1), 'of 100'), [['Spend-weighted', num(wavg, 1)], ['Classification A + B', pct((tc.A.length + tc.B.length) / n, 0)]])}
   ${gcard('Savings vs assumed target*', arcG(sav / (savT || 1), 'var(--lev)', pct(sav / (savT || 1), 0), 'of target'), [['Achieved (simulated) ', money(sav)], ['Assumed target* ', money(savT)], ['* Team assumption, not a ZF target', '']])}
   ${gcard('On-time delivery', arcG((otd || 0) / 100, 'var(--blue)', otd == null ? '—' : num(otd, 1) + '%', periodLabel()), [['Target', KPI.otd ? KPI.otd.target + '%' : '—'], ['Deliveries', num(dv)]])}
   ${gcard('Spend in strategic suppliers', arcG(sum(L.filter(s => s.kraljic === 'Strategic'), spendOf) / (tot || 1), 'var(--strat)', pct(sum(L.filter(s => s.kraljic === 'Strategic'), spendOf) / (tot || 1), 0), 'of total spend'), [['Strategic', L.filter(s => s.kraljic === 'Strategic').length], ['Spend', money(sum(L.filter(s => s.kraljic === 'Strategic'), spendOf))]])}
   ${gcard('Need attention', arcG(withA.length / n, 'var(--tD)', withA.length, `of ${n} suppliers`), [['Red risk', L.filter(s => s.riskLevel === 'Red').length], ['Knockouts', L.filter(s => s.knockout).length]], ['risk', 'View risks & actions'])}
  </div>
  <div class="grid">
   ${panel('c5', 'Suppliers by classification', '', tag('S', 'C'),
     `${stack(TIERS.map(t => ({l:`${t} · ${tc[t].length}`, v:tc[t].length, c:TCOL[t], tip:`<b>Classification ${t}</b><br>${tc[t].length} suppliers · ${money(sum(tc[t], spendOf))}`})), n)}
      <div class="legend" style="margin-bottom:18px">${TIERS.map(t => `<span><i class="dot" style="background:${TCOL[t]}"></i>${t} · ${money(sum(tc[t], spendOf))}</span>`).join('')}</div>
      <h3>Kraljic position × classification ${ic('Red = Strategic or Bottleneck suppliers in classification C or D: first candidates for development plans.')}</h3>${matrix}`)}
   ${panel('c7', 'Spend by Kraljic quadrant', '', tag('A', 'C'),
     `<div class="split"><div><h3>Category quadrant ${ic('What we buy: the quadrant of the category.')}</h3>${qBars('catQ')}</div><div><h3>Supplier position ${ic(`Who we buy from. ${L.filter(s => s.kraljic !== s.catQ).length} of ${n} suppliers differ from their category.`)}</h3>${qBars('kraljic')}</div></div>`)}
   ${panel('c8', 'Spend by supplier country', 'Circle = spend · ◆ ZF plant', tag('R', 'A', 'C'), mapSVG(byC))}
   ${panel('c4', 'Top countries', '', '', `${bars(topC.slice(0, 6).map(([c, v]) => ({l:esc(c), v, tip:`<b>${esc(c)}</b><br>${money(v)} · ${pct(v / tot)}`})))}<h3 style="margin-top:22px">By ZF plant ${ic('Spend on supply lines. Argentina includes ~$150M of catalogue products treated as manufactured.')}</h3>${bars(byPlant)}`)}
   ${panel('c12', 'Top and bottom suppliers by Supplier Performance Index', `Of ${tb.n} suppliers in the selection`, tag('S', 'C'), `<div class="split2"><div><h3 class="g">Top 5</h3>${rkRows(tb.top)}</div><div><h3 class="r">Bottom 5</h3>${rkRows(tb.bottom)}</div></div>`)}
   ${panel('c12', 'Needs attention', `Top 5 of ${withA.length}`, `<a data-go="risk" class="more">All risks & actions →</a>`, attRows(att.slice(0, 5)))}
  </div>`;
}

/* ---------- 2 · Category view ---------- */
function catList(L, cats, open) {
  const rows = cats.map(x => { const ss = L.filter(s => s.l2 === x.code), sp = sum(ss, spendOf); return {x, ss, sp, w:sp ? sum(ss, s => s.spi * spendOf(s)) / sp : null, red:ss.filter(s => s.riskLevel === 'Red').length, al:ss.filter(s => s.alerts.length).length}; }).filter(r => r.ss.length).sort(by(r => r.sp, -1));
  if (!rows.length) return '<p class="empty">No category in this selection.</p>';
  const li = a => a.map(s => `<div class="rk" data-go="supplier-${s.id}"><span class="rname">${esc(s.name)}${s.knockout ? '<small>knockout</small>' : ''}</span><span class="rbar"><i style="width:${s.spi}%;background:${TCOL[s.tier]}"></i></span><b>${s.spi}</b><span class="pill t-${s.tier}">${s.tier}</span></div>`).join('') || '<p class="mini">—</p>';
  return `<div class="clist cscroll"><div class="crow-h"><span>Category</span><span>Quadrant</span><span class="n">Suppliers</span><span class="n">Spend</span><span class="n">Avg Performance Index</span><span class="n">Red risk</span><span></span></div>${rows.map(r => { const id = 'cr-' + r.x.code, o = ST.open[id] ?? open, t = topBottom(r.ss);
    return `<details class="crow" id="${id}" ${o ? 'open' : ''}><summary><span class="nm">${esc(r.x.name)}<small>${r.x.code}</small></span><span>${qp(r.x.quadrant)}</span><span class="n">${r.ss.length}</span><span class="n">${money(r.sp)}</span><span class="n">${r.w != null ? r.w.toFixed(0) : '—'}</span><span class="n">${r.red ? `<span class="pill r-Red">${r.red}</span>` : '<span class="mini">—</span>'}</span><span class="car">›</span></summary>
     <div class="cbody"><div class="split2"><div><h3 class="g">Top</h3>${li(t.top)}</div><div><h3 class="r">Bottom</h3>${li(t.bottom)}</div></div><p class="mini" style="margin:12px 0 0">${r.al} with alerts · <a data-go="${catId(r.x.code)}">Open category →</a></p></div></details>`; }).join('')}</div>`;
}
function viewCategory(code) {
  code = code || ST.f.l2 || '';
  const c = C[code];
  const L = D.suppliers.filter(s => supOK(s, c ? 'l2' : '') && (!c || s.l2 === code));
  const catsF = D.categories.filter(x => (!ST.f.l1 || x.l1 === ST.f.l1) && (!ST.f.cq || x.quadrant === ST.f.cq));
  const select = `<label class="mini">Category&nbsp;<select id="catSel" style="border:1px solid var(--line);border-radius:7px;padding:7px;background:var(--panel);min-height:38px;max-width:100%"><option value="">All categories</option>${catsF.map(x => `<option value="${x.code}" ${x.code === code ? 'selected' : ''}>${x.code} · ${esc(x.name)}</option>`).join('')}</select></label>`;
  let items;
  const supItems = list => list.map(s => ({x:s.sr, y:s.pi, z:spendOf(s), c:TCOL[s.tier], l:s.name, go:'supplier-' + s.id, tip:`<b>${esc(s.name)}</b><br>${s.kraljic} · Supplier Performance Index ${s.spi} · classification ${s.tier}<br>PI ${s.pi} · SR ${s.sr} · ${money(spendOf(s))}`}));
  if (ST.ui.bub === 'sup') items = supItems(L);
  else {
    items = catsF.map(x => { const ss = D.suppliers.filter(s => s.l2 === x.code && supOK(s, 'l2')); const sp = sum(ss, spendOf); const w = sp ? sum(ss, s => s.spi * spendOf(s)) / sp : null;
      return {x:x.sr, y:x.pi, z:x.spend, c:w == null ? 'var(--non)' : TCOL[tierOf(w)], l:x.name, go:catId(x.code), sel:c ? x.code === code : undefined,
        tip:`<b>${esc(x.code)} ${esc(x.name)}</b><br>${x.quadrant} · PI ${x.pi} · SR ${x.sr}<br>${money(x.spend)} · ${ss.length} suppliers${w != null ? `<br>Weighted Supplier Performance Index ${w.toFixed(0)} → classification ${tierOf(w)}` : ''}`}; });
    if (c) items.forEach(i => { if (!i.sel) i.sel = false; });
  }
  const bar = (v, col) => `<span class="mb"><i style="width:${v / 5 * 100}%;background:${col}"></i></span>`;
  const head = c ? `<div class="cards c4" style="margin-bottom:22px">
    <div class="card"><div class="k">Category quadrant ${ic(c.why + '. ' + c.rationale)}</div><div class="v" style="margin:8px 0 10px">${qp(c.quadrant)}</div><div class="mrow">PI ${c.pi}${bar(c.pi, 'var(--blue)')}</div><div class="mrow">SR ${c.sr}${bar(c.sr, 'var(--bot)')}</div></div>
    <div class="card"><div class="k">Sourcing strategy</div><div class="s2">${esc(c.strategy)}</div></div>
    <div class="card"><div class="k">Spend</div><div class="v">${money(c.spend)}</div><div class="s">${pct(c.share)} of total · ABC ${c.abc}</div></div>
    <div class="card"><div class="k">Suppliers</div><div class="v">${L.length}</div><div class="s">Average Supplier Performance Index ${L.length ? (sum(L, s => s.spi) / L.length).toFixed(0) : '—'}</div></div></div>` : '';
  const rank = L.slice().sort(by(s => s.spi, -1));
  const heat = table('heat', [
    {k:'name', l:'Supplier', f:s => `<span class="qd" style="background:${QCOL[s.kraljic]}" data-tip="${s.kraljic}"></span>${supLink(s)}`, v:s => s.name},
    ...AREAS.map((a, i) => ({k:'a' + i, l:a === 'Compliance & ESG' ? 'Compliance' : a, n:true, v:s => s.areas[i], tip:`${a} score (1–5)`,
      f:s => s.areas[i] == null ? '<span class="mini">n/a</span>' : `<span class="hc ${heatCls(s.areas[i])}" data-tip="${esc(`${a}: ${s.areas[i].toFixed(2)} · weight ${pct(D.areaWeights.weights[a][QUADS.indexOf(s.kraljic)], 0)}`)}">${s.areas[i].toFixed(1)}</span>`})),
    {k:'spi', l:'Performance Index', n:true, f:s => `<b>${s.spi}</b>`}, {k:'classification', l:'Classification', f:s => tp(s.tier) + (s.knockout ? ' <span class="mini" data-tip="' + esc(s.knockout) + '">KO</span>' : '')}, {k:'soft', l:'Soft factors', f:s => pend()}], L, {sort:{k:'spi', d:-1}, box:true});
  return `<h1>${c ? esc(c.name) : 'Category view'}</h1>
  <p class="lede">${c ? `${esc(c.l1)} · ${c.code}` : `${catsF.length} categories · ${L.length} suppliers`}</p>
  <div style="margin:0 0 22px">${select}</div>${head}
  <div class="grid">
   ${panel('c7', 'Kraljic bubble chart', 'Size = spend · colour = classification', `<div class="seg"><button data-ui="bub:cat" class="${ST.ui.bub !== 'sup' ? 'on' : ''}">Categories</button><button data-ui="bub:sup" class="${ST.ui.bub === 'sup' ? 'on' : ''}">Suppliers</button></div>`,
     `<div class="fig lg" data-draw="kraljic" data-items="${esc(JSON.stringify(items))}"></div><div class="legend" style="margin-top:10px">${TIERS.map(t => `<span><i class="dot" style="background:${TCOL[t]}"></i>Classification ${t}</span>`).join('')}${ic('Dashed lines: score 3 = high. Category position and size come from the Category Strategy sheet.')}</div>`)}
   ${panel('c5', 'Ranking by Supplier Performance Index', '', tag('S', 'C'), `<div style="max-height:440px;overflow:auto;padding-right:6px">${bars(rank.map(s => ({l:esc(s.name), v:s.spi, c:TCOL[s.tier], go:'supplier-' + s.id, vl:`${s.spi} · ${s.tier}`, tip:`<b>${esc(s.name)}</b><br>${esc(s.l2name)}<br>Supplier Performance Index ${s.spi} · classification ${s.tier}${s.knockout ? '<br>Knockout: ' + esc(s.knockout) : ''}`})), {max:100})}</div>`)}
   ${panel('c12', c ? 'Top and bottom suppliers' : 'Categories', c ? '' : 'Click a row for its top and bottom suppliers', '', catList(L, c ? [c] : catsF, !!c))}
   ${panel('c12', 'Performance heat map', 'Area scores, 1 (red) to 5 (green)', tag('S', 'C'), heat)}
  </div>`;
}

/* ---------- 3 · Supplier scorecard ---------- */
const KFMT = {ppm:v => num(v, 0), cr:v => num(v, 2) + '%', sir:v => num(v, 2) + '%', inc:v => num(v), d8:v => num(v, 0) + '%', ppap:v => num(v, 0) + '%', pt:v => num(v, 1),
  otd:v => num(v, 1) + '%', otif:v => num(v, 1) + '%', lt:v => num(v, 1) + '%', pf:v => num(v), dpmi:v => num(v, 1) + '%', pvi:v => (v > 0 ? '+' : '') + num(v, 1) + ' pp', sav:v => num(v, 0) + '%',
  inv:v => num(v, 1) + '%', vave:v => num(v), apqp:v => num(v), iatf:v => esc(v), docs:v => num(v), nqc:v => num(v, 0) + '%', sus:v => num(v, 0), risk:v => num(v, 0)};
const scCol = sc => sc == null ? 'var(--line)' : sc >= 4 ? 'var(--g)' : sc === 3 ? 'var(--a)' : 'var(--r)';
const light = sc => `<span class="dot" style="background:${scCol(sc)}" data-tip="${sc == null ? 'Not applicable' : sc >= 4 ? 'Target met (score ≥ 4)' : sc === 3 ? 'Score 3' : 'Below target (score ≤ 2)'}"></span>`;
function supplierSearch() {
  return `<div class="search" style="max-width:480px;margin:0 0 20px"><input id="supSearch" type="search" placeholder="Open another supplier: name or ID" autocomplete="off"><div class="sres" id="sres" hidden></div></div>`;
}
document.addEventListener('input', e => {
  if (e.target.id !== 'supSearch') return;
  const q = e.target.value.trim().toLowerCase(), box = $('#sres');
  if (!q) { box.hidden = true; return; }
  const r = D.suppliers.filter(s => s.name.toLowerCase().includes(q) || s.id.toLowerCase().includes(q)).slice(0, 12);
  box.hidden = false;
  box.innerHTML = r.map(s => `<a data-go="supplier-${s.id}"><span>${esc(s.name)} <span class="mini">${s.id} · ${esc(s.country)}</span></span>${tp(s.tier)}</a>`).join('') || '<p class="empty">No match</p>';
});
function viewSupplier(id) {
  let s = S[id];
  if (!s) { const L = sups().sort(by(spendOf, -1)); s = L[0] || D.suppliers[0]; }
  const c = C[s.l2], qi = QUADS.indexOf(s.kraljic), W = D.areaWeights.weights;
  const per = periodMonths(), pp = perf(s, per);
  const lines = LBS[s.id] || [];
  const inc = (INC[s.id] || []).slice().sort(by(i => i.date, -1));
  const acts = actionsOf(s);
  // trend
  const rows = DEL[s.id] || [], X = rows.map(r => mLabel(r.month));
  const bi = per.length < 12 ? [[MONTHS.indexOf(per[0]), MONTHS.indexOf(per[per.length - 1])]] : null;
  const tsets = {
    del:{x:X, min:80, max:100, unit:'%', dec:0, target:KPI.otd.target, band:bi, series:[{name:'OTD', v:rows.map(r => r.otd), c:'var(--blue)'}, {name:'OTIF', v:rows.map(r => r.otifPct), c:'var(--cyan)'}]},
    ppm:{x:X, min:0, max:Math.max(100, ...rows.map(r => r.ppm || 0)) * 1.1, dec:0, target:KPI.ppm.target, band:bi, series:[{name:'PPM', v:rows.map(r => r.ppm), c:'var(--navy2)', bar:true}]},
    sc:{x:X, min:1, max:5, dec:0, band:bi, series:[{name:'Quality (3M)', v:rows.map(r => r.q3m), c:'var(--strat)'}, {name:'Delivery (3M)', v:rows.map(r => r.d3m), c:'var(--cyan)'}]}};
  const tsel = tsets[ST.ui.trend] ? ST.ui.trend : 'del';
  const ppmNA = s.kpiVals[0] == null;
  // KPI accordion by area
  const perCol = ST.f.period !== '12M';
  const perVal = {otd:pp.otd, otif:pp.otif, lt:pp.lt, ppm:pp.ppm, pf:pp.pf, inc:pp.inc};
  const kRows = D.kpis.map((k, i) => ({k, val:s.kpiVals[i], sc:s.kpiScores[i]}));
  const kpiAreas = AREAS.map((a, ai) => {
    const ks = kRows.filter(r => r.k.area === a), sc = s.areas[ai], bad = ks.filter(r => r.sc != null && r.sc <= 2).length;
    const oid = `kp-${s.id}-${ai}`, o = ST.open[oid] ?? (sc != null && sc < 3);
    const body = `<table class="kt"><tbody>${ks.map(r => { const k = r.k, thr = k.thr && k.thr.every(x => x != null) ? `Score 2 from ${k.thr[0]} · 3 from ${k.thr[1]} · 4 from ${k.thr[2]} · 5 from ${k.thr[3]} (${k.better} is better)` : esc(k.thrSource || ''); const na = r.val == null || r.val === 'n/a';
      return `<tr><td><span data-tip="${esc(`<b>${k.name}</b><br>${k.what}<br>Formula: ${k.formula}<br>Source: ${k.source} · ${k.freq}<br>${thr}`)}">${esc(k.name)}</span></td><td class="n">${na ? '<span class="mini">n/a</span>' : KFMT[k.key](r.val)}</td>${perCol ? `<td class="n mini">${perVal[k.key] != null ? KFMT[k.key](perVal[k.key]) : ''}</td>` : ''}<td class="n mini">${esc(k.better === 'Lower' ? '≤ ' : k.better === 'Higher' ? '≥ ' : '') + esc(k.target)}</td><td class="n"><b>${r.sc ?? '—'}</b></td><td style="width:22px">${light(r.sc)}</td></tr>`; }).join('')}</tbody></table>${perCol ? `<p class="mini" style="margin:6px 0 0">Middle column: ${esc(periodLabel())}</p>` : ''}`;
    return `<details class="ka" id="${oid}" ${o ? 'open' : ''}><summary><span class="an">${a}</span><span class="aw">${pct(W[a][qi], 0)}</span><span class="abar"><i style="width:${sc ? sc / 5 * 100 : 0}%;background:${scCol(sc == null ? null : Math.round(sc))}"></i></span><span class="as">${sc == null ? 'n/a' : sc.toFixed(1)}</span><span class="bd">${bad ? `<span class="pill r-Red">${bad} below target</span>` : ''}</span><span class="car">›</span></summary><div class="kb">${ks.length && ks.some(r => r.val != null && r.val !== 'n/a') ? body : '<p class="mini">Not applicable to this supplier.</p>'}</div></details>`;
  }).join('');
  // risk
  const rk = D.riskDrivers.map((d, i) => ({l:d, v:s.riskScores[i], c:s.riskScores[i] >= 15 ? 'var(--r)' : s.riskScores[i] >= 10 ? 'var(--a)' : s.riskScores[i] >= 5 ? '#e9cf62' : 'var(--g)', vl:`P${s.riskPI[i][0]} × I${s.riskPI[i][1]}`, tip:`${d}: ${s.riskPI[i][0]} × ${s.riskPI[i][1]} = ${s.riskScores[i]} · weight ${pct(D.riskWeights[i], 0)}`}));
  const sorted = acts.slice().sort(by(a => ['Overdue', 'In progress', 'Not started', 'Blocked', 'Completed'].indexOf(a.status)));
  const actList = acts.length ? sorted.map(a => `<div class="alert"><span class="status ${a.cls}">${a.status}</span><div>${prPill(a.prio)} ${esc(a.type)} · ${esc(a.what)}</div><div class="mini">${esc(a.due || '')}</div></div>`).join('') : '<p class="mini">No open actions.</p>';
  const lineT = table('slines', [
    {k:'prod', l:'Product', f:l => prodLink(P[l.prod]), v:l => P[l.prod]?.name || ''}, {k:'plant', l:'Plant'}, {k:'spend', l:'Spend', n:true, f:l => money(l.spend)}, {k:'share', l:'Demand share', n:true, f:l => l.share == null ? '—' : pct(l.share, 0)},
    {k:'single', l:'Sole supplier', f:l => l.single === 'Yes' ? '<b style="color:var(--r)">Yes</b>' : esc(l.single)}], lines, {sort:{k:'spend', d:-1}, box:true});
  const plkT = PLK[s.id] ? `<h3 style="margin:20px 0 8px">Product tests</h3><div class="scroll"><table><thead><tr><th>Product</th><th>Test 1</th><th class="n">Value</th><th>Test 2</th><th class="n">Value</th><th class="n">Score</th></tr></thead><tbody>${PLK[s.id].map(k => `<tr><td>${prodLink(P[k.prod])}</td><td>${esc(k.k1)}</td><td class="n">${k.v1 === 'n/a' ? 'n/a' : num(k.v1, 2) + '%'}</td><td>${esc(k.k2)}</td><td class="n">${k.v2 === 'n/a' ? 'n/a' : num(k.v2, 2) + '%'}</td><td class="n"><b>${k.score ?? '—'}</b></td></tr>`).join('')}</tbody></table></div>` : '';
  const cert = (n, v) => `<tr><td>${n}</td><td>${v === 'Valid' ? '<b style="color:var(--g)">Valid</b>' : v === 'Expired' ? '<b style="color:var(--r)">Expired</b>' : v === 'Renewal pending' ? '<b style="color:var(--a)">Renewal pending</b>' : esc(v)}</td></tr>`;
  const pfsHard = (s.spi * .85 + s.riskIdx * .15) / 100 * 5;
  const PFS = [['Commercial performance', 25, 6], ['Portfolio coverage & technology overlap', 20, 4], ['Engineering performance', 15, 4]];
  const x = (sr, pi) => 4 + (sr - 1) / 4 * 56, y = (pi) => 60 - (pi - 1) / 4 * 56;
  const quad = `<svg class="q2" viewBox="0 0 64 64"><rect x="4" y="4" width="28" height="28" fill="var(--lev)" opacity=".14"/><rect x="32" y="4" width="28" height="28" fill="var(--strat)" opacity=".16"/><rect x="4" y="32" width="28" height="28" fill="var(--non)" opacity=".14"/><rect x="32" y="32" width="28" height="28" fill="var(--bot)" opacity=".16"/><circle cx="${x(s.sr)}" cy="${y(s.pi)}" r="5" fill="${QCOL[s.kraljic]}" stroke="#fff" stroke-width="1.5"/></svg>`;
  const zfLab = s.zfClass === 'R with SBH' ? 'R · SBH' : s.zfClass;
  const iDot = n => n ? `<span class="chip-n">${n}</span>` : '';
  return `<div class="crumb"><a data-go="suppliers">← Suppliers</a></div>
  ${supplierSearch()}
  <h1>${esc(s.name)} <span class="sid">${s.id}</span></h1>
  <p class="meta" data-tip="${esc(s.scope + ' · parent ' + s.parent)}">${catLink(s.l2)} · ${esc(s.country)} · ${money(s.spend)} (rank ${s.rank}) · owner ${esc(s.owner)}</p>
  <div class="cls4">
   <div class="cl"><div class="t">Procurement category</div><div class="main">${qp(c.quadrant)}</div><div class="mrow">Profit impact ${c.pi}${`<span class="mb"><i style="width:${c.pi / 5 * 100}%;background:var(--blue)"></i></span>`}</div><div class="mrow">Supply risk ${c.sr}${`<span class="mb"><i style="width:${c.sr / 5 * 100}%;background:var(--bot)"></i></span>`}</div><p class="act">${esc(c.strategy)}</p></div>
   <div class="cl"><div class="t">Supplier Kraljic position</div><div class="main2">${quad}<div>${qp(s.kraljic)}<div class="mini" style="margin-top:6px">PI ${s.pi} · SR ${s.sr}</div></div></div><p class="act">${esc(s.approach)}${s.sameAsCat === 'Yes' ? '' : ' · differs from category'}</p></div>
   <div class="cl"><div class="t">Supplier classification ${ic('Indicative only. The ZF classification key is Class A (Approved) / R (Restricted) / Z (Phase-out) plus status SBH/NBH (Silent / New Business Hold). ZF scorecard bands: A ≥ 75, R ≥ 41, otherwise R with SBH. Z is a phase-out decision taken by the PFS match-pair team, never calculated, so this model never assigns it.')}</div><div class="main"><span class="pill ${s.zfClass === 'A' ? 'z-A' : s.zfClass === 'R' ? 'z-R' : 'z-Rs'} big">${esc(zfLab)}</span></div>${scaleBar(s.spi, ZFSEG, [41, 75])}<p class="act">Soft factors: <span class="mini">${s.softN} of 13 rated (proxy)</span><br>Final class: ${pend()}</p></div>
   <div class="cl"><div class="t">Performance classification</div><div class="main"><span class="pill t-${s.tier} big">Classification ${s.tier}</span> <span class="spi">Supplier Performance Index ${s.spi}</span></div>${scaleBar(s.spi, TIERSEG, [55, 70, 85])}<p class="act">${TIERACT[s.tier]}${s.knockout ? `<br><b style="color:var(--r)">Knockout: ${esc(s.knockout)}</b>` : ''}</p></div>
  </div>
  <div class="grid">
   ${panel('c7 r3', 'Performance by area', 'Weight · score 1–5 · open an area for its KPIs', ic(`Supplier Performance Index = (Σ weight × area score − 1) ÷ 4 × 100 = (${s.weighted.toFixed(2)} − 1) ÷ 4 × 100 = ${s.spi}. Weights follow the ${s.kraljic} column of brief Table 2. Data: simulated demo performance, calculated scores.`), `<div class="ka-h"><span>Area</span><span>Weight</span><span></span><span>Score</span></div>${kpiAreas}`)}
   ${panel('c5', 'Trend', 'Last 12 months', `<div class="seg"><button data-ui="trend:del" class="${tsel === 'del' ? 'on' : ''}">OTD</button><button data-ui="trend:ppm" class="${tsel === 'ppm' ? 'on' : ''}">PPM</button><button data-ui="trend:sc" class="${tsel === 'sc' ? 'on' : ''}">Scores</button></div>`,
     (tsel === 'ppm' && ppmNA ? '<p class="empty">PPM does not apply to this supplier.</p>' : `<div class="fig sm" data-draw="trend" data-items="${esc(JSON.stringify(tsets[tsel]))}"></div>`) + `<div class="legend" style="margin-top:10px">${tsets[tsel].series.map(x => `<span><i class="dot" style="background:${x.c}"></i>${x.name}</span>`).join('')}<span style="margin-left:auto" data-tip="Estimated from 3-month quality and delivery scores; the workbook has no monthly Supplier Performance Index.">Supplier Performance Index change Jul→Oct <b class="${s.spiChg <= -10 ? 'up' : ''}">${s.spiChg > 0 ? '+' : ''}${s.spiChg}</b></span></div>`)}
   ${panel('c5', 'Alerts and actions', '', '', (s.alerts.length ? s.alerts.map(a => `<div class="alert"><span class="sev ${a.sev}"></span><div><b>${a.t}</b><div class="mini">${esc(a.d)}</div></div><div></div></div>`).join('') : '<p class="mini">No active alerts.</p>') + (acts.length ? `<h3 style="margin:18px 0 6px">Actions</h3>${actList}` : '') + (ELIG[s.id] ? `<h3 style="margin:18px 0 6px">New business and reclassification</h3><div class="alert"><span class="status ${ELIG[s.id].eligible === 'Yes' ? 'st-ok' : 'st-over'}">${ELIG[s.id].eligible === 'Yes' ? 'Eligible' : 'Not eligible'}</span><div>${esc(ELIG[s.id].nomination)}</div><div></div></div><p class="mini" style="margin-top:6px">${esc(ELIG[s.id].early)} · ${esc(ELIG[s.id].contract)}</p><p class="mini" style="margin-top:6px">${ELIG[s.id].reclass === 'Yes' ? 'Reclassify now: ' + esc(ELIG[s.id].reason) : 'Reclassify at the annual review'}</p>` : ''))}
   ${panel('c5', 'Supply risk', `Index ${s.riskIdx} ${s.riskLevel} · rank ${s.riskRank} of 140`, tag('A', 'C'), `${bars(rk, {max:25, fmt:v => v})}<p class="note"><b>Top driver:</b> ${esc(s.topDriver)}</p>`)}
   ${panel('c5', 'Performance profile', 'Five dimensions, scored 1–5', ic('Each point is the average of that area\'s KPI scores, taken straight from the scorecard — no new scores are created, so the radar can never disagree with the Supplier Performance Index. The dashed line is the target (4 of 5), a team input. Risk is not drawn here because it is an exposure index, not performance — it is in the Supply risk panel. Scale: 1 well below target, 3 minimum accepted, 5 best in class.'),
     radarSVG(s.areas) + `<div class="legend" style="margin-top:4px"><span><i class="dot" style="background:var(--blue)"></i>${esc(s.name)}</span><span><i class="dash"></i>Target 4.0</span><span style="margin-left:auto">Weakest area <b>${esc(s.weakArea)}</b></span></div>`)}
   ${panel('c12', 'Soft factors', `Not scored · ${s.softN} of 13 questions have a calculated proxy`, ic('Soft factors are normally judgements by the buyer and engineering. We hold no ZF ratings, so 6 questions get a calculated proxy from our own scorecard scores (simulated data; High from 4.0, Medium from 2.5, else Low) and the rest stay Pending Assessment. Nothing is scored and the Supplier Performance Index is unchanged.'), softTable(s))}
   ${panel('c7', 'Development plan', devPlan(s, acts) ? 'Built from this supplier\'s measured gap' : '', ic('A development plan names the specific issue, the area, the action, the owner, the expected result, the due date, the next review and the current status — it never just says "needs improvement". Deadlines and owner roles are team assumptions.'), devPlanHTML(s, acts))}
  </div>
  <div class="stackf">
   ${fold('f-lines-' + s.id, 'Products and supply lines', `${lines.length} lines`, lineT + plkT)}
   ${fold('f-comp-' + s.id, 'Compliance and contract', `IATF ${esc(s.iatf)}`, `<table class="kv2"><tbody>${cert('IATF 16949', s.iatf)}${cert('ISO 9001', s.iso9001)}${cert('ISO 14001', s.iso14001)}${cert('ISO 45001', s.iso45001)}<tr><td>IATF expiry</td><td>${esc(s.iatfExpiry || '—')}</td></tr><tr><td>IMDS · CMRT · Code of Conduct</td><td>${esc(s.imds)} · ${esc(s.cmrt)} · ${esc(s.coc)}</td></tr><tr><td>NQC SAQ · green electricity</td><td>${s.nqc}% · ${s.greenEl}%</td></tr><tr><td>Contract expiry</td><td>${esc(s.contract)} (${s.contractDays} days)</td></tr></tbody></table>`)}
   ${fold('f-pfs-' + s.id, 'PFS supplier assessment', 'Soft factors pending', `<table><thead><tr><th>Block</th><th class="n">Weight</th><th>Result</th></tr></thead><tbody><tr><td><b>Hard facts</b> <span class="mini">Supplier Performance Index 85% + risk index 15%</span></td><td class="n">40%</td><td><b>${pfsHard.toFixed(2)}</b> / 5</td></tr>${PFS.map(b => `<tr><td>${b[0]} <span class="mini">${b[2]} questions</span></td><td class="n">${b[1]}%</td><td>${pend()}</td></tr>`).join('')}<tr><td><b>Summary</b></td><td class="n">100%</td><td>${pend('Incomplete')}</td></tr></tbody></table>`)}
   ${fold('f-inc-' + s.id, 'Quality incidents', `${inc.length} in 12 months`, inc.length ? table('sinc', [{k:'id', l:'ID'}, {k:'date', l:'Date'}, {k:'prod', l:'Product', f:i => P[i.prod] ? prodLink(P[i.prod]) : esc(i.prod)}, {k:'defect', l:'Defect'}, {k:'units', l:'Units', n:true}, {k:'severity', l:'Severity'}, {k:'safety', l:'Safety', f:i => i.safety === 'Yes' ? '<b style="color:var(--r)">Yes</b>' : 'No'}, {k:'d8', l:'8D', v:i => d8Status(i).status, f:i => { const z = d8Status(i); return `<span class="status ${z.cls}">${z.status}</span>`; }}], inc, {sort:{k:'date', d:-1}}) : '<p class="empty">No incidents.</p>')}
  </div>`;
}

function devPlan(s, acts) { return (acts || []).find(a => a.type === 'Classification plan') || null; }
function devPlanHTML(s, acts, portal) {
  const a = devPlan(s, acts);
  if (!a) return '<p class="empty">No development plan for this supplier.</p>';
  const row = (l, v, tip) => `<tr><td>${l}${tip ? ' ' + ic(tip) : ''}</td><td>${v}</td></tr>`;
  return `<table class="kv2"><tbody>
    ${row('Performance issue', esc(a.focus || '\u2014'), 'The weakest area, the KPI inside it that scored lowest, and that score. A knockout is named first.')}
    ${row('Area to improve', a.area ? `<b>${esc(a.area)}</b>` : '\u2014')}
    ${row('Action required', esc(portal && (s.tier === 'A' || s.tier === 'B') ? TIERACT[s.tier] : (a.action || '\u2014')))}
    ${row('Responsible', esc(a.owner || '\u2014'), 'A role, not a named person \u2014 the ZF organisation was not shared with us.')}
    ${row('Expected result', esc(a.impact || '\u2014') + (a.gap ? ` <span class="mini">(gap ${a.gap} pts)</span>` : ''))}
    ${row('Due date', esc(a.due ? String(a.due).replace(/^due /, '') : '\u2014'))}
    ${row('Next review', `${esc(a.next || '\u2014')} <span class="mini">${esc(a.cadence || '')}</span>`)}
    ${row('Implementation status', stPill(a))}
  </tbody></table>`;
}

/* ---------- performance radar (5 dimensions, 1-5) ---------- */
const RADAR_DIMS = ['Quality', 'Delivery', 'Cost', 'Innovation', 'Compliance'];
const RADAR_TARGET = 4;
function radarSVG(areas) {
  const n = RADAR_DIMS.length, cx = 180, cy = 118, R = 84;
  const pt = (i, v) => {
    const a = -Math.PI / 2 + i * 2 * Math.PI / n, r = R * Math.max(0, Math.min(5, v)) / 5;
    return [cx + r * Math.cos(a), cy + r * Math.sin(a)];
  };
  const poly = vs => vs.map((v, i) => pt(i, v).map(x => x.toFixed(1)).join(',')).join(' ');
  const rings = [1, 2, 3, 4, 5].map(k =>
    `<polygon points="${poly(RADAR_DIMS.map(() => k))}" fill="none" stroke="var(--line)" stroke-width="1"/>`).join('');
  const spokes = RADAR_DIMS.map((_, i) => {
    const [x, y] = pt(i, 5);
    return `<line x1="${cx}" y1="${cy}" x2="${x.toFixed(1)}" y2="${y.toFixed(1)}" stroke="var(--line)" stroke-width="1"/>`;
  }).join('');
  const vals = areas.slice(0, n).map(v => +v || 0);
  const labels = RADAR_DIMS.map((d, i) => {
    const [x, y] = pt(i, 5.62);
    const anc = x > cx + 6 ? 'start' : x < cx - 6 ? 'end' : 'middle';
    return `<text x="${x.toFixed(1)}" y="${(y + 4).toFixed(1)}" text-anchor="${anc}" class="rl">${d}</text>`;
  }).join('');
  const dots = vals.map((v, i) => {
    const [x, y] = pt(i, v);
    return `<circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="3.5" fill="var(--blue)"><title>${RADAR_DIMS[i]}: ${v.toFixed(1)} of 5</title></circle>`;
  }).join('');
  return `<svg viewBox="0 0 360 248" class="radar" role="img" aria-label="Performance profile on five dimensions, 1 to 5">
    ${rings}${spokes}
    <polygon points="${poly(RADAR_DIMS.map(() => RADAR_TARGET))}" fill="none" stroke="var(--a)" stroke-width="1.5" stroke-dasharray="4 3"/>
    <polygon points="${poly(vals)}" fill="var(--blue)" fill-opacity=".16" stroke="var(--blue)" stroke-width="2"/>
    ${dots}${labels}
  </svg>`;
}

/* ---------- actions ---------- */
const ASOF = '2026-10-31';
function d8Status(i) {
  if (i.d8req !== 'Yes') return {status:'No 8D needed', cls:'st-def'};
  if (i.d8closed) return i.d8onTime === 'Yes' ? {status:'Closed on time', cls:'st-ok'} : {status:'Closed late', cls:'st-late'};
  return i.d8due && i.d8due < ASOF ? {status:'Overdue', cls:'st-over'} : {status:'Open', cls:'st-open'};
}
const stTxt = a => a.status === 'Completed' ? 'Completed' : a.dueStatus === 'Overdue' ? 'Overdue' : a.status;
const stCls = a => a.status === 'Completed' ? 'st-ok' : a.dueStatus === 'Overdue' ? 'st-over' : a.status === 'In progress' ? 'st-open' : a.status === 'Blocked' ? 'st-late' : 'st-def';
const stPill = a => `<span class="status ${stCls(a)}">${stTxt(a)}</span>`;
const prPill = p => `<span class="pr pr-${p}">${p}</span>`;
function actionsOf(s) {
  return (LOGBY[s.id] || []).map(a => ({...a, what:a.action, due:'due ' + a.due, status:stTxt(a), cls:stCls(a), sup:s}));
}
function d8Of(s) {
  const a = [];
  (INC[s.id] || []).filter(i => i.d8req === 'Yes').forEach(i => { const x = d8Status(i); if (x.status === 'Closed on time') return; a.push({type:'8D report', ...x, sup:s}); });
  return a;
}

/* ---------- 4 · Risk & actions ---------- */
function viewRisk() {
  const L = sups(), n = L.length;
  const lv = {Green:0, Amber:0, Red:0}; L.forEach(s => lv[s.riskLevel]++);
  const drv = ST.ui.drv || 'All', di = D.riskDrivers.indexOf(drv);
  const grid = {}; L.forEach(s => s.riskPI.forEach((pi, i) => { if (di >= 0 && i !== di) return; (grid[pi[0] + '-' + pi[1]] ||= []).push({s, d:D.riskDrivers[i]}); }));
  const cellCol = v => v >= 15 ? '#E8B4AD' : v >= 10 ? '#F0D2B4' : v >= 5 ? '#EEE6C8' : '#CFE3D6';
  let hm = '<div class="pi">';
  for (let p = 5; p >= 1; p--) { hm += `<div class="ax">P${p}</div>`; for (let i = 1; i <= 5; i++) { const k = p + '-' + i, c = (grid[k] || []).length; hm += `<div class="cell ${ST.ui.cell === k ? 'on' : ''}" style="background:${c ? cellCol(p * i) : 'var(--soft)'};${c ? '' : 'color:var(--mute)'}" data-ui="cell:${ST.ui.cell === k ? '' : k}" data-tip="${esc(`Probability ${p} × impact ${i} = ${p * i}<br>${c} supplier–risk pairs`)}">${c || '·'}</div>`; } }
  hm += `<div></div>${[1, 2, 3, 4, 5].map(i => `<div class="ax">I${i}</div>`).join('')}</div>`;
  const cellList = ST.ui.cell && grid[ST.ui.cell] ? grid[ST.ui.cell].slice().sort(by(x => spendOf(x.s), -1)) : null;
  const ss = D.lines.filter(l => l.single === 'Yes' && S[l.sup] && supOK(S[l.sup]) && (!ST.f.plant || l.plant === ST.f.plant));
  const allA = []; L.forEach(s => s.alerts.forEach(a => allA.push({...a, s})));
  const sevR = {hi:0, md:1, lo:2};
  const acts = []; L.forEach(s => actionsOf(s).forEach(a => acts.push(a)));
  const stc = {}; acts.forEach(a => stc[a.status] = (stc[a.status] || 0) + 1);
  const types = ['All', ...new Set(acts.map(a => a.type))];
  const actF = ST.ui.act && ST.ui.act !== 'All' ? acts.filter(a => a.type === ST.ui.act) : acts;
  const scat = L.map(s => ({x:s.riskIdx, y:s.spi, z:spendOf(s), c:TCOL[s.tier], go:'supplier-' + s.id, tip:`<b>${esc(s.name)}</b><br>Risk index ${s.riskIdx} (${s.riskLevel}) · Supplier Performance Index ${s.spi} · classification ${s.tier}<br>${money(spendOf(s))}`}));
  const d8 = []; L.forEach(s => d8Of(s).forEach(a => d8.push(a)));
  const att = L.filter(s => prio(s) > 0 && (s.alerts.length || s.riskLevel === 'Red' || s.tier === 'D')).sort(by(s => prio(s) * 1e10 + spendOf(s), -1));
  let hmEx = ''; { let best = null; Object.values(grid).flat().forEach(x => { const pi = x.s.riskPI[D.riskDrivers.indexOf(x.d)]; const sc = pi[0] * pi[1]; if (sc >= 15 && (!best || spendOf(x.s) > best.sp)) best = {x, pi, sc, sp:spendOf(x.s)}; });
    if (best) hmEx = `<p class="note" style="margin-top:10px"><b>Real example:</b> ${supLink(best.x.s)} has a <b>${esc(best.x.d)}</b> risk at P${best.pi[0]} × I${best.pi[1]} = ${best.sc}. That means a chance of roughly ${['', 'under 5%', '5–20%', '20–40%', '40–70%', 'over 70%'][best.pi[0]]} in the next 12 months with an impact of ${best.pi[1]} out of 5, so it is a red square and the team should act on it first.</p>`; }
  const showAll = ST.ui.pall === '1';
  const nA = L.filter(s => s.riskAlert).length;
  return `<h1>Risk & actions</h1>
  <p class="lede">${lv.Red} suppliers in the red band · ${nA} single-risk alerts · ${ss.length} single-source lines</p>
  <div class="cards">
   ${card('Average risk index', n ? num(sum(L, s => s.riskIdx) / n, 1) : '—', `Green ${lv.Green} · Amber ${lv.Amber} · Red ${lv.Red}`, '', true)}
   ${card('Risk alerts', nA, 'A single risk scores ≥ 15')}
   ${card('Knockouts', L.filter(s => s.knockout).length, 'Classification D whatever the Supplier Performance Index')}
   ${card('Single-source lines', ss.length, money(sum(ss, l => l.spend)))}
   ${card('8D not closed on time', d8.length, `${d8.filter(a => a.status === 'Overdue').length} overdue · ${d8.filter(a => a.status === 'Open').length} open`)}
  </div>
  <div class="grid">
   ${panel('c12', 'Suppliers requiring attention', `${att.length} suppliers · most critical first`, showAll || att.length <= 8 ? '' : `<button class="chip" data-ui="pall:1">Show all ${att.length}</button>`, attRows(showAll ? att : att.slice(0, 8)))}
   ${panel('c5', 'Risk heat map', 'Probability × impact · click a cell', tag('A'),
     `<div class="chips" style="margin-bottom:14px">${['All', ...D.riskDrivers].map(d => `<button class="chip ${drv === d ? 'on' : ''}" data-ui="drv:${d}">${d}</button>`).join('')}</div>${hm}
      <p class="note" style="margin-bottom:8px"><b>How to read it, step by step</b></p>
      <ol class="note" style="margin:0 0 10px 18px;padding:0;line-height:1.5"><li>Each <b>row</b> is how <i>likely</i> the risk is in the next 12 months (P): P1 under 5%, P2 5–20%, P3 20–40%, P4 40–70%, P5 over 70%.</li><li>Each <b>column</b> is how <i>bad</i> it would be (I): I1 small, I5 very serious.</li><li>The <b>number in a square</b> is how many supplier risks sit there (one supplier can appear several times, once per risk driver). Score = P × I.</li></ol>
      <div class="legend" style="margin-top:6px;flex-wrap:wrap"><span><i class="dot" style="background:#CFE3D6"></i>Below 5 · low: just monitor</span><span><i class="dot" style="background:#EEE6C8"></i>5–9 · moderate: keep an eye on it</span><span><i class="dot" style="background:#F0D2B4"></i>10–14 · elevated: plan a mitigation</span><span><i class="dot" style="background:#E8B4AD"></i>15 or more · high: act first</span></div>
      ${hmEx}
      
      ${cellList ? `<h3 style="margin-top:16px">P${ST.ui.cell.split('-')[0]} × I${ST.ui.cell.split('-')[1]} · ${cellList.length} pairs</h3><div style="max-height:200px;overflow:auto">${cellList.map(x => `<div class="mini" style="padding:2px 0">${supLink(x.s)} · ${esc(x.d)} · ${rp(x.s.riskLevel)}</div>`).join('')}</div>` : ''}`)}
   ${panel('c7', 'Risk against performance', 'Size = spend · colour = classification', tag('A', 'S', 'C'), `<div class="fig lg" data-draw="scatter" data-items="${esc(JSON.stringify(scat))}"></div><div class="legend" style="margin-top:10px">${TIERS.map(t => `<span><i class="dot" style="background:${TCOL[t]}"></i>Classification ${t}</span>`).join('')}</div>`)}
  </div>
  <div class="stackf">
   ${fold('f-alerts', 'All active alerts', `${allA.length} alerts`, table('alerts', [
     {k:'t', l:'Alert', f:a => `<span class="sev ${a.sev}" style="display:inline-block;margin-right:8px"></span><b>${a.t}</b>`, v:a => sevR[a.sev] + a.t},
     {k:'sup', l:'Supplier', f:a => supLink(a.s), v:a => a.s.name}, {k:'d', l:'Detail'}, {k:'classification', l:'Classification', f:a => tp(a.s.tier), v:a => a.s.tier}, {k:'sp', l:'Spend', n:true, f:a => money(spendOf(a.s)), v:a => spendOf(a.s)}], allA, {sort:{k:'t', d:1}, box:true}))}
   ${fold('f-ss', 'Single-source parts', `${ss.length} lines · ${money(sum(ss, l => l.spend))}`, table('ss', [
     {k:'prod', l:'Product', f:l => prodLink(P[l.prod]), v:l => P[l.prod]?.name || ''}, {k:'plant', l:'Plant'},
     {k:'sup', l:'Supplier', f:l => supLink(S[l.sup]), v:l => S[l.sup].name}, {k:'l2', l:'Category', f:l => catLink(l.l2)},
     {k:'spend', l:'Spend', n:true, f:l => money(l.spend)}, {k:'r', l:'Risk', f:l => rp(S[l.sup].riskLevel), v:l => S[l.sup].riskIdx}, {k:'t', l:'Classification', f:l => tp(S[l.sup].tier), v:l => S[l.sup].tier}], ss, {sort:{k:'spend', d:-1}, box:true}))}
   ${fold('f-acts', 'Action plan status', `${acts.length} actions`, `<div class="chips" style="margin-bottom:16px">${types.map(t => `<button class="chip ${(ST.ui.act || 'All') === t ? 'on' : ''}" data-ui="act:${t}">${t} (${t === 'All' ? acts.length : acts.filter(a => a.type === t).length})</button>`).join('')}</div>
      ${table('acts', [{k:'status', l:'Status', v:a => ['Overdue', 'In progress', 'Not started', 'Blocked', 'Completed'].indexOf(a.status), f:a => `<span class="status ${a.cls}">${a.status}</span>`}, {k:'prio', l:'Priority', f:a => prPill(a.prio)}, {k:'type', l:'Action'}, {k:'sup', l:'Supplier', f:a => supLink(a.sup), v:a => a.sup.name}, {k:'what', l:'What'}, {k:'due', l:'Due', f:a => `<span style="white-space:nowrap">${esc(a.due || '')}</span>`}, {k:'classification', l:'Classification', f:a => tp(a.sup.tier), v:a => a.sup.tier}], actF, {sort:{k:'status', d:1}, box:true})}\n      <p class="mini" style="margin-top:14px"><a data-go="plans">Open the full action log →</a></p>`)}
  </div>`;
}


/* ---------- 5 · Development plans (brief 9) ---------- */
function viewPlans() {
  const T = D.tierActions, M = D.priorityMatrix, RV = D.reviewFreq, L = sups();
  const ok = a => S[a.sup] && supOK(S[a.sup]);
  const all = D.actionLog.filter(ok);
  const mx = ST.ui.mx || '', [mt, mq] = mx ? mx.split('|') : ['', ''];
  const tf = ST.ui.pt || 'All', pf = ST.ui.pp || 'All', sf = ST.ui.ps || 'All';
  let rows = all.filter(a => (tf === 'All' || a.type === tf) && (pf === 'All' || a.prio === pf) && (sf === 'All' || stTxt(a) === sf) && (!mx || (a.tier === mt && a.kraljic === mq)));
  const cnt = f => all.filter(f).length;
  const chip = (k, v, cur, n) => `<button class="chip ${cur === v ? 'on' : ''}" data-ui="${k}:${v}">${v}${n != null ? ` (${n})` : ''}</button>`;
  const types = ['All', 'Classification plan', 'Risk mitigation', '8D follow-up'], prios = ['All', 'P1', 'P2', 'P3', 'P4'], stats = ['All', 'Overdue', 'Not started', 'In progress', 'Blocked', 'Completed'];
  const tierCards = T.map(t => {
    const ts = L.filter(s => s.tier === t.tier);
    return `<div class="cl"><div class="t">${tp(t.tier)} <b style="margin-left:6px;color:var(--ink)">${esc(t.name)}</b></div>
      <div class="main"><span class="pbig">${ts.length}</span><span class="mini">suppliers · ${money(sum(ts, spendOf))}<br>Supplier Performance Index ${esc(t.range)}</span></div>
      <p class="act"><b>${esc(t.action)}</b></p>
      <p class="mini" style="margin-top:10px">${esc(t.newBiz)}</p>
      <p class="mini" style="margin-top:6px">Owner: ${esc(t.owner)} · plan within ${t.days} days${t.minReview ? ' · reviewed monthly' : ''}</p></div>`;
  }).join('');
  const mcell = (t, q) => {
    const pr = M.rows[t][M.quads.indexOf(q)], n = L.filter(s => s.tier === t && s.kraljic === q).length;
    return `<td><button class="mxc pr-${pr} ${mx === t + '|' + q ? 'on' : ''}" data-ui="mx:${mx === t + '|' + q ? '' : t + '|' + q}" data-tip="${esc(`Classification ${t} · ${q}<br>${n} suppliers · priority ${pr}<br>Click to filter the action log`)}"><b>${pr}</b><span>${n}</span></button></td>`;
  };
  const matrix = `<table class="mxt"><thead><tr><th></th>${M.quads.map(q => `<th>${q}</th>`).join('')}</tr></thead><tbody>${['A', 'B', 'C', 'D'].map(t => `<tr><th>${tp(t)}</th>${M.quads.map(q => mcell(t, q)).join('')}</tr>`).join('')}</tbody></table>
    <div class="legend" style="margin-top:12px"><span>${prPill('P1')} fix first</span><span>${prPill('P2')} fix soon</span><span>${prPill('P3')} plan it</span><span>${prPill('P4')} routine</span></div>
    <p class="note" style="margin-top:12px"><b>How to read it:</b> P means priority, and the number is the order of work, not a score. Like triage in an emergency room, a supplier that performs badly (C or D) <i>and</i> is hard to replace (Strategic or Bottleneck) goes first. Example: Strategic in classification C is P1.</p>`;
  const rev = RV.map(r => { const ss = L.filter(s => s.kraljic === r.quad); return `<div class="rvrow"><span>${qp(r.quad)}</span><span><b>${esc(r.freq)}</b><small>${esc(r.forum)}</small></span><span class="n">${ss.length}</span></div>`; }).join('');
  const od = cnt(a => a.dueStatus === 'Overdue'), ds = cnt(a => a.dueStatus === 'Due soon');
  return `<h1>Development plans</h1>
  <p class="lede">${all.length} actions · ${cnt(a => a.prio === 'P1')} top priority · ${od} overdue</p>
  <div class="cards">
   ${card('Actions in the log', all.length, `${cnt(a => a.status === 'Not started')} not started · ${cnt(a => a.status === 'In progress')} in progress`, '', true)}
   ${card('Priority P1', cnt(a => a.prio === 'P1'), 'Strategic or bottleneck, classification C/D')}
   ${card('Overdue', od, '8D reports past their due date')}
   ${card('Due in 14 days', ds, 'From the as-of date')}
   ${card('Suppliers in classification C/D', L.filter(s => s.tier === 'C' || s.tier === 'D').length, 'Formal plan or escalation')}
  </div>
  <h2 class="sec">Action by classification</h2>
  <div class="cls4">${tierCards}</div>
  <div class="grid">
   ${panel('c7', 'Priority matrix', 'Classification × Kraljic quadrant · click a cell', tag('A', 'C'), matrix)}
   ${panel('c5', 'Review frequency', 'By Kraljic quadrant · suppliers', tag('A'), `<div class="rv">${rev}</div><p class="mini" style="margin-top:12px">Classification C and D suppliers are reviewed monthly.</p>`)}
   ${panel('c12', 'Action log', `${rows.length} of ${all.length} actions${mx ? ` · classification ${mt} · ${mq} <a data-ui="mx:">clear</a>` : ''}`, tag('C', 'A'),
     `<div class="chips" style="margin-bottom:10px">${types.map(t => chip('pt', t, tf, t === 'All' ? all.length : cnt(a => a.type === t))).join('')}</div>
      <div class="chips" style="margin-bottom:10px">${prios.map(t => chip('pp', t, pf, t === 'All' ? null : cnt(a => a.prio === t))).join('')}</div>
      <div class="chips" style="margin-bottom:16px">${stats.map(t => chip('ps', t, sf, t === 'All' ? null : cnt(a => stTxt(a) === t))).join('')}</div>
      ${table('plog', [
        {k:'prio', l:'Priority', f:a => prPill(a.prio)},
        {k:'sup', l:'Supplier', f:a => supLink(S[a.sup]), v:a => S[a.sup].name},
        {k:'classification', l:'Classification', f:a => tp(a.tier)}, {k:'kraljic', l:'Kraljic', f:a => qp(a.kraljic)},
        {k:'type', l:'Type'},
        {k:'action', l:'Action', f:a => `<span data-tip="${esc(a.action + '<br>' + a.focus)}">${esc(a.action.length > 46 ? a.action.slice(0, 44) + '…' : a.action)}</span>`},
        {k:'owner', l:'Owner role', f:a => `<span data-tip="${esc(a.owner)}">${esc(a.owner.split(' (')[0].split(' – ')[0])}</span>`, v:a => a.owner},
        {k:'due', l:'Due', f:a => `<span style="white-space:nowrap">${a.due}</span>`},
        {k:'status', l:'Status', v:a => ['Overdue', 'In progress', 'Not started', 'Blocked', 'Completed'].indexOf(stTxt(a)), f:stPill},
        {k:'impact', l:'Expected impact', f:a => `<span data-tip="${esc(a.impact)}">${esc(a.impact.length > 34 ? a.impact.slice(0, 32) + '…' : a.impact)}</span>`},
        {k:'next', l:'Next review', f:a => `<span style="white-space:nowrap">${a.next}</span>`}], rows, {sort:{k:'prio', d:1}, box:true})}
      <p class="mini" style="margin-top:14px">Status of classification plans and risk actions is a team input (default "Not started"). Deadlines and owner roles are team assumptions.</p>`)}
  </div>`;
}


/* ---------- 6 · Governance (brief 10) ---------- */
function viewGovernance() {
  const G = D.governance, L = sups(), roles = G.roles;
  const cnt = f => L.filter(f).length;
  const nC = cnt(s => s.tier === 'C'), nD = cnt(s => s.tier === 'D'), nK = cnt(s => s.knockout);
  const nSB = cnt(s => s.tier === 'D' && (s.kraljic === 'Strategic' || s.kraljic === 'Bottleneck')), nStr = cnt(s => s.kraljic === 'Strategic');
  const live = {0:nC, 1:nD, 2:nSB, 3:null};
  const ladder = G.escalation.map((e, i) => `<div class="step s${i}"><div class="sn">${esc(e.step)}</div>
    <div class="sc">${live[i] == null ? '—' : live[i]}<small>${['classification C', 'classification D', 'strategic / bottleneck in D', 'case by case'][i]}</small></div>
    <p><b>${esc(e.owner)}</b></p><p class="mini">${esc(e.trigger)}</p><p class="mini">${esc(e.forum)}</p><p class="mini zf">${esc(e.zf)}</p></div>`).join('');
  const agenda = [nC + nD, nStr, L.length], lab = ['classification C and D suppliers', 'strategic suppliers', 'suppliers re-classified'];
  const forums = G.forums.map((f, i) => `<div class="cl"><div class="t">${esc(f.freq)}</div><div class="main"><span class="pbig">${agenda[i]}</span><span class="mini">${lab[i]}</span></div>
    <p class="act"><b>${esc(f.name)}</b></p><p class="mini" style="margin-top:8px">Chair: ${esc(f.chair)}</p><p class="mini" style="margin-top:6px">${esc(f.decides)}</p></div>`).join('');
  const Q4 = ['Strategic', 'Leverage', 'Bottleneck', 'Non-critical'];
  const lv = [['Suppliers', q => cnt(s => s.kraljic === q)], ['Annual spend', q => money(sum(L.filter(s => s.kraljic === q), spendOf))], ['Classification C or D', q => cnt(s => s.kraljic === q && (s.tier === 'C' || s.tier === 'D'))], ['Knockouts', q => cnt(s => s.kraljic === q && s.knockout)]];
  const gm = `<div class="scroll"><table class="gm"><thead><tr><th></th>${Q4.map(q => `<th><span class="pill q-${q}">${q}</span></th>`).join('')}</tr></thead><tbody>
    ${G.matrix.map(m => `<tr><th>${esc(m.decision)}</th>${m.cells.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}
    ${lv.map(([l, f]) => `<tr class="lv"><th>${l}</th>${Q4.map(q => `<td><b>${f(q)}</b></td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
  const raci = `<div class="scroll"><table class="raci"><thead><tr><th>Decision</th>${roles.map(r => `<th data-tip="${esc(r)}"><span>${esc(r.split(' (')[0])}</span></th>`).join('')}</tr></thead><tbody>
    ${G.raci.map(r => `<tr><th>${esc(r.decision)}</th>${r.codes.map((c, i) => `<td>${c ? `<i class="rc rc-${c}" data-tip="${esc(roles[i])}: ${c}">${c}</i>` : ''}</td>`).join('')}</tr>`).join('')}</tbody></table></div>
    <div class="legend" style="margin-top:12px"><span><i class="rc rc-R">R</i> does the work</span><span><i class="rc rc-A">A</i> accountable</span><span><i class="rc rc-C">C</i> consulted</span><span><i class="rc rc-I">I</i> informed</span></div>`;
  return `<h1>Governance</h1>
  <p class="lede">Who decides what · ${G.forums.length} forums · ${G.raci.length} decisions with one accountable owner each</p>
  <div class="cards">
   ${card('Classification C suppliers', nC, 'Formal improvement plan', '', true)}
   ${card('Classification D suppliers', nD, 'Escalated to management')}
   ${card('Knockouts', nK, 'Classification D whatever the Supplier Performance Index')}
   ${card('Strategic / bottleneck in D', nSB, 'Go to the commodity team')}
  </div>
  <h2 class="sec">Escalation path</h2>
  <div class="ladder">${ladder}</div>
  <h2 class="sec">Decision forums</h2>
  <div class="cls4 c3">${forums}</div>
  <div class="grid">
   ${panel('c12', 'Governance matrix', 'Who approves, by Kraljic quadrant', tag('A', 'C'), gm)}
   ${panel('c12', 'RACI matrix', 'Main decisions · one accountable owner each', tag('A'), raci)}
  </div>
  <div class="stackf">
   ${fold('f-stk', 'Stakeholders', `${G.internal.length} internal · ${G.external.length} external`, `<div class="scroll"><table><thead><tr><th>Stakeholder</th><th>Role in the model</th><th>Main view</th></tr></thead><tbody>${G.internal.concat(G.external.map(e => ({name:e.name, role:e.what, view:'External'}))).map(x => `<tr><td><b>${esc(x.name)}</b></td><td>${esc(x.role)}</td><td class="mini">${esc(x.view)}</td></tr>`).join('')}</tbody></table></div>`)}
   ${fold('f-own', 'Scorecard owner and update frequency', `${G.owners.length} items`, `<div class="scroll"><table><thead><tr><th>Item</th><th>Owner</th><th>Frequency</th></tr></thead><tbody>${G.owners.map(o => `<tr><td><b>${esc(o.item)}</b></td><td>${esc(o.owner)}</td><td>${esc(o.freq)}</td></tr>`).join('')}</tbody></table></div>`)}
   ${fold('f-gas', 'Assumptions', 'Team proposals to confirm', `<ul class="plain">${G.assumptions.map(a => `<li>${esc(a)}</li>`).join('')}</ul>`)}
  </div>`;
}


/* ---------- 7 · Process integration (brief 11) ---------- */
function viewProcess() {
  const Pr = D.process, L = sups(), E = L.map(s => ELIG[s.id]).filter(Boolean), n = L.length;
  const cnt = f => E.filter(f).length;
  const elig = cnt(e => e.eligible === 'Yes'), cleared = cnt(e => e.nomination === 'Eligible'), review = cnt(e => e.nomination.startsWith('Eligible –'));
  const ko = L.filter(s => s.knockout).length, tC = L.filter(s => s.tier === 'C').length, tD = L.filter(s => s.tier === 'D' && !s.knockout).length;
  const rc = cnt(e => e.reclass === 'Yes');
  const f = ST.ui.pf || 'All';
  let rows = L.filter(s => ELIG[s.id]).filter(s => { const e = ELIG[s.id]; return f === 'All' || (f === 'Eligible' && e.eligible === 'Yes') || (f === 'Not eligible' && e.eligible === 'No') || (f === 'Reclassify now' && e.reclass === 'Yes') || (f === 'Risk review' && e.nomination.startsWith('Eligible –')); });
  const chips = ['All', 'Eligible', 'Risk review', 'Not eligible', 'Reclassify now'].map(c => `<button class="chip ${f === c ? 'on' : ''}" data-ui="pf:${c}">${c}</button>`).join('');
  const steps = Pr.steps.map((x, i) => `<div class="step s${i % 4}"><div class="sn">${esc(x.step)}</div><p><b>${esc(x.how)}</b></p><p class="mini">${esc(x.rule)}</p><p class="mini">Accountable: <b>${esc(x.owner)}</b></p><p class="mini zf">${esc(x.live)}</p></div>`).join('');
  const fn = [['Suppliers', n, 'var(--navy)'], ['Classification A or B, no knockout', elig, 'var(--g)'], ['Cleared by the risk check', cleared, '#7FA98F'], ['Not eligible · classification C', tC, 'var(--tC)'], ['Not eligible · classification D', tD, 'var(--tD)'], ['Not eligible · knockout', ko, '#7A1A12']]
    .map(([l, v, c]) => `<div class="fnr"><span>${l}</span><span class="fbar"><i style="width:${n ? v / n * 100 : 0}%;background:${c}"></i></span><b>${v}</b></div>`).join('');
  const trig = [['New risk event', cnt(e => e.trRisk === 'Yes'), 'Risk ALERT'], ['Contract renewal', cnt(e => e.trRenewal === 'Yes'), 'Expiry within 12 months'], ['Classification change', cnt(e => e.trTier === 'Yes'), 'Estimated, Jul to Oct']]
    .map(([l, v, d]) => `<div class="rvrow" style="grid-template-columns:1fr 60px"><span><b>${l}</b><small>${d}</small></span><span class="n">${v}</span></div>`).join('')
    + `<div class="rvrow" style="grid-template-columns:1fr auto"><span><b>Spend change above ${pct(Pr.triggers[0].val, 0)}</b><small>No prior-period spend per supplier</small></span>${pend()}</div>`;
  return `<h1>Process integration</h1>
  <p class="lede">${elig} of ${n} suppliers eligible for new business · ${rc} to reclassify now</p>
  <div class="cards">
   ${card('Eligible for new business', elig, `Classification A or B · of ${n} suppliers`, '', true)}
   ${card('Risk review needed', review, 'Eligible, but Amber, ALERT or Red')}
   ${card('Early involvement', cnt(e => e.early === 'Early involvement'), 'Strategic and bottleneck (APQP / PPAP)')}
   ${card('Reclassify now', rc, 'Renewal, classification change or risk event')}
   ${card('Contracts expiring', cnt(e => e.trRenewal === 'Yes'), 'Within 12 months')}
  </div>
  <h2 class="sec">Purchasing process</h2>
  <div class="ladder l3">${steps}</div>
  <div class="grid">
   ${panel('c7', 'New-business eligibility', 'Classification A or B and a risk-index check', tag('C', 'A'), `<div class="fn">${fn}</div>`)}
   ${panel('c5', 'Reclassification triggers', 'Suppliers flagged now · otherwise yearly', tag('C', 'A'), `<div class="rv">${trig}</div>`)}
   ${panel('c12', 'Supplier eligibility list', `${rows.length} suppliers`, tag('C'), `<div class="chips" style="margin-bottom:16px">${chips}</div>${table('elig', [
      {k:'name', l:'Supplier', f:s => supLink(s), v:s => s.name}, {k:'classification', l:'Classification', f:s => tp(s.tier)}, {k:'kraljic', l:'Kraljic', f:s => qp(s.kraljic)},
      {k:'nom', l:'New business', v:s => ELIG[s.id].nomination, f:s => { const e = ELIG[s.id]; return `<span class="status ${e.eligible === 'Yes' ? (e.nomination === 'Eligible' ? 'st-ok' : 'st-late') : 'st-over'}">${esc(e.nomination)}</span>`; }},
      {k:'early', l:'APQP / PPAP', v:s => ELIG[s.id].early, f:s => ELIG[s.id].early === 'Early involvement' ? 'Early' : '<span class="mini">Standard</span>'},
      {k:'contract', l:'Contract type', v:s => ELIG[s.id].contract, f:s => `<span class="mini">${esc(ELIG[s.id].contract)}</span>`},
      {k:'exp', l:'Days to expiry', n:true, v:s => ELIG[s.id].daysExpiry, f:s => num(ELIG[s.id].daysExpiry)},
      {k:'rc', l:'Reclassify', v:s => ELIG[s.id].reclass === 'Yes' ? 0 : 1, f:s => ELIG[s.id].reclass === 'Yes' ? `<span data-tip="${esc(ELIG[s.id].reason)}"><b>Yes</b> <span class="mini">${esc(ELIG[s.id].reason)}</span></span>` : '<span class="mini">Annual</span>'}], rows, {sort:{k:'rc', d:1}, box:true})}
      <p class="mini" style="margin-top:14px">Eligibility is a recommendation for nomination. The classification-change trigger uses an estimated classification from 3 months ago.</p>`)}
  </div>
  <div class="stackf">
   ${fold('f-pq', 'Contract type and lever by quadrant', 'Savings target · contract · lever', `<div class="scroll"><table><thead><tr><th>Quadrant</th><th class="n">Savings target*</th><th>Contract type</th><th>Sourcing lever</th></tr></thead><tbody>${Pr.quads.map(q => `<tr><td>${qp(q.quad)}</td><td class="n">${pct(q.saving, 1)}</td><td>${esc(q.contract)}</td><td>${esc(q.lever)}</td></tr>`).join('')}</tbody></table></div>`)}
   ${fold('f-pf', 'Systems and data flows', `${Pr.fields.length} fields`, `<div class="scroll"><table><thead><tr><th>Field</th><th>Stored in</th><th>Shared with</th><th>Refresh</th><th>Owner</th></tr></thead><tbody>${Pr.fields.map(x => `<tr><td><b>${esc(x.field)}</b></td><td>${esc(x.stored)}</td><td>${esc(x.shared)}</td><td>${esc(x.refresh)}</td><td>${esc(x.owner)}</td></tr>`).join('')}</tbody></table></div><p class="mini" style="margin-top:12px">ERP and portal links are a future step; today the workbook and dashboard hold the data.</p>`)}
   ${fold('f-pa', 'Assumptions', 'Team proposals to confirm', `<ul class="plain">${Pr.assumptions.map(a => `<li>${esc(a)}</li>`).join('')}</ul>`)}
  </div>`;
}


/* ---------- 8 · Implementation roadmap (brief 12) ---------- */
const PHC = ['#003B7A', '#0F766E', '#B45309', '#475569'];
function viewRoadmap() {
  const R = D.roadmap, ph = R.phases, MX = 24, sc = R.scope;
  const pf = ST.ui.rp || 'All';
  const ms = R.milestones.filter(m => pf === 'All' || m.phase.startsWith(pf));
  const gates = ph.map(p => p.end);
  const gantt = `<div class="gantt"><div class="gh"><span></span>${Array.from({length:MX}, (_, i) => `<span class="gm">${(i + 1) % 3 === 0 || i === 0 ? i + 1 : ''}</span>`).join('')}</div>
    ${ph.map((p, i) => `<div class="gr"><span class="gl">${esc(p.phase)}</span><div class="gb" style="grid-column:${p.start + 1} / ${p.end + 2};background:${PHC[i]}" data-tip="${esc(`<b>${p.phase}</b><br>${p.timing}<br>Gate: ${p.gate}`)}">${p.end - p.start >= 4 ? esc(p.gate) + ' ' : ''}◆</div></div>`).join('')}
    <div class="gx">Month 1 = start of design · Phase 4 continues every year after month 12</div></div>`;
  const hi = R.risks.filter(r => r.level === 'High').length;
  const pm = R.totals['Person-months (people x dedication x months)'], ppl = R.totals['People to assign (whole people)'], mo = R.totals['Months in the phase'];
  const cards = ph.map((p, i) => `<div class="cl" style="border-top:4px solid ${PHC[i]}"><div class="t">${esc(p.phase)} · <span class="mini">${esc(p.timing)}</span></div>
    <p class="act"><b>${esc(p.activities)}</b></p>
    <p class="mini" style="margin-top:10px">Gate: <b>${esc(p.gate)}</b> · ${esc(p.by)}</p>
    <p class="mini" style="margin-top:6px">${ppl[i]} people · ${mo[i]} months · ${num(pm[i], 1)} person-months${i === 3 ? ' per year' : ''}</p>
    <p class="mini zf" style="margin-top:6px">${esc(R.benefits[i].baseline)}</p></div>`).join('');
  const lvlPill = l => `<span class="pill ${l === 'High' ? 'r-Red' : l === 'Medium' ? 'r-Amber' : 'r-Green'}">${l}</span>`;
  const stat = s => `<span class="status ${s === 'Done' ? 'st-ok' : s === 'In progress' ? 'st-open' : s.startsWith('Prepared') ? 'st-ok' : 'st-def'}">${esc(s)}</span>`;
  const res = `<div class="scroll"><table><thead><tr><th>Role</th>${ph.map(p => `<th class="n">${p.phase.split(' · ')[1]}<br><span class="mini">people × dedication</span></th>`).join('')}</tr></thead><tbody>${R.resources.map(r => `<tr><td>${esc(r.role.split(' (')[0])}</td>${r.fte.map((v, k) => `<td class="n">${v ? v + ' × ' + Math.round((r.ded[k] || 0) * 100) + '%' : '–'}</td>`).join('')}</tr>`).join('')}
    <tr class="lv"><td><b>People to assign (whole people)</b></td>${ppl.map(v => `<td class="n"><b>${v}</b></td>`).join('')}</tr><tr><td>Months in the phase</td>${mo.map(v => `<td class="n">${v}</td>`).join('')}</tr><tr class="lv"><td><b>Person-months (people × dedication × months)</b></td>${pm.map(v => `<td class="n"><b>${num(v, 1)}</b></td>`).join('')}</tr></tbody></table></div>
    <p class="mini" style="margin-top:10px">Each cell reads people × dedication: whole persons assigned to the phase and the share of working time each gives (100% = full time, 50% = half time, 25% = one day a week). A part-time person, such as an intern, is a whole person with a lower dedication. Months are how long the phase lasts; person-months = people × dedication × months. Indicative effort: a team assumption to size with ZF, not ZF data.</p>`;
  return `<h1>Implementation roadmap</h1>
  <p class="lede">Four phases · 12 months to global go-live · each phase closed by a commodity-team gate</p>
  <div class="cards">
   ${card('Months to go-live', ph[2].end, 'Design, pilot, rollout', '', true)}
   ${card('Milestones', R.milestones.length, `${R.milestones.filter(m => m.status.startsWith('Prepared')).length} prepared in this project`)}
   ${card('Pilot scope', money(sc.spend), `${sc.n} · ${esc(R.plant)} · ${sc.share.split(' of')[0]} of plant direct spend`)}
   ${card('Effort to go-live', num(pm[0] + pm[1] + pm[2], 0), 'Person-months, indicative')}
   ${card('High risks', hi, `${R.risks.length} implementation risks`)}
  </div>
  ${panel('c12', 'Timeline', 'Months from start · ◆ decision gate', tag('A'), gantt)}
  <h2 class="sec">Phases</h2>
  <div class="cls4">${cards}</div>
  <div class="grid">
   ${panel('c7', 'Pilot proposal', `${esc(R.plant)} · three commodities, one per quadrant`, tag('C', 'A'), table('pilot', [
      {k:'name', l:'Category', f:p => `<b>${esc(p.name)}</b>`}, {k:'quad', l:'Kraljic', f:p => qp(p.quad)}, {k:'spend', l:'Spend', n:true, f:p => money(p.spend)}, {k:'nsup', l:'Suppliers', n:true},
      {k:'pilot', l:'Pilot', v:p => p.pilot === 'Yes' ? 0 : 1, f:p => p.pilot === 'Yes' ? `<span class="status st-ok">${esc(p.role)}</span>` : `<span class="mini">${esc(p.role)}</span>`}], R.pilot, {sort:{k:'pilot', d:1}}))}
   ${panel('c5', 'Resources', 'Whole people, their dedication and months per phase', tag('A'), res)}
   ${panel('c12', 'Milestones and owners', `${ms.length} milestones`, tag('A'), `<div class="chips" style="margin-bottom:16px">${['All', ...ph.map(p => p.phase.split(' · ')[0])].map(c => `<button class="chip ${pf === c ? 'on' : ''}" data-ui="rp:${c}">${c === 'All' ? 'All' : 'Phase ' + c}</button>`).join('')}</div>${table('ms', [
      {k:'phase', l:'Phase', f:m => `<span class="pill" style="background:${PHC[+m.phase[0] - 1]}">${esc(m.phase)}</span>`}, {k:'milestone', l:'Milestone', f:m => `<b>${esc(m.milestone)}</b>`}, {k:'owner', l:'Owner'},
      {k:'start', l:'Months', f:m => m.start === m.end ? 'M' + m.start : `M${m.start}–${m.end}`, v:m => m.start}, {k:'status', l:'Status', f:m => stat(m.status)}], ms, {sort:{k:'start', d:1}, box:true})}`)}
   ${panel('c12', 'Implementation risks', 'Probability × impact', tag('A'), table('rk', [
      {k:'risk', l:'Risk', f:r => `<b>${esc(r.risk)}</b>`}, {k:'phase', l:'Phase'}, {k:'score', l:'Score', n:true, f:r => `${r.score} <span class="mini">(${r.p}×${r.i})</span>`}, {k:'level', l:'Level', f:r => lvlPill(r.level), v:r => r.score},
      {k:'mitigation', l:'Mitigation'}, {k:'owner', l:'Owner'}], R.risks, {sort:{k:'score', d:-1}, box:true}))}
  </div>
  <div class="stackf">
   ${fold('f-rb', 'Expected benefit by phase', 'Quantified in the Results section', `<div class="scroll"><table><thead><tr><th>Phase</th><th>Expected benefit</th><th>How measured</th><th>Baseline today</th></tr></thead><tbody>${R.benefits.map(b => `<tr><td><b>${esc(b.phase)}</b></td><td>${esc(b.benefit)}</td><td>${esc(b.measure)}</td><td>${esc(b.baseline)}</td></tr>`).join('')}</tbody></table></div>`)}
   ${fold('f-ra', 'Assumptions', 'Team proposals to confirm', `<ul class="plain">${R.assumptions.map(a => `<li>${esc(a)}</li>`).join('')}</ul>`)}
  </div>`;
}


/* ---------- results & recommendations ---------- */
function viewResults() {
  const X = D.results, E = D.execSummary;
  const fv = (label, v) => {
    if (v === null || v === undefined || v === '') return '–';
    if (typeof v === 'string') return esc(v);
    if (/\(USD|USD a year|\(USD\)/.test(label)) return money(v);
    if (/share|Share|reduction at|Change in/.test(label) && Math.abs(v) <= 1.5) return (v * 100).toFixed(Math.abs(v) < 0.1 || /Change/.test(label) ? 1 : 0) + '%';
    if (/%\)/.test(label)) return v.toFixed(1) + '%';
    if (/points/.test(label)) return '+' + v;
    return Number.isInteger(v) ? num(v, 0) : num(v, 1);
  };
  const bl = X.baseline.map(b => `<tr><td>${esc(b.label)}</td><td class="n"><b>${fv(b.label, b.value)}</b></td><td class="mini">${esc(b.source)}</td></tr>`).join('');
  const bn = X.benefits.map(b => `<tr class="${b.base !== null && b.low === null ? 'lv' : ''}"><td>${esc(b.label)}</td><td class="n">${fv(b.label, b.base)}</td><td class="n">${fv(b.label, b.low)}</td><td class="n"><b>${fv(b.label, b.mid)}</b></td><td class="n">${fv(b.label, b.high)}</td><td class="mini">${esc(b.note || '')}</td></tr>`).join('');
  const lim = X.limits.map(l => `<tr><td><b>${esc(l.limit)}</b></td><td>${esc(l.impact)}</td><td>${esc(l.address)}</td></tr>`).join('');
  return `<h1>Results & recommendations</h1>
  <p class="lede">What the model shows, what it could deliver against today's baseline, and what to decide next</p>
  <div class="cards">${E.glance.map((g, i) => card(g.label, i === 0 || i === 3 ? g.value : `<span style="font-size:.68em">${g.value}</span>`, '', '', i === 0)).join('')}</div>
  ${panel('c12', 'Executive summary', 'One page · also in the workbook (Executive Summary sheet)', tag('C', 'A'), `<p>${esc(E.objective)}</p>`)}
  <div class="grid">
   ${panel('c6', 'Key findings', 'From the scorecard data', tag('C'), `<ul class="plain">${X.findings.map(f => `<li>${esc(f)}</li>`).join('')}</ul>`)}
   ${panel('c6', 'Expected benefits, base case', 'Against the baseline · scenario assumptions', tag('A'), `<ul class="plain">${E.benefits.map(b => `<li><b>${esc(b.area)}</b> ${esc(b.text)}</li>`).join('')}</ul>`)}
   ${panel('c12', 'Benefits by scenario', 'Low / Base / High · every share and uplift is a team assumption', tag('A', 'C'), `<div class="scroll"><table><thead><tr><th>Measure</th><th class="n">Baseline</th><th class="n">Low</th><th class="n">Base</th><th class="n">High</th><th>Basis</th></tr></thead><tbody>${bn}</tbody></table></div>`)}
   ${panel('c12', 'Recommendations for management', `${X.recs.length} decisions`, tag('A'), table('recs', [
      {k:'rec', l:'Recommendation', f:r => `<b>${esc(r.rec)}</b>`}, {k:'evidence', l:'Evidence'}, {k:'owner', l:'Owner'}, {k:'phase', l:'Phase'}, {k:'decision', l:'Decision needed'}], X.recs))}
   ${panel('c12', 'Next 90 days', '', tag('A'), `<ul class="plain">${X.steps.map(t => `<li>${esc(t)}</li>`).join('')}</ul>`)}
  </div>
  <div class="stackf">
   ${fold('f-rbase', 'Baseline today', 'Starting point for every benefit', `<div class="scroll"><table><thead><tr><th>Measure</th><th class="n">Value</th><th>Source</th></tr></thead><tbody>${bl}</tbody></table></div>`)}
   ${fold('f-rlim', 'Limitations of the model', 'All data come from market analysis and assumptions', `<div class="scroll"><table><thead><tr><th>Limitation</th><th>Effect</th><th>How to address</th></tr></thead><tbody>${lim}</tbody></table></div>`)}
  </div>`;
}

/* ---------- explore pages ---------- */
function viewDirectory() {
  const L = sups(), tot = sum(L, spendOf) || 1;
  const ub = (v, c) => `<span class="ub"><span class="ut"><i style="width:${Math.max(0, Math.min(100, v))}%;background:${c}"></i></span><b>${v}</b></span>`;
  return `<h1>Supplier directory</h1><p class="lede">${L.length} suppliers · click a row to open its scorecard</p>
  ${panel('c12', '', '', '', table('dir', [
    {k:'name', l:'Supplier', f:s => `<div class="nm2">${esc(s.name)}<small>${esc(s.l2name)} · <span style="font-family:var(--mono)">${s.id}</span></small></div>`}, {k:'country', l:'Country'},
    {k:'kraljic', l:'Kraljic', f:s => qp(s.kraljic)},
    {k:'spend', l:'Spend', n:true, f:s => `${money(spendOf(s))}<span class="sub">${pct(spendOf(s) / tot, 1)} of total</span>`, v:spendOf},
    {k:'spi', l:'Performance Index', n:true, f:s => ub(s.spi, TCOL[s.tier])}, {k:'classification', l:'Our classification', f:s => tp(s.tier)}, {k:'zf', l:'ZF class (indicative)', v:s => s.zfClass, f:s => `<span class="pill ${s.zfClass === 'A' ? 'z-A' : s.zfClass === 'R' ? 'z-R' : 'z-Rs'}">${s.zfClass === 'R with SBH' ? 'R · SBH' : s.zfClass}</span>`}, {k:'soft', l:'Soft factors', v:s => s.softN, f:s => `<span class="mini" data-tip="Calculated proxies from our scorecard scores, not ZF ratings. The rest are Pending Assessment.">${s.softN} of 13 rated (proxy)</span>`},
    {k:'riskIdx', l:'Risk index', n:true, f:s => ub(s.riskIdx, RCOL[s.riskLevel])}, {k:'na', l:'Alerts', n:true, v:s => s.alerts.length, f:s => s.alerts.length ? `<span class="ic ${s.alerts.some(a => a.sev === 'hi') ? 'hi' : 'md'}">${s.alerts.length}</span>` : '<span class="mini">–</span>'}], L, {sort:{k:'spend', d:-1}, click:s => 'supplier-' + s.id}))}`;
}
function viewProducts() {
  const L = D.products.filter(p => !ST.f.plant || p.country === ST.f.plant);
  return `<h1>Products</h1><p class="lede">${L.length} products · click a row for its supply lines</p>
  ${panel('c12', '', '', '', table('prods', [
    {k:'name', l:'Product', f:p => `<b>${esc(p.name)}</b> <span class="mini">${p.id}</span>`}, {k:'country', l:'Plant'}, {k:'family', l:'Family'},
    {k:'spend', l:'Material spend', n:true, f:p => money(p.spend)}, {k:'lines', l:'Lines', n:true}, {k:'ssLines', l:'Single-source', n:true}, {k:'teamKraljic', l:'Team view', f:p => p.teamKraljic ? qp(p.teamKraljic) : '—'}], L, {sort:{k:'spend', d:-1}, click:p => 'product-' + p.id}))}`;
}
function viewProduct(id) {
  const p = P[id]; if (!p) return viewProducts();
  const ls = (LBP[id] || []);
  const plk = D.productLineKpis.filter(k => k.prod === id);
  return `<div class="crumb"><a data-go="products">← Products</a></div><h1>${esc(p.name)} <span class="sid">${p.id}</span></h1>
  <p class="meta">${esc(p.country)} plant · ${esc(p.family)} · ${num(p.units)} units a year · ${money(p.spend)} material spend</p>
  <div class="grid">
   ${panel('c12', 'Raw materials', '', tag('R'), `<p style="margin:0">${esc(p.rm)}</p>`)}
   ${panel('c12', 'Supply lines', `${ls.length} lines · ${ls.filter(l => l.single === 'Yes').length} single-source`, tag('A', 'S', 'C'), ls.length ? table('plines', [
     {k:'sup', l:'Supplier', f:l => `${supLink(S[l.sup])}<div class="mini">${esc(l.pn)}</div>`, v:l => S[l.sup].name}, {k:'l2', l:'Category', f:l => catLink(l.l2)},
     {k:'spend', l:'Spend', n:true, f:l => money(l.spend)}, {k:'single', l:'Sole supplier', f:l => l.single === 'Yes' ? '<b style="color:var(--r)">Yes</b>' : esc(l.single)},
     {k:'k', l:'Kraljic', f:l => qp(S[l.sup].kraljic), v:l => S[l.sup].kraljic}, {k:'t', l:'Classification', f:l => tp(S[l.sup].tier), v:l => S[l.sup].tier}, {k:'r', l:'Risk', f:l => rp(S[l.sup].riskLevel), v:l => S[l.sup].riskIdx}], ls, {sort:{k:'spend', d:-1}}) : '<p class="empty">No supply lines for this product.</p>')}
  </div>
  <div class="stackf">${plk.length ? fold('f-plk-' + id, 'Product tests', `${plk.length} lines`, `<div class="scroll"><table><thead><tr><th>Supplier</th><th>Test 1</th><th class="n">Value</th><th>Test 2</th><th class="n">Value</th><th class="n">Score</th></tr></thead><tbody>${plk.map(k => `<tr><td>${supLink(S[k.sup])}</td><td>${esc(k.k1)}</td><td class="n">${k.v1 === 'n/a' ? 'n/a' : num(k.v1, 2) + '%'}</td><td>${esc(k.k2)}</td><td class="n">${k.v2 === 'n/a' ? 'n/a' : num(k.v2, 2) + '%'}</td><td class="n"><b>${k.score ?? '—'}</b></td></tr>`).join('')}</tbody></table></div>`) : ''}</div>`;
}
function viewMethod() {
  const tot = sum(D.suppliers, s => s.spend), chk = D.meta.check;
  let mis = 0; D.suppliers.forEach(s => { const p = perf(s, MONTHS); if (Math.abs((p.otd ?? 0) - (s.kpiVals[7] ?? 0)) > .01 || Math.abs((p.otif ?? 0) - (s.kpiVals[8] ?? 0)) > .01 || (s.kpiVals[0] != null && Math.abs(p.ppm - s.kpiVals[0]) > .05)) mis++; });
  const W = D.areaWeights.weights;
  return `<h1>Data and method</h1><p class="lede">Source: ${esc(D.meta.source)} · exported ${esc(D.meta.exportedAt)}</p>
  <div class="grid">
   ${panel('c6', 'Data types', '', '', `<table><tbody>${Object.entries(TAGS).map(([k, v]) => `<tr><td>${tagFull(k)}</td><td>${esc(v[1])}</td></tr>`).join('')}<tr><td>${pend()}</td><td>Soft factor not yet assessed. No score is generated.</td></tr></tbody></table>`)}
   ${panel('c6', 'Load checks', '', '', `<div class="${Math.abs(tot - chk.totalSpend) < 1 && mis === 0 ? 'okbox' : 'warnbox'}">Total spend ${money(tot)} matches the workbook (difference $${num(Math.abs(tot - chk.totalSpend), 2)})<br>Suppliers ${D.suppliers.length} of ${chk.suppliers}<br>OTD, OTIF and PPM rebuilt from ${D.deliveries.length} delivery rows: ${mis} mismatches</div>`)}
   ${panel('c6', 'Supplier Performance Index weights', 'Brief Table 2', tag('A'), `<table><thead><tr><th>Area</th>${QUADS.map(q => `<th class="n">${q}</th>`).join('')}</tr></thead><tbody>${AREAS.map(a => `<tr><td>${a}</td>${W[a].map(w => `<td class="n">${pct(w, 0)}</td>`).join('')}</tr>`).join('')}</tbody></table><p class="note">Performance classification: A ≥ 85 · B ≥ 70 · C ≥ 55 · D below. Knockouts: IATF expired, safety defect at OEM, ethics or legal breach.</p>`)}
   ${panel('c6', 'Assumed savings targets* and alert rules', '', tag('A'), `<table><tbody>${Object.entries(D.savingsTarget).map(([q, v]) => `<tr><td>${qp(q)}</td><td>${pct(v, 0)} a year</td></tr>`).join('')}</tbody></table><p class="note">* Our own yearly rates, not ZF targets: the brief gives 2–3% only as an example. Rates are averages per quadrant. Where a Bottleneck supplier has a competitor, price can be negotiated. Sole-source suppliers hold the bargaining power, so we expect no price saving and ask instead for non-price terms (shorter delivery times, firm volumes, safety stock) in exchange for something ZF can offer, such as forecast visibility or a longer agreement. Context benchmark (not ZF data): CAPS Research via ISM reports 3.1% average, 2.5% for industrial manufacturing.</p><p class="note">Supplier Performance Index drop ≥ 10 pts · PPM above target twice · OTD &lt; 90% · IATF expiring in 60 days.</p>`)}
  </div>
  <div class="grid">
   ${panel('c12', 'Two systems, kept separate', 'They answer different questions and must never be merged', '', `<div class="split2">
     <div><h4>Kraljic matrix &mdash; how important and how risky</h4><p class="note">Classifies the <b>purchasing category</b> by business importance and supply risk into Strategic, Leverage, Bottleneck or Non-critical. It sets the sourcing lever, the Supplier Performance Index weights and the savings target. It says nothing about how well a supplier performs.</p></div>
     <div><h4>Performance classification A&ndash;D &mdash; how well the supplier performs</h4><p class="note">Evaluates the <b>individual supplier</b> from 22 KPIs &rarr; Supplier Performance Index (0&ndash;100) &rarr; A, B, C or D. It sets the development action, the review cadence and new-business eligibility. It says nothing about how important the purchase is.</p></div>
    </div>
    <p class="note" style="margin-top:12px"><b>A Strategic supplier in classification C or D is not an error.</b> A supplier can make a critical, hard-to-replace component and still deliver late or with defects &mdash; and that combination is the highest priority (P1), precisely because it is hard to replace. Improving the classification does not change the Kraljic quadrant, and improving the quadrant is not something a supplier can do at all.</p>`)}
   ${panel('c7', 'How the Supplier Performance Index (called SPI in the brief) is built', 'Five steps, nothing hidden', '', `<ol class="steps">
     <li><b>Measure 22 KPIs</b> in the six areas of the brief: Quality (7), Delivery (5), Cost (3), Innovation (2), Compliance &amp; ESG (4) and Risk (1). Each has a formula, a source and a target.</li>
     <li><b>Score each KPI 1&ndash;5</b> against its thresholds, so a PPM figure and a percentage become comparable. Where lower is better, the scale is inverted.</li>
     <li><b>Average into six area scores</b>, still 1&ndash;5. These are what the radar on each supplier page draws.</li>
     <li><b>Weight by Kraljic quadrant</b> &mdash; Cost carries 35% for Leverage, Delivery and Risk carry 55% together for Bottleneck, Innovation carries 0% for Non-critical.</li>
     <li><b>Convert to 0&ndash;100</b> with (score &minus; 1) &divide; 4 &times; 100, then classify: A from 85, B from 70, C from 55, D below. Three knockouts force D whatever the Supplier Performance Index.</li>
    </ol>
    <p class="note">Two suppliers with identical area scores can hold different index values, because the weights depend on their quadrant. A supplier can be classification D with a decent Supplier Performance Index, because a knockout overrides the score &mdash; the action plan always names the knockout first.</p>`)}
   ${panel('c6', 'Soft factors &mdash; judgement, not scored', 'Proxies for 6 of 13 questions', '', `<p class="note">Hard facts are measured numbers (scorecard and risk index). Soft factors are judgements made together by the buyer and engineering team. The questions come from ZF&rsquo;s own Part Family Strategy template: <b>commercial performance</b>, <b>portfolio and technology fit</b> and <b>engineering performance</b>, each rated Low / Medium / High (1 / 3 / 5). <b>PFS</b> means Part Family Strategy: ZF groups similar parts into a part family and a <b>match pair team</b> (one buyer plus one engineer) decides the strategy for it. We hold no ZF ratings, so six questions get a <b>calculated proxy</b> from our own scorecard scores (simulated data, not ZF data) and the other seven stay Pending Assessment. Nothing is scored and the index is unchanged.</p>${softTable()}<p class="note"><b>Our principles:</b> flexible (the team can add or reword questions), iterative (version 1, improved each round) and self-defined metrics (ZF gave no limits, so the team defines each level).</p>`)}
   ${panel('c7', 'Our classification A–D and ZF\u2019s key, side by side', 'Same Performance Index, two sets of cut-offs · counts of our 140 suppliers', '', `${zfCross()}<p class="note"><b>It is not a one-to-one match.</b> Both classes come from the same Performance Index; only the cut-offs differ. ZF: 75–100 = A, 41–74 = R, 0–40 = R with SBH (silent business hold). Ours: 85 / 70 / 55. So our <b>A</b> is always ZF <b>A</b>; our <b>B</b> is ZF <b>A</b> from 75 and ZF <b>R</b> from 70 to 74; our <b>C</b> is always ZF <b>R</b>; our <b>D</b> is ZF <b>R</b> from 41 to 54 and ZF <b>R with SBH</b> below 41 or with a knockout. ZF <b>Z</b> (phase-out) is a team decision and is never calculated.</p>`)}
   ${panel('c6', 'Which country do we use for a supplier?', 'Confirmed by both professors', '', `<p class="note"><b>The selling entity, not the parent.</b> In B2B each legal entity of a group sells, ships and invoices with its own processes, so the supplier country is the country of the entity that sells to ZF. It drives the country risk, logistics and the map. The parent company name stays in the database, but its country is not used.</p><p class="note"><b>Example:</b> Siemens Digital Industries Software, the software unit that licenses the PLM tools, is United States. Siemens AG (the parent) is Germany and is not used.</p>`)}
   ${panel('c12', 'The brief\u2019s letters in 9a (A, R, Z, S/N) in plain words', 'Class = what the supplier means to us · Status = may we give new business now?', '', `<div class="scroll"><table><thead><tr><th>Our tier</th><th>Brief 9a says</th><th>What the letter means in ZF</th><th>What our model does</th></tr></thead><tbody>
     <tr><td>${tp('A')}</td><td><b>A</b></td><td>Approved supplier, main business partner.</td><td>Matches. Preferred partner, eligible for new business.</td></tr>
     <tr><td>${tp('B')}</td><td><b>R</b></td><td>Restricted supplier: works with us, but with some restrictions.</td><td>Good match. Development plan for the weakest area; still eligible for new business.</td></tr>
     <tr><td>${tp('C')}</td><td><b>Z</b></td><td>Z is a <i>decision</i> to end the relationship (phase-out). The brief\u2019s C is only &ldquo;improvement plan, no new business until recovery&rdquo;, which in ZF is a temporary <i>hold</i>, not Z.</td><td>Formal improvement plan (8D, monthly review). Not eligible for new business until it recovers. Never labelled Z by the model.</td></tr>
     <tr><td>${tp('D')}</td><td><b>S/N</b></td><td>S/N BH = Silent / New Business Hold: a <i>status</i> that blocks new business, not a class.</td><td>Escalation, corrective plan in 30 days, alternative supplier. If it does not recover, the team may decide Z; the model never does it alone.</td></tr></tbody></table></div>
     <p class="note"><b>Simple version:</b> ZF uses two separate labels. The <b>class</b> (A, R, Z) says what the supplier means to us. The <b>status</b> (SBH/NBH) says whether we may award new business right now. The brief squeezes both into one letter per tier, so C and D are shown as &ldquo;no new business until recovered&rdquo; and Z stays a human decision.</p>`)}
   ${panel('c5', 'The ZF classification key', 'ZF PM Supplier Classification 2024 · WICF_S3_0097', '', `<table><thead><tr><th>Key</th><th>Meaning</th></tr></thead><tbody>
     <tr><td><b>A</b></td><td>Approved supplier &mdash; main business partner</td></tr>
     <tr><td><b>R</b></td><td>Restricted supplier &mdash; restrictions such as capacity, sustainability or watch-out list</td></tr>
     <tr><td><b>Z</b></td><td>Phase-out supplier &mdash; a decision by the part-family match-pair team, never calculated</td></tr>
     <tr><td><b>SBH / NBH</b></td><td>Silent / New Business Hold &mdash; excluded from awarding</td></tr>
    </tbody></table>
    <p class="note"><b>Our A&ndash;D is a proposal, not ZF's key.</b> ZF uses three classes plus a status, with bands 75 / 41 / 0; we use four bands (85 / 70 / 55) because brief Table 3 asks for four. Both are shown on every supplier page. Only A and R may receive new business; Z and anything on hold may not.</p>`)}
  </div>
  <div class="stackf">${fold('f-open', 'Known limitations', `${D.openPoints.length} points from the workbook`, `<div class="scroll"><table><thead><tr><th>Point</th><th>Detail</th><th>Where</th><th>Suggested action</th></tr></thead><tbody>${D.openPoints.map(o => `<tr><td><b>${esc(o.point)}</b></td><td>${esc(o.detail)}</td><td class="mini">${esc(o.where)}</td><td class="mini">${esc(o.action)}</td></tr>`).join('')}</tbody></table></div>`)}</div>`;
}
/* ---------- Sourcing simulation ---------- */
const SIM_DEF = {cost:3, cap:50};
const simCats = () => D.categories.filter(c => D.suppliers.filter(x => x.l2 === c.code).length >= 2);
const simEligible = s => (s.tier === 'A' || s.tier === 'B') && !s.knockout && s.riskLevel !== 'Red';
const simWhy = s => !(s.tier === 'A' || s.tier === 'B') ? `classification ${s.tier}` : s.knockout ? 'knockout' : s.riskLevel === 'Red' ? 'Red risk level' : '';
function simInit() {
  const sim = ST.sim ||= {};
  const cats = simCats();
  if (!sim.cat || !cats.find(c => c.code === sim.cat)) { const c0 = cats.find(c => c.quadrant === 'Strategic' && D.suppliers.filter(x => x.l2 === c.code).length >= 3) || cats[0]; sim.cat = c0.code; sim.from = sim.to = null; }
  const L = D.suppliers.filter(x => x.l2 === sim.cat).sort((a, b) => b.spend - a.spend);
  if (!sim.from || !L.find(x => x.id === sim.from)) sim.from = L[0].id;
  if (!sim.to || sim.to === sim.from || !L.find(x => x.id === sim.to)) { const cand = L.filter(x => x.id !== sim.from && simEligible(x)).sort((a, b) => b.spi - a.spi)[0] || L.find(x => x.id !== sim.from); sim.to = cand.id; }
  if (sim.pct == null) sim.pct = 30;
  if (sim.cost == null) sim.cost = SIM_DEF.cost;
  if (sim.cap == null) sim.cap = SIM_DEF.cap;
  return {sim, L};
}
document.addEventListener('change', e => { const k = e.target.dataset && e.target.dataset.sim; if (!k) return;
  const sim = ST.sim ||= {}; sim[k] = ['pct', 'cost', 'cap'].includes(k) ? +e.target.value : e.target.value;
  if (k === 'cat') { sim.from = sim.to = null; } render(true); });
document.addEventListener('input', e => { const k = e.target.dataset && e.target.dataset.simr; if (!k) return; const lab = document.getElementById('sv-' + k); if (lab) lab.textContent = e.target.value + '%'; });
document.addEventListener('click', e => { const b = e.target.closest('[data-simp]'); if (!b) return; const {sim, L} = simInit(); const p = b.dataset.simp;
  if (p === 'weak') { const w = L.slice().sort((a, b) => a.spi - b.spi)[0]; sim.from = w.id; sim.pct = 100; sim.to = null; }
  else if (p === 'top') { sim.from = L[0].id; sim.pct = 30; sim.to = null; }
  else { delete sim.pct; delete sim.cost; delete sim.cap; sim.from = sim.to = null; }
  render(true); });

/* ---------- Supplier Portal (concept mockup, simulated) ---------- */
const PT_TABS = [['perf', '1 · My Performance'], ['rfq', '2 · RFQ Invitations'], ['quote', '3 · Submit a Quote'], ['docs', '4 · Documents & Actions']];
function ptRfqs(s) {
  const el = ELIG[s.id]; if (!el || el.eligible !== 'Yes') return [];
  const ls = (LBS[s.id] || []).slice().sort(by(l => l.spend, -1)).slice(0, 3), n = +s.id.slice(1);
  return ls.map((l, i) => ({id:`RFQ-2027-${String(n * 3 + i).padStart(3, '0')}`, prod:P[l.prod]?.name || l.prod, plant:l.plant, vol:l.volume, unit:l.unit, price:l.price, due:['2026-12-11', '2026-12-18', '2027-01-15'][i], status:i === 2 ? 'Quoted' : 'Open'}));
}
function focusHTML(s, ks) {
  const nxt = s.spi >= 85 ? null : s.spi >= 70 ? ['A', 85] : s.spi >= 55 ? ['B', 70] : ['C', 55];
  const weak = ks.filter(r => r.sc != null && r.sc <= 3).sort(by(r => r.sc)).slice(0, 3);
  return `<p style="margin:0 0 8px">${nxt ? `Next classification <b>${nxt[0]}</b> from index <b>${nxt[1]}</b>: you need <b>+${(nxt[1] - s.spi).toFixed(1)} points</b>.` : 'You are at the top classification (A). Goal: hold an index of 85 or more.'}</p>${weak.length ? `<p class="mini" style="margin:0 0 4px">KPIs with the lowest scores:</p>${weak.map(r => `<div style="display:flex;justify-content:space-between;padding:3px 0;border-bottom:1px solid var(--line)"><span>${esc(r.k.name)}</span><b>${r.sc}</b></div>`).join('')}` : '<p class="mini">No KPI below score 4.</p>'}`;
}
function viewPortal() {
  const L = D.suppliers.slice().sort(by(x => x.name)); let s = S[ST.ui.psup] || S['S001']; ST.ui.psup = s.id;
  const tab = PT_TABS.some(x => x[0] === ST.ui.pt2) ? ST.ui.pt2 : 'perf', qi = QUADS.indexOf(s.kraljic), W = D.areaWeights.weights;
  const acts = actionsOf(s), rows = DEL[s.id] || [], X = rows.map(r => mLabel(r.month));
  const sel = `<label class="ptsel">Preview as supplier <select data-pt="sup">${L.map(x => `<option value="${x.id}" ${x.id === s.id ? 'selected' : ''}>${esc(x.name)} · ${x.id}</option>`).join('')}</select></label>`;
  const head = `<div class="ptbar"><div><div class="ptlogo">ZF Supplier Portal</div><div class="mini">Signed in as <b>${esc(s.name)}</b> (${s.id}) · ${esc(s.country)}</div></div>${sel}</div>
   <p class="note ptnote"><b>Concept mockup.</b> Nothing here is a working system: there is no sign-in, nothing is saved and nothing is sent. It shows what one supplier would see. Performance, certificates and actions come from the model (simulated demo data); RFQs and quote values are invented for illustration. Not ZF data.</p>
   <div class="seg ptseg">${PT_TABS.map(x => `<button data-ui="pt2:${x[0]}" class="${tab === x[0] ? 'on' : ''}">${x[1]}</button>`).join('')}</div>`;
  let body = '';
  if (tab === 'perf') {
    const ks = D.kpis.map((k, i) => ({k, v:s.kpiVals[i], sc:s.kpiScores[i]})).filter(r => r.v != null && r.v !== 'n/a');
    const ts = {x:X, min:80, max:100, unit:'%', dec:0, target:KPI.otd.target, series:[{name:'OTD', v:rows.map(r => r.otd), c:'var(--blue)'}, {name:'OTIF', v:rows.map(r => r.otifPct), c:'var(--cyan)'}]};
    body = `<div class="grid">
     ${panel('c4', 'Your classification', 'As of 31-Oct-2026', '', `<div class="main"><span class="pill t-${s.tier} big">Classification ${s.tier}</span></div><p class="spi" style="margin:10px 0 4px">Performance Index <b>${s.spi}</b> of 100</p>${scaleBar(s.spi, TIERSEG, [55, 70, 85])}<p class="act" style="margin-top:10px">${TIERACT[s.tier]}${s.knockout ? `<br><b style="color:var(--r)">Knockout: ${esc(s.knockout)}</b>` : ''}</p>`)}
     ${panel('c4', 'Your score by area', 'Score 1–5', '', `${AREAS.map((a, ai) => { const sc = s.areas[ai]; return `<div style="display:grid;grid-template-columns:1fr 90px 34px;gap:8px;align-items:center;padding:5px 0"><span>${a}</span><span class="abar"><i style="width:${sc ? sc / 5 * 100 : 0}%;background:${scCol(sc == null ? null : Math.round(sc))}"></i></span><b>${sc == null ? 'n/a' : sc.toFixed(1)}</b></div>`; }).join('')}`)}
     ${panel('c4', 'Your performance profile', 'Five dimensions, scored 1–5', '', radarSVG(s.areas) + `<div class="legend" style="margin-top:4px"><span><i class="dot" style="background:var(--blue)"></i>You</span><span><i class="dash"></i>Target 4.0</span></div>`)}
     ${panel('c4', 'Where to focus', 'Your gap to the next classification', '', focusHTML(s, ks))}
     ${panel('c4', 'Your delivery trend', 'Last 12 months', '', `<div class="fig sm" data-draw="trend" data-items="${esc(JSON.stringify(ts))}"></div><div class="legend" style="margin-top:8px">${ts.series.map(x => `<span><i class="dot" style="background:${x.c}"></i>${x.name}</span>`).join('')}</div>`)}
     ${panel('c7', 'Your KPIs', 'Your value against the target', '', `<table class="kt"><thead><tr><th>KPI</th><th class="n">Your value</th><th class="n">Target</th><th class="n">Score</th><th></th></tr></thead><tbody>${ks.map(r => `<tr><td>${esc(r.k.name)}</td><td class="n">${KFMT[r.k.key](r.v)}</td><td class="n mini">${esc(r.k.better === 'Lower' ? '≤ ' : r.k.better === 'Higher' ? '≥ ' : '') + esc(r.k.target)}</td><td class="n"><b>${r.sc ?? '—'}</b></td><td style="width:22px">${light(r.sc)}</td></tr>`).join('')}</tbody></table>`)}
     ${panel('c5', 'Your development plan', devPlan(s, acts) ? 'What ZF asks you to improve' : '', '', devPlanHTML(s, acts, true))}
     ${panel('c12', 'What a supplier sees and what stays inside ZF', 'The line the portal would have to keep', '', `<div class="scroll"><table><thead><tr><th>Visible to the supplier (own data only)</th><th>Never shown to the supplier</th></tr></thead><tbody><tr><td>Own performance classification (A–D) and index<br>Own KPIs, targets and trend<br>Own development plan and actions<br>Own certificates and document requests<br>RFQs it is invited to</td><td>Other suppliers, rankings and prices<br>ZF spend, share of category and sourcing simulation<br>Kraljic position and category strategy (supplier leverage)<br>Risk drivers behind the risk score<br>Soft-factor proxies and internal notes<br>Alternative suppliers</td></tr></tbody></table></div>`)}
    </div>`;
  } else if (tab === 'rfq') {
    const r = ptRfqs(s);
    body = `<div class="grid">${panel('c12', 'RFQ invitations', 'Requests for quotation ZF would send to you', '', r.length ? `<div class="scroll"><table><thead><tr><th>RFQ</th><th>Product</th><th>Plant</th><th class="n">Indicative annual volume</th><th>Quote due</th><th>Status</th></tr></thead><tbody>${r.map(x => `<tr><td><b>${x.id}</b></td><td>${esc(x.prod)}</td><td>${esc(x.plant)}</td><td class="n">${num(x.vol, 0)} ${esc(x.unit)}</td><td>${x.due}</td><td><span class="status ${x.status === 'Open' ? 'st-open' : 'st-ok'}">${x.status}</span></td></tr>`).join('')}</tbody></table></div><p class="note" style="margin-top:10px">Products and volumes are taken from your current supply lines in the model (simulated). The RFQ numbers, dates and status are invented.</p>` : `<p class="note"><b>No invitations.</b> Under our rules only suppliers with classification A or B, no knockout and not in the Red risk band can receive new business. ${esc(s.name)} is ${esc(simWhy(s))}, so it would not be invited until it recovers. This is the same rule used in Eligibility &amp; Triggers and in the Sourcing simulation.</p>`)}</div>`;
  } else if (tab === 'quote') {
    const r = ptRfqs(s), cur = r[0];
    body = `<div class="grid">${panel('c7', 'Submit a quote', 'Example form · nothing is sent or saved', '', r.length ? `<div class="simf ptq" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:14px 18px">
      <label>RFQ<select data-pt="rfq">${r.map(x => `<option value="${x.id}">${x.id} · ${esc(x.prod)}</option>`).join('')}</select></label>
      <label>Unit price (USD)<input type="number" step="0.01" min="0" data-pt="price" placeholder="${cur.price.toFixed(2)}" data-cur="${cur.price}"></label>
      <label>Lead time (weeks)<input type="number" min="0" data-pt="lt" placeholder="8"></label>
      <label>Minimum order quantity<input type="number" min="0" data-pt="moq" placeholder="100"></label>
      <label>Quote valid until<input type="date" data-pt="valid"></label>
      <label>Incoterm<select data-pt="inc"><option>FCA</option><option>DAP</option><option>EXW</option></select></label>
      <label style="grid-column:1/-1">Comment<textarea rows="3" data-pt="cmt" placeholder="Assumptions, volume breaks, tooling..."></textarea></label></div>
      <div style="display:flex;gap:10px;align-items:center;margin-top:14px;flex-wrap:wrap"><button class="btn pri" data-pt-submit>Submit quote</button><span id="pt-msg" class="mini"></span></div>`
      : `<p class="note">No open RFQ to quote on (see RFQ Invitations).</p>`)}
     ${panel('c5', 'What the ZF buyer would see', 'Live, from the price you type', '', r.length ? `<p class="mini">Reference price in the ZF record (simulated): <b>USD ${cur.price.toFixed(2)}</b></p><p id="pt-delta" class="note" style="margin-top:8px">Type a unit price to see the difference.</p><p class="mini" style="margin-top:10px">In a real portal the quote would then feed the sourcing comparison: price against the supplier’s Performance Index, risk and soft factors, as in the Sourcing simulation. Here it only shows the difference.</p>` : '<p class="mini">—</p>')}</div>`;
  } else {
    const dl = x => !x ? '' : x;
    const cert = (n, v, ex) => `<tr><td>${n}</td><td>${v === 'Valid' ? '<b style="color:var(--g)">Valid</b>' : v === 'Expired' ? '<b style="color:var(--r)">Expired</b>' : v === 'Renewal pending' ? '<b style="color:var(--a)">Renewal pending</b>' : esc(v)}</td><td>${esc(dl(ex))}</td><td><button class="chip" data-pt-mock>Upload new</button></td></tr>`;
    const doc = (n, v) => `<tr><td>${n}</td><td>${v === 'Yes' ? '<b style="color:var(--g)">Received</b>' : '<b style="color:var(--r)">Missing</b>'}</td><td><button class="chip" data-pt-mock>${v === 'Yes' ? 'Replace' : 'Upload'}</button></td></tr>`;
    const al = acts.length ? acts.map(a => `<tr><td>${stPill(a)}</td><td>${esc(a.type)} · ${esc(a.what)}<div class="mini">${esc(a.due || '')}</div></td><td><button class="chip" data-pt-mock>Acknowledge</button> <button class="chip" data-pt-mock>Add comment</button></td></tr>`).join('') : '<tr><td colspan="3" class="mini">No open actions.</td></tr>';
    body = `<div class="grid">
     ${panel('c6', 'Certificates', 'From the compliance data in the model', '', `<table><thead><tr><th>Certificate</th><th>Status</th><th>Expiry</th><th></th></tr></thead><tbody>${cert('IATF 16949', s.iatf, s.iatfExpiry)}${cert('ISO 9001', s.iso9001)}${cert('ISO 14001', s.iso14001)}${cert('ISO 45001', s.iso45001)}</tbody></table>`)}
     ${panel('c6', 'Documents requested', 'IMDS, CMRT and Code of Conduct', '', `<table><thead><tr><th>Document</th><th>Status</th><th></th></tr></thead><tbody>${doc('IMDS', s.imds)}${doc('CMRT', s.cmrt)}${doc('Code of Conduct', s.coc)}</tbody></table>`)}
     ${panel('c12', 'Your open actions', 'Two-way: you respond, ZF sees it', '', `<table><thead><tr><th>Status</th><th>Action</th><th></th></tr></thead><tbody>${al}</tbody></table><p class="mini" style="margin-top:10px">The buttons are examples and do nothing. In a real portal your reply would be logged against the action in the ZF action plan.</p>`)}
     ${panel('c12', 'Your comment on this scorecard', 'Example feedback box', '', `<textarea rows="3" style="width:100%" placeholder="Tell ZF if a figure looks wrong or add context (for example, a delivery delay caused by a customs hold)..." data-pt="fb"></textarea><div style="margin-top:10px"><button class="btn pri" data-pt-submit>Send comment</button> <span id="pt-msg" class="mini"></span></div>`)}
    </div>`;
  }
  return `<h1>Supplier Portal <span class="sid">concept</span></h1><p class="lede">What one supplier would see and do in a portal. A mockup with simulated data.</p>${head}${body}`;
}
document.addEventListener('change', e => { if (e.target.dataset.pt === 'sup') { ST.ui.psup = e.target.value; render(true); } });
document.addEventListener('input', e => { if (e.target.dataset.pt === 'price') { const c = +e.target.dataset.cur, v = +e.target.value, d = $('#pt-delta'); if (!d) return; if (!e.target.value) { d.textContent = 'Type a unit price to see the difference.'; return; } const df = v - c, p = df / c * 100; d.innerHTML = `Your price is <b style="color:var(${df <= 0 ? '--g' : '--r'})">${df <= 0 ? '' : '+'}${df.toFixed(2)} USD (${p > 0 ? '+' : ''}${p.toFixed(1)}%)</b> against the reference price.`; } });
document.addEventListener('click', e => { if (e.target.closest('[data-pt-submit]')) { const m = $('#pt-msg'); if (m) m.textContent = 'Mockup: nothing was sent or saved.'; } if (e.target.closest('[data-pt-mock]')) { e.target.closest('[data-pt-mock]').textContent = 'Example only'; } });

function viewSimulation() {
  const {sim, L} = simInit(); const c = C[sim.cat]; const A = S[sim.from], B = S[sim.to];
  const tot0 = sum(L, x => x.spend);
  const metrics = (spend) => { const t = sum(L, x => spend[x.id]); const sh = x => spend[x.id] / t;
    return {t, top: Math.max(...L.map(sh)), hhi: sum(L, x => sh(x) ** 2) * 10000, pi: sum(L, x => sh(x) * x.spi), risk: sum(L, x => sh(x) * x.riskIdx), cr: sum(L, x => sh(x) * x.countryRisk), n: L.filter(x => spend[x.id] > 1).length, ctry: new Set(L.filter(x => spend[x.id] > 1).map(x => x.country)).size, ab: sum(L.filter(x => x.tier === 'A' || x.tier === 'B'), sh)}; };
  const sp0 = {}; L.forEach(x => sp0[x.id] = x.spend);
  const volWant = A.volume * sim.pct / 100, volCap = B.volume * sim.cap / 100, vol = Math.min(volWant, volCap), capped = volWant > volCap;
  const spA = A.spend - vol * A.price, spB = B.spend + vol * B.price;
  const sp1 = {...sp0, [A.id]: spA, [B.id]: spB};
  const m0 = metrics(sp0), m1 = metrics(sp1);
  const dSpend = m1.t - m0.t, oneOff = vol * B.price * sim.cost / 100, ok = simEligible(B);
  const row = (lab, a, b, fmt, goodUp, tipTxt) => { const d = b - a, z = fmt(a) === fmt(b); const good = z ? null : (goodUp ? d > 0 : d < 0);
    return `<tr><td>${lab}${tipTxt ? ' ' + ic(tipTxt) : ''}</td><td class="n">${fmt(a)}</td><td class="n">${fmt(b)}</td><td class="n">${z ? '<span class="mini">no change</span>' : `<b style="color:var(${good ? '--g' : '--r'})">${d > 0 ? '▲' : '▼'} ${fmt(Math.abs(d))}</b>`}</td></tr>`; };
  const sel = (key, val, opts) => `<select data-sim="${key}">${opts.map(o => `<option value="${esc(o[0])}" ${o[0] === val ? 'selected' : ''}>${esc(o[1])}</option>`).join('')}</select>`;
  const catOpts = simCats().map(x => [x.code, `${x.code} · ${x.name} · ${D.suppliers.filter(y => y.l2 === x.code).length} suppliers · ${x.quadrant}`]);
  const supLab = x => `${x.name} · ${x.tier}${simEligible(x) ? '' : ' (not eligible: ' + simWhy(x) + ')'}`;
  const bars = x => { const a = sp0[x.id] / m0.t, b = sp1[x.id] / m1.t; return `<tr><td>${supLink(x)}${x.id === A.id ? ' <span class="mini">from</span>' : x.id === B.id ? ' <span class="mini">to</span>' : ''}</td><td>${tp(x.tier)}</td><td class="n">${x.spi}</td><td class="n">${x.riskIdx}</td><td>${esc(x.country)}</td><td class="n">${pct(a)}</td><td class="n"><b>${pct(b)}</b></td><td style="min-width:120px"><div style="display:flex;gap:2px;flex-direction:column"><i style="display:block;height:5px;width:${a * 100}%;background:var(--mute);opacity:.5"></i><i style="display:block;height:5px;width:${b * 100}%;background:var(--blue)"></i></div></td></tr>`; };
  const pr = ['2.1', '2.2', '3.4', '4.1', '4.2', '4.3'];
  const softRow = q => { const i = D.softFactors.findIndex(z => z.n === q), f = D.softFactors[i]; return `<tr><td>${esc(q)} <span class="mini">${esc(f.plain)}</span></td><td>${rateChip(A.soft[i])}</td><td>${rateChip(B.soft[i])}</td></tr>`; };
  const guide = {Strategic:'Strategic category: keep long-term agreements and early involvement; move volume gradually and only to a supplier of equal standing.', Leverage:'Leverage category: tenders and volume consolidation are normal levers, so shifting volume for price is a standard move.', Bottleneck:'Bottleneck category: the aim is security of supply (second source, safety stock), not the lowest price.', 'Non-critical':'Non-critical category: simplify and consolidate; the saving matters more than the supplier choice.'}[c.quadrant] || '';
  return `<h1>Sourcing simulation</h1>
  <p class="lede">A what-if: move part of one supplier's volume to another supplier in the same category and see what changes in spend, performance, risk and dependence.</p>
  <div class="grid">
   ${panel('c12', 'Set the scenario', 'Everything here is a simulation on simulated data and team assumptions · not a recommendation to switch suppliers', '', `
    <div class="chips" style="margin-bottom:12px"><button class="chip" data-simp="weak">Replace the weakest supplier</button><button class="chip" data-simp="top">Reduce dependence on the biggest supplier</button><button class="chip" data-simp="reset">Reset</button></div>
    <div class="simf" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:16px 20px">
     <label>Category<br>${sel('cat', sim.cat, catOpts)}</label>
     <label>Move volume away from<br>${sel('from', A.id, L.map(x => [x.id, `${x.name} · ${x.tier} · ${pct(x.spend / tot0, 0)} of category`]))}</label>
     <label>Move it to<br>${sel('to', B.id, L.filter(x => x.id !== A.id).map(x => [x.id, supLab(x)]))}</label>
     <label>Share of its volume to move: <b id="sv-pct">${sim.pct}%</b><br><input type="range" min="0" max="100" step="5" value="${sim.pct}" data-sim="pct" data-simr="pct" style="width:100%"></label>
     <label>One-time switching cost (assumption): <b id="sv-cost">${sim.cost}%</b><br><input type="range" min="0" max="15" step="1" value="${sim.cost}" data-sim="cost" data-simr="cost" style="width:100%"></label>
     <label>Receiving supplier can grow its volume by up to (assumption): <b id="sv-cap">${sim.cap}%</b><br><input type="range" min="10" max="200" step="10" value="${sim.cap}" data-sim="cap" data-simr="cap" style="width:100%"></label>
    </div>
    <p class="note" style="margin-top:12px"><b>${esc(c.name)}</b> · ${esc(c.quadrant)} quadrant · ${money(tot0)} a year. ${esc(guide)}</p>`)}
   ${panel('c7', 'Before and after', `${money(vol * A.price)} of volume moves from ${esc(A.name)} to ${esc(B.name)}`, '', `
    ${ok ? '' : `<p class="note" style="color:var(--r)"><b>Not allowed by our rules:</b> ${esc(B.name)} is ${esc(simWhy(B))}, so it cannot receive new business (only classification A or B, no knockout, not Red). The numbers below show what it would do, but this move would not be approved.</p>`}
    ${capped ? `<p class="note"><b>Capacity limit applied:</b> ${esc(B.name)} can only take ${num(vol, 0)} ${esc(A.priceUnit.replace('USD per ', ''))} more (${sim.cap}% growth), so less than the ${sim.pct}% asked is moved.</p>` : ''}
    <div class="scroll"><table><thead><tr><th>Measure (this category)</th><th class="n">Before</th><th class="n">After</th><th class="n">Change</th></tr></thead><tbody>
    ${row('Annual spend', m0.t, m1.t, v => money(v), false, 'Moved volume is bought at the receiving supplier’s own current price. Prices are simulated.')}
    ${row('Weighted Supplier Performance Index', m0.pi, m1.pi, v => num(v, 1), true, 'Each supplier’s index weighted by its share of the category spend.')}
    ${row('Weighted risk index (higher = safer)', m0.risk, m1.risk, v => num(v, 1), true)}
    ${row('Spend with classification A or B', m0.ab, m1.ab, v => pct(v, 0), true)}
    ${row('Biggest supplier’s share', m0.top, m1.top, v => pct(v, 0), false, 'Dependence on one supplier.')}
    ${row('Concentration (HHI, 0–10,000)', m0.hhi, m1.hhi, v => num(v, 0), false, 'Herfindahl index: sum of squared shares. Lower = more spread out.')}
    ${row('Country risk (spend-weighted, 1–5)', m0.cr, m1.cr, v => num(v, 2), false)}
    ${row('Suppliers receiving volume', m0.n, m1.n, v => num(v, 0), true)}
    </tbody></table></div>
    <p class="note" style="margin-top:10px"><b>One-time switching cost:</b> ${money(oneOff)} (${sim.cost}% of the moved spend, a team assumption: qualification, tooling and trials). <b>Annual effect:</b> ${dSpend >= 0 ? '+' : '−'}${money(Math.abs(dSpend))} a year; first-year total ${money(dSpend + oneOff)}.</p>`)}
   ${panel('c5', 'Soft factors for the two suppliers', 'Proxy ratings only · not scored', ic('Soft factors are judgements; we hold none, so six questions are approximated from our own scorecard scores and the rest stay Pending Assessment. They support the decision but are not added to any number above.'), `
    <div class="scroll"><table><thead><tr><th>Question</th><th>${esc(A.name)}</th><th>${esc(B.name)}</th></tr></thead><tbody>${pr.map(softRow).join('')}<tr><td colspan="3"><span class="mini">The other 7 questions (negotiation, relationship, market position, portfolio fit, technology experience, change management, transparency) are ${pend()} for both.</span></td></tr></tbody></table></div>
    <p class="note" style="margin-top:10px">${esc(B.name)}: ${tp(B.tier)} · ZF key ${esc(B.zfClass)} · risk ${rp(B.riskLevel)} · contract ends in ${B.contractDays} days.</p>`)}
   ${panel('c12', 'Suppliers in this category', 'Share of spend before (grey) and after (blue)', '', `<div class="scroll"><table><thead><tr><th>Supplier</th><th>Classification</th><th class="n">Performance Index</th><th class="n">Risk index</th><th>Country</th><th class="n">Before</th><th class="n">After</th><th></th></tr></thead><tbody>${L.map(bars).join('')}</tbody></table></div>`)}
   ${panel('c12', 'How the simulation works', '', '', `<ul style="margin:0;padding-left:18px;line-height:1.7"><li><b>What moves:</b> a share of one supplier’s annual volume goes to another supplier in the same category. The receiving supplier sells it at its own current unit price, so the saving or extra cost is the price difference times the volume.</li><li><b>Rules we apply (same as Eligibility &amp; Triggers):</b> only classification A or B suppliers without a knockout and not in the Red risk band can receive new business.</li><li><b>Assumptions you can change:</b> the one-time switching cost and how much the receiving supplier can grow. Both are team assumptions, not ZF data.</li><li><b>What it does not do:</b> it does not pick a winner and it does not change any score. Prices, volumes and performance are simulated; soft factors are proxies. Use it to compare options and discuss them, not as a purchasing decision.</li></ul>`)}
  </div>`;
}

/* ---------- tooltip ---------- */
const tip = $('#tip');
document.addEventListener('mouseover', e => { const t = e.target.closest('[data-tip]'); if (!t || !t.dataset.tip) { tip.style.opacity = 0; return; } tip.innerHTML = t.dataset.tip; tip.style.opacity = 1; });
document.addEventListener('mousemove', e => { if (tip.style.opacity !== '1') return; const r = tip.getBoundingClientRect(); let x = e.clientX + 14, y = e.clientY + 14; if (x + r.width > innerWidth - 8) x = e.clientX - r.width - 14; if (y + r.height > innerHeight - 8) y = e.clientY - r.height - 14; tip.style.left = Math.max(8, x) + 'px'; tip.style.top = Math.max(8, y) + 'px'; });
document.addEventListener('scroll', () => tip.style.opacity = 0, true);
document.addEventListener('toggle', e => { if (e.target.id) ST.open[e.target.id] = e.target.open; }, true);
}
