// Sales Dashboard v7
// ---- Snapshot bootstrap (runs before anything else) ----------
// If this page was loaded as a snapshot, it carries a <script id="__snapshotData">.
const SNAPSHOT_DATA = (() => {
  const el = document.getElementById('__snapshotData');
  if (!el) return null;
  try { return JSON.parse(el.textContent); } catch (e) { return null; }
})();
const IS_SNAPSHOT = !!SNAPSHOT_DATA;

// ---- Constants matching the Python script -------------------
const WORKING_GRADES = ['A','B','Z','C','W','NB','N','AS','CP','WP'];
const DAMAGED_GRADES = ['Cx','D','Dx','F'];
// Category code lookup (from the Last Selling Price tool) — derived from SKU's first segment
const CATEGORY_LOOKUP = { AC:'Accessories', EP:'Environment Products', CP:'Computers', LP:'Laptops', PH:'Smartphones', WB:'Wearables', TB:'Tablets' };
// Excluded company-name patterns. A row is dropped if its CompanyName contains any
// of these substrings (case-insensitive). Editable from the filter panel.
let EXCLUDED_PATTERNS = ['dummy phone store', 'alchemy staff account', 'Alchemy Telco Solutions'];
const REQUIRED_COLUMNS = [
  'ID','CreatedAt','CompanyName','OrderByName','OrderCreatedByUserType',
  'SKU','Quantity','Total','FloorTotal','Currency','Location',
  'PaymentDate','ShippedDate','OrderStatus','Country','SaleType'
];

// ---- Global state -------------------------------------------
let RAW = [];
let SKU_NAME_MAP = {};
let FILTERS = {
  // null = no filter (all selected). A Set = strict whitelist.
  // Default Condition to all 3 selected (matching v1 behavior so nothing is filtered out unexpectedly).
  mg: null,
  mgMode: 'modelgrade',   // default to "iPhone 12 64GB-W" in the Model tables; toggle to "By model" for plain names
  grade: null,
  condition: new Set(['Working','Damaged','Unknown']),
  status: null,
  country: null,
};
let PRICING_FILTERS = {
  tokens: [],
  categories: new Set(['All']),
  dateRange: 'all',
  priceLock: 'all',
};
let SELECTED_COMPANY = '';
let MODE = 'monthly';   // 'monthly' | 'pricing'
let RAW_PRE_EXCLUSION = [];   // cached copy of pre-exclusion RAW so the editor can re-filter live
let chartModels = null, chartRegion = null;

// ---- Library bootstrap --------------------------------------
window.addEventListener('load', () => {
  setTimeout(() => {
    const xlsxOk = typeof XLSX !== 'undefined';
    const chartOk = typeof Chart !== 'undefined';
    const jszipOk = typeof JSZip !== 'undefined';
    if (!xlsxOk || !chartOk || !jszipOk) {
      document.getElementById('lib-error').classList.add('show');
    }
  }, 1500);
});

// ---- File inputs (disabled in snapshot mode) ---------------
async function buildAll(opts) {
  // If opts has embedded data (snapshot mode), use it. Otherwise parse from buffers.
  if (opts && opts.embedded) {
    RAW = opts.rows;
    SKU_NAME_MAP = opts.skuNameMap;
    // Apply state
    if (opts.state) applyState(opts.state);
  } else {
    SKU_NAME_MAP = Object.assign(Object.create(null),opts.skuMap);
    RAW = opts.rows;
    enrichRows(RAW);
    document.getElementById('currMonth').value='';
    document.getElementById('prevMonth').value='';
    resetAllFilters(true);
    FILTERS.status = opts.status;
  }
  populateFilters();
  // Company selection: single dropdown, default to first company
  const companies = uniqueSorted(RAW.map(r=>r.CompanyName).filter(Boolean));
  if (!companies.includes(SELECTED_COMPANY)) SELECTED_COMPANY = companies.find(c=>companiesIndex().get(c).some(r=>!FILTERS.status||FILTERS.status.has(r.OrderStatus))) || companies[0] || '';
  populateCompanySelect();
  setDefaultMonths();
  renderAll();
  // Capture the post-build HTML for snapshot use
  capturePageHtml();
  document.getElementById('exportBtn').disabled = false;
  document.getElementById('exportAllBtn').disabled = false;
  document.getElementById('snapshotBtn').disabled = false;
  document.getElementById('exportPdfBtn').disabled = false;
  // Per-tab export buttons
  for (const id of ['exportAspAll','exportAspSplit','exportSalesModelAll','exportSalesModelSplit','exportRaw','exportCountry','exportModelGrade','exportExcelLayout']) {
    const el = document.getElementById(id);
    if (el) el.disabled = false;
  }
  document.getElementById('placeholder').style.display = 'none';
  document.getElementById('appBody').style.display = 'block';
  document.getElementById('filterPanel').style.display = 'block';
  if (!IS_SNAPSHOT) {
    document.getElementById('status').textContent =
      `${fmtNum(RAW.filter(r=>FILTERS.status.has(r.OrderStatus)).length)} rows at import · ${companies.length} companies before status filters`;
  }
  // Restore filter width/collapse from localStorage
  restoreFilterPrefs();
}

function applyState(state) {
  if (state.selectedCompany) SELECTED_COMPANY = state.selectedCompany;
  FILTERS.mgMode = state.mgMode || 'modelgrade';
  // Accept either null (no filter) or an array (whitelist). Old snapshots with [] mean "all".
  FILTERS.grade = state.grade == null ? null : new Set(state.grade);
  FILTERS.condition = state.condition == null ? null : new Set(state.condition);
  FILTERS.status = state.status == null ? null : new Set(state.status);
  FILTERS.country = state.country == null ? null : new Set(state.country);
  FILTERS.mg = state.mg == null ? null : new Set(state.mg);
  if (state.currMonth) document.getElementById('currMonth').value = state.currMonth;
  if (state.prevMonth) document.getElementById('prevMonth').value = state.prevMonth;
  document.getElementById('useRange').checked = !!state.useRange;
  if (state.rangeStart) document.getElementById('rangeStart').value = state.rangeStart;
  if (state.rangeEnd) document.getElementById('rangeEnd').value = state.rangeEnd;
}

function snapshotState() {
  return {
    selectedCompany: SELECTED_COMPANY,
    mgMode: FILTERS.mgMode,
    // null means "no filter"; we persist it as null rather than [] to preserve intent.
    grade: FILTERS.grade == null ? null : [...FILTERS.grade],
    condition: FILTERS.condition == null ? null : [...FILTERS.condition],
    status: FILTERS.status == null ? null : [...FILTERS.status],
    country: FILTERS.country == null ? null : [...FILTERS.country],
    mg: FILTERS.mg == null ? null : [...FILTERS.mg],
    currMonth: document.getElementById('currMonth').value,
    prevMonth: document.getElementById('prevMonth').value,
    useRange: document.getElementById('useRange').checked,
    rangeStart: document.getElementById('rangeStart').value,
    rangeEnd: document.getElementById('rangeEnd').value,
  };
}

function lookupModelName(base) {
  const v = SKU_NAME_MAP[base];
  if (!v) return base;
  if (typeof v === 'string') return v;
  return v.model || base;
}
function lookupCapacity(base) {
  const v = SKU_NAME_MAP[base];
  if (!v || typeof v === 'string') return '';
  return v.capacity || '';
}

function splitSkuGrade(sku) {
  sku = (sku==null?'':String(sku)).trim();
  if (!sku || !sku.includes('-')) return [sku, ''];
  const idx = sku.lastIndexOf('-');
  return [sku.slice(0,idx).trim(), sku.slice(idx+1).trim()];
}
function gradeCondition(grade) {
  if (WORKING_GRADES.includes(grade)) return 'Working';
  if (DAMAGED_GRADES.includes(grade)) return 'Damaged';
  return 'Unknown';
}

function enrichRows(rows) {
  // Enrich ALL rows first (so derived fields exist), then filter out excluded companies.
  const excluded = (EXCLUDED_PATTERNS || []).map(p => String(p).toLowerCase()).filter(Boolean);

  for (const r of rows) {
    const cn = String(r.CompanyName ?? '').trim();

    const [base, grade] = splitSkuGrade(r.SKU);
    r.BaseSKU = base;
    r.Grade = grade;
    const modelOnly = lookupModelName(base);
    const capacity = lookupCapacity(base);
    r.ModelName = modelOnly;                                  // e.g. "iPhone12"
    // Guard: if the mapping gave the full name as model, don't append capacity twice.
    r.ModelDisplay = (capacity && !modelOnly.endsWith(capacity))
      ? `${modelOnly} ${capacity}` : modelOnly;  // e.g. "iPhone12 64GB" / "iPhone X 64GB"
    r.ModelGrade = grade ? `${r.ModelDisplay}-${grade}` : r.ModelDisplay;  // e.g. "iPhone12 64GB-W"
    r.Condition = gradeCondition(grade);
    r.Quantity = num(r.Quantity);
    r.Total = num(r.Total);
    const firstSeg = (r.SKU || '').split('-')[0] || '';
    r.Category = CATEGORY_LOOKUP[firstSeg] || 'Other';
    const curr = String(r.Currency || 'USD').trim().toUpperCase();
    const rate = rateFor(r);
    r.rate = rate;
    r.USD_Total = r.Total * rate;
    r.perUnit = r.Quantity > 0 ? r.Total / r.Quantity : 0;
    r.perUnitUsd = r.perUnit * rate;
    const d = r.CreatedAt;
    r._date = d instanceof Date ? d : (d ? new Date(d) : null);
    r.CompanyName = cn;
    r.Country = String(r.Country ?? '').trim();
    r.OrderStatus = String(r.OrderStatus ?? '').trim();
  }

  // Cache the fully-enriched pre-exclusion rows so the editor can re-filter live.
  RAW_PRE_EXCLUSION = rows.slice();

  // Filter out excluded companies in place.
  if (excluded.length) {
    const kept = rows.filter(r => !excluded.some(p => r.CompanyName.toLowerCase().includes(p)));
    rows.length = 0;
    for (const r of kept) rows.push(r);
  }
}
function num(v){ const n = parseFloat(v); return isNaN(n) ? 0 : n; }

// ---- Searchable company picker (combobox) -------------------
let indexedRows, byCompany;
function companiesIndex(){
  if(indexedRows !== RAW){
    byCompany = groupBy(RAW,r=>r.CompanyName);
    indexedRows = RAW;
  }
  return byCompany;
}
function allCompanies() { return uniqueSorted([...companiesIndex().keys()].filter(Boolean)); }
function populateCompanySelect() {
  const inp = document.getElementById('comboInput');
  inp.disabled = false;
  if (SELECTED_COMPANY) inp.value = SELECTED_COMPANY;
  if (typeof window.renderComboList === 'function') window.renderComboList('');
}

function setupCompanyCombo() {
  const inp = document.getElementById('comboInput');
  const list = document.getElementById('comboList');
  let activeIdx = -1;

  function currentMatches() {
    const q = inp.value.trim().toLowerCase();
    return allCompanies().filter(c => !q || c.toLowerCase().includes(q));
  }
  window.renderComboList = function (q) {
    const matches = allCompanies().filter(c => !q || c.toLowerCase().includes(q.toLowerCase()));
    activeIdx = matches.length ? 0 : -1;
    if (!matches.length) {
      list.innerHTML = `<div class="opt disabled">${inp.value.trim() ? 'No matches' : 'No companies loaded'}</div>`;
    } else {
      list.innerHTML = matches.map((c,i) => `<div class="opt${i===0?' active':''}" data-co="${escapeHtml(c)}">${escapeHtml(c)}</div>`).join('');
    }
    list.classList.add('show');
  };
  function hideList() { list.classList.remove('show'); activeIdx = -1; }
  function setActive(idx) {
    const opts = [...list.querySelectorAll('.opt:not(.disabled)')];
    if (!opts.length) return;
    opts.forEach(o => o.classList.remove('active'));
    const wrap = idx < 0 ? idx + opts.length : idx % opts.length;
    opts[wrap].classList.add('active');
    activeIdx = wrap;
    opts[wrap].scrollIntoView({block:'nearest'});
  }
  function pick(c) {
    if (!c) return;
    SELECTED_COMPANY = c;
    inp.value = c;
    hideList();
    renderAll();
  }
  inp.addEventListener('focus', () => renderComboList(inp.value));
  inp.addEventListener('input', () => renderComboList(inp.value));
  inp.addEventListener('keydown', e => {
    const matches = currentMatches();
    if (e.key === 'ArrowDown') { e.preventDefault(); setActive(activeIdx + 1); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); setActive(activeIdx - 1); }
    else if (e.key === 'Enter') {
      e.preventDefault();
      const opt = list.querySelector('.opt.active');
      if (opt) pick(opt.dataset.co);
      else if (matches.length) pick(matches[0]);
    }
    else if (e.key === 'Escape') { hideList(); inp.blur(); }
  });
  list.addEventListener('mousedown', e => {
    const opt = e.target.closest('.opt');
    if (opt && !opt.classList.contains('disabled')) pick(opt.dataset.co);
  });
  document.addEventListener('click', e => {
    if (!document.getElementById('companyCombo').contains(e.target)) hideList();
  });
}
setupCompanyCombo();

// "All" button next to the company picker — clears SELECTED_COMPANY so all companies show.
document.getElementById('companyAllBtn')?.addEventListener('click', () => {
  SELECTED_COMPANY = '';
  const inp = document.getElementById('comboInput');
  if (inp) inp.value = '';
  renderAll();
});

function escapeHtml(s){ return String(s).replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch])); }

function populateFilters() {
  renderChecklist('grade', uniqueSorted(RAW.map(r=>r.Grade).filter(Boolean)));
  if (FILTERS.status == null) FILTERS.status = defaultStatusSet();
  renderChecklist('status', uniqueSorted(RAW.map(r=>r.OrderStatus).filter(Boolean)));
  renderChecklist('country', uniqueSorted(RAW.map(r=>r.Country).filter(Boolean)));
  renderChecklist('condition', ['Working','Damaged','Unknown']);
  refreshModelGradeChecklist();
}
function uniqueSorted(arr){ return [...new Set(arr)].sort((a,b)=>a.localeCompare(b)); }

// Order statuses unticked by default (also restored by "Reset filters").
const STATUS_DEFAULT_EXCLUDED = ['Order Submitted', 'Cancelled'];
// Applied in populateFilters() whenever no explicit status filter is set, so a
// fresh load and a reset both start with these unticked; user changes stick
// until the next load/reset (populateFilters is not called on checkbox clicks).
function defaultStatusSet() {
  const excludedU = STATUS_DEFAULT_EXCLUDED.map(s => s.toLowerCase());
  const all = uniqueSorted(RAW.map(r => r.OrderStatus).filter(Boolean))
    .filter(s => !excludedU.includes(s.toLowerCase()));
  return all.length ? new Set(all) : null;
}

function renderChecklist(name, values) {
  const el = document.getElementById('cl-'+name);
  el.innerHTML = '';
  const selected = FILTERS[name];
  for (const v of values) {
    const lab = document.createElement('label');
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = selected == null || selected.has(v);
    cb.dataset.field = name;
    cb.dataset.value = v;
    cb.addEventListener('change', onFilterChange);
    lab.appendChild(cb);
    lab.appendChild(document.createTextNode(' ' + (v===''?'(blank)':v)));
    el.appendChild(lab);
  }
}

function refreshModelGradeChecklist() {
  const field = FILTERS.mgMode === 'model' ? 'ModelDisplay' : 'ModelGrade';
  const values = uniqueSorted(RAW.map(r => r[field]).filter(v => v && v!==''));
  renderChecklist('mg', values);
}

function onFilterChange(e) {
  const field = e.target.dataset.field;
  if (!field) return;
  rebuildSetFromDom(field);
  renderAll();
}

// Rebuild FILTERS[field] from ALL checkboxes (visible AND search-hidden).
// This is the source of truth — not the Set. The Set is just a cache.
function rebuildSetFromDom(field) {
  const el = document.getElementById('cl-'+field);
  if (!el) return;
  const checkboxes = [...el.querySelectorAll('input[type=checkbox]')];
  const checked = checkboxes.filter(cb => cb.checked).map(cb => cb.dataset.value);
  // If every checkbox is checked → treat as "no filter" (null).
  // Otherwise store the explicit checked set.
  if (checked.length === checkboxes.length) {
    FILTERS[field] = null;
  } else {
    FILTERS[field] = new Set(checked);
  }
}

// search boxes
document.querySelectorAll('.search').forEach(inp => {
  inp.addEventListener('input', e => {
    const target = e.target.dataset.target;
    const q = e.target.value.toLowerCase();
    const el = document.getElementById('cl-'+target);
    el.querySelectorAll('label').forEach(lab => {
      lab.style.display = lab.textContent.toLowerCase().includes(q) ? '' : 'none';
    });
  });
});
// all/none helpers (used by the buttons and by tests)
function selectAll(field) {
  document.querySelectorAll(`#cl-${field} input[type=checkbox]`).forEach(cb => cb.checked = true);
  FILTERS[field] = null;  // null = no filter (all selected)
  renderAll();
}
function selectNone(field) {
  document.querySelectorAll(`#cl-${field} input[type=checkbox]`).forEach(cb => cb.checked = false);
  FILTERS[field] = new Set();  // empty Set = explicit whitelist of zero items
  renderAll();
}
// all/none buttons
document.querySelectorAll('[data-checkall]').forEach(a => {
  a.addEventListener('click', () => selectAll(a.dataset.checkall));
});
document.querySelectorAll('[data-checknone]').forEach(a => {
  a.addEventListener('click', () => selectNone(a.dataset.checknone));
});

// Reset all filters to "no filter" (all selected). Does NOT clear pricing-mode fields,
// the company picker, the period pickers, or the excluded-company patterns — those
// are config, not session filters.
function resetAllFilters(skipRender) {
  // Monthly filter sets: null = no filter
  FILTERS.mg = null;
  FILTERS.grade = null;
  FILTERS.status = null;
  FILTERS.country = null;
  // Condition is special: default to all 3 conditions selected (preserves v1 behavior).
  FILTERS.condition = new Set(['Working','Damaged','Unknown']);
  // Pricing filter sets
  PRICING_FILTERS.tokens = [];
  PRICING_FILTERS.categories = new Set(['All']);
  PRICING_FILTERS.dateRange = 'all';
  PRICING_FILTERS.priceLock = 'all';
  // Clear search inputs in the filter panel
  document.querySelectorAll('.filters input.search').forEach(inp => inp.value = '');
  // Restore chip-group active states for pricing filters
  document.querySelectorAll('#dateChips .chip').forEach(c => c.classList.toggle('active', c.dataset.d === 'all'));
  document.querySelectorAll('#priceChips .chip').forEach(c => c.classList.toggle('active', c.dataset.pl === 'all'));
  document.querySelectorAll('#categoryChips .chip').forEach(c => {
    if (c.dataset.cat === 'All') c.classList.add('active'); else c.classList.remove('active');
  });
  if(skipRender===true){renderModelTokens();return;}
  // Re-render all checklists so checkboxes + search visibility reset
  populateFilters();
  if (typeof renderModelTokens === 'function') renderModelTokens();
  renderAll();
}
document.getElementById('resetFilters')?.addEventListener('click', resetAllFilters);
// model/modelgrade toggle
document.querySelectorAll('[data-mgmode]').forEach(b => {
  b.addEventListener('click', () => {
    document.querySelectorAll('[data-mgmode]').forEach(x => {
      x.classList.remove('active');
      x.style.background = '#fff';
      x.style.borderColor = 'var(--border)';
      x.style.color = 'var(--text)';
    });
    b.classList.add('active');
    b.style.background = 'var(--accent-soft)';
    b.style.borderColor = 'var(--accent)';
    b.style.color = 'var(--accent)';
    FILTERS.mgMode = b.dataset.mgmode;
    FILTERS.mg = null;  // switching model↔model-grade resets the model filter
    refreshModelGradeChecklist();
    renderAll();
  });
});
// period + range inputs (company selection is handled by the chip input)
['currMonth','prevMonth','useRange','rangeStart','rangeEnd'].forEach(id => {
  document.getElementById(id).addEventListener('change', renderAll);
});

function setDefaultMonths() {
  if (document.getElementById('currMonth').value) return;
  let latest;
  for(const r of RAW) if(r._date && (!latest || r._date > latest)) latest=r._date;
  if(!latest) return;
  const curr = new Date(latest.getFullYear(), latest.getMonth(), 1);
  const prev = new Date(curr); prev.setMonth(prev.getMonth()-1);
  document.getElementById('currMonth').value = fmtMonth(curr);
  document.getElementById('prevMonth').value = fmtMonth(prev);
}
function fmtMonth(d){ return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`; }

// ---- Filtering core -----------------------------------------
// opts.ignoreCompany: when true, skip the SELECTED_COMPANY narrowing (used by ASP "all companies" scope).
function activeRows(opts) {
  const ignoreCompany = !!(opts && opts.ignoreCompany);
  // Date range (pricing-mode): anchored to latest data date, not wall clock
  let minDate = null;
  if (PRICING_FILTERS.dateRange !== 'all') {
    const days = parseInt(PRICING_FILTERS.dateRange, 10);
    const latest = RAW.map(r=>r._date).reduce((a,b)=> (a && a>b) ? a : b, null);
    if (latest) {
      minDate = new Date(latest); minDate.setHours(0,0,0,0);
      minDate.setDate(minDate.getDate() - (days - 1));
    }
  }

  const source = !ignoreCompany && SELECTED_COMPANY ? companiesIndex().get(SELECTED_COMPANY)||[] : RAW;
  return source.filter(r => {
    if (FILTERS.grade != null && !FILTERS.grade.has(r.Grade)) return false;
    if (FILTERS.status != null && !FILTERS.status.has(r.OrderStatus)) return false;
    if (FILTERS.country != null && !FILTERS.country.has(r.Country)) return false;
    if (FILTERS.condition != null && !FILTERS.condition.has(r.Condition)) return false;
    if (FILTERS.mg != null) {
      const key = FILTERS.mgMode === 'model' ? r.ModelDisplay : r.ModelGrade;
      if (!FILTERS.mg.has(key)) return false;
    }
    if (!ignoreCompany && SELECTED_COMPANY && r.CompanyName !== SELECTED_COMPANY) return false;
    // Pricing-mode filters
    if (!PRICING_FILTERS.categories.has('All')) {
      if (!PRICING_FILTERS.categories.has(r.Category)) return false;
    }
    if (minDate && r._date && r._date < minDate) return false;
    if (PRICING_FILTERS.priceLock === 'exclude' && r.SaleType === 'Pre-Order') return false;
    if (PRICING_FILTERS.priceLock === 'only' && r.SaleType !== 'Pre-Order') return false;
    if (PRICING_FILTERS.tokens.length > 0) {
      const nm = (r.ModelName || '').toLowerCase();
      if (!PRICING_FILTERS.tokens.some(t => nm.includes(t.toLowerCase()))) return false;
    }
    return true;
  });
}

function monthBounds(yearMonth) {
  const [y,m] = yearMonth.split('-').map(Number);
  const start = new Date(y, m-1, 1);
  const end = new Date(y, m, 0, 23, 59, 59);
  return [start, end];
}

function splitByPeriod(rows) {
  const useRange = document.getElementById('useRange').checked;
  if (useRange) {
    const s = document.getElementById('rangeStart').value;
    const e = document.getElementById('rangeEnd').value;
    if (!s || !e) return {curr:[], prev:[], currLabel:'(no range)', prevLabel:''};
    const sd = new Date(s+'T00:00:00'), ed = new Date(e+'T23:59:59');
    const span = ed - sd;
    const psd = new Date(sd.getTime() - span - 86400000);
    const ped = new Date(sd.getTime() - 86400000);
    const curr = rows.filter(r => r._date && r._date>=sd && r._date<=ed);
    const prev = rows.filter(r => r._date && r._date>=psd && r._date<=ped);
    return {curr, prev, currLabel:`${s} → ${e}`, prevLabel:'prior window'};
  }
  const cm = document.getElementById('currMonth').value;
  const pm = document.getElementById('prevMonth').value;
  const [cs,ce] = cm ? monthBounds(cm) : [null,null];
  const [ps,pe] = pm ? monthBounds(pm) : [null,null];
  const curr = cs ? rows.filter(r => r._date && r._date>=cs && r._date<=ce) : [];
  const prev = ps ? rows.filter(r => r._date && r._date>=ps && r._date<=pe) : [];
  return {curr, prev, currLabel: cm||'(none)', prevLabel: pm||'(none)'};
}

// ---- Aggregations -------------------------------------------
function sumQty(rows){ return rows.reduce((s,r)=>s+r.Quantity,0); }
function sumUSD(rows){ return rows.reduce((s,r)=>s+r.USD_Total,0); }
function qtyByCond(rows, cond){ return rows.filter(r=>r.Condition===cond).reduce((s,r)=>s+r.Quantity,0); }

function groupBy(rows, keyFn) {
  const m = new Map();
  for (const r of rows) {
    const k = keyFn(r);
    if (!m.has(k)) m.set(k, []);
    m.get(k).push(r);
  }
  return m;
}

function momPct(delta, prev){ return prev ? (delta/prev*100) : null; }
function fmtPct(p){ return p==null ? 'N/A' : `${p>=0?'+':''}${p.toFixed(1)}%`; }
const usdFormat=new Intl.NumberFormat(undefined,{minimumFractionDigits:2,maximumFractionDigits:2});
function fmtUSD(v){return '$'+usdFormat.format(v)}
function fmtNum(v){ return v.toLocaleString(); }
function safeFilename(s){ return String(s).replace(/[^A-Za-z0-9\-_ ]/g,'_'); }

// ---- Render -------------------------------------------------
function renderAll() {
  if (RAW.length === 0) return;
  const rows = activeRows();
  const {curr, prev, currLabel, prevLabel} = splitByPeriod(rows);
  // update breadcrumb with the selected company
  const label = SELECTED_COMPANY || 'All companies';
  document.getElementById('breadcrumb').innerHTML =
    `<b>${escapeHtml(label)}</b> · ${currLabel} vs ${prevLabel}`;
  const tab=document.querySelector('.tabs button.active')?.dataset.tab;
  if (tab==='dashboard') {
    renderKPIs(curr, prev);
    renderCharts(curr, prev);
    renderCountryTable(curr, prev);
    renderModelGradeTable(curr, prev, currLabel, prevLabel);
  } else if(tab==='excel') renderExcelLayout(curr,prev,currLabel,prevLabel);
  else if(tab==='asp') renderASP(rows);
  else if(tab==='salesmodel') renderSalesByModel(rows);
  else if(tab==='raw') renderRaw(rows);
}

function renderASP(scoped) {
  const host = document.getElementById('aspContent');
  const scopeLabel = document.getElementById('aspScope');
  // ASP follows the global company picker directly: empty picker → all companies,
  // a company selected → narrow to that company. No tab-local override.

  if (scopeLabel) scopeLabel.textContent = SELECTED_COMPANY || 'all companies';
  if (!scoped.length) { host.innerHTML = '<div style="color:var(--muted)">No results for the selected filters.</div>'; return; }
  // Group by country × model grade, keep the most recent sale per group
  const groups = {};
  for (const r of scoped) {
    const c = r.Country || 'Unknown', mg = r.ModelGrade;
    if (!groups[c]) groups[c] = {};
    const existing = groups[c][mg];
    if (!existing || r._date > existing._date) groups[c][mg] = r;
  }
  let html = '';
  for (const c of Object.keys(groups).sort()) {
    html += `<div class="asp-country"><h3>${escapeHtml(c)}</h3>`;
    html += '<div class="table-wrap"><table><thead><tr><th>Model Grade</th><th class="num">Last ASP (USD)</th><th>Company</th><th>Date</th></tr></thead><tbody>';
    const entries = Object.values(groups[c]).sort((a,b) => a.ModelGrade.localeCompare(b.ModelGrade));
    for (const e of entries) {
      html += `<tr><td>${escapeHtml(e.ModelGrade)}</td><td class="num">${fmtUSD(e.perUnitUsd)}</td><td>${escapeHtml(e.CompanyName)}</td><td>${e._date.toISOString().split('T')[0]}</td></tr>`;
    }
    html += '</tbody></table></div></div>';
  }
  host.innerHTML = html;
}

function renderSalesByModel(rows) {
  const host = document.getElementById('salesModelContent');
  if (!rows.length) { host.innerHTML = '<div style="color:var(--muted)">No results for the selected filters.</div>'; return; }
  const byCountry = {};
  for (const r of rows) {
    const c = r.Country || 'Unknown';
    if (!byCountry[c]) byCountry[c] = {};
    if (!byCountry[c][r.ModelGrade]) byCountry[c][r.ModelGrade] = [];
    byCountry[c][r.ModelGrade].push(r);
  }
  const countries = Object.keys(byCountry).sort();
  let tabs = '<div class="country-tabs" style="display:flex;gap:6px;margin-bottom:10px;flex-wrap:wrap">';
  countries.forEach((c, i) => { tabs += `<button class="country-tab-btn btn-mini${i===0?' active':''}" data-cc="${escapeHtml(c)}">${escapeHtml(c)}</button>`; });
  tabs += '</div>';
  host.innerHTML=tabs+'<div class="pages"></div><div class="results"></div>';
  function showCountry(c){
    const itemsByGrade=byCountry[c];
    const ordered=Object.keys(itemsByGrade).sort().flatMap(g=>itemsByGrade[g].sort((a,b)=>b._date-a._date));
    paginate(host.querySelector('.pages'),ordered,portion=>{
    let tables='', i=0;
    tables += `<div class="country-table-area" data-cc="${escapeHtml(c)}" style="${i===0?'':'display:none'}">`;
    tables += '<div class="table-wrap"><table><thead><tr><th>Model Grade</th><th class="num">ASP (USD)</th><th class="num">Qty</th><th>Company</th><th>Date</th></tr></thead><tbody>';
    for(const [g,items] of groupBy(portion,r=>r.ModelGrade)){
      tables += `<tr class="asp-grade" style="background:#f3f4f6;font-weight:600"><td colspan="5">${escapeHtml(g)}</td></tr>`;
      for (const it of items) {
        tables += `<tr><td class="indent" style="padding-left:24px">${escapeHtml(it.SKU)}</td><td class="num">${fmtUSD(it.perUnitUsd)}</td><td class="num">${fmtNum(it.Quantity)}</td><td>${escapeHtml(it.CompanyName)}</td><td>${it._date.toISOString().split('T')[0]}</td></tr>`;
      }
    }
    tables += '</tbody></table></div></div>';
    host.querySelector('.results').innerHTML=tables;
    });
  }
  showCountry(countries[0]);
  host.querySelectorAll('.country-tab-btn').forEach(b => b.addEventListener('click', () => {
    const cc = b.dataset.cc;
    host.querySelectorAll('.country-tab-btn').forEach(x => x.classList.remove('active'));
    b.classList.add('active');
    showCountry(cc);
  }));
}

function paginate(nav,rows,paint){
  const size=250, count=Math.ceil(rows.length/size);
  function show(page){
    const start=page*size;
    nav.innerHTML=count<=1?'':'<button class="btn-mini">Previous</button> '+(start+1)+'–'+Math.min(rows.length,start+size)+' of '+rows.length+' <button class="btn-mini">Next</button>';
    if(count>1){
      const [a,b]=nav.querySelectorAll('button');
      a.disabled=!page; b.disabled=page===count-1;
      a.onclick=()=>show(page-1); b.onclick=()=>show(page+1);
    }
    paint(rows.slice(start,start+size));
  }
  show(0);
}
function renderRaw(rows){
  const wrap=document.getElementById('tblRaw').parentElement;
  let nav=document.getElementById('rawPages');
  if(!nav){nav=document.createElement('div');nav.id='rawPages';wrap.before(nav);}
  paginate(nav,rows,part=>{paintRaw(part);wrap.scrollTop=0;});
}
function paintRaw(rows) {
  const tbl = document.getElementById('tblRaw');
  if (!tbl) return;
  if (!rows.length) { tbl.innerHTML = '<tbody><tr><td style="color:var(--muted)">No data.</td></tr></tbody>'; return; }
  const cols = ['ID','CreatedAt','CompanyName','Country','SKU','ModelGrade','Category','Condition','OrderStatus','SaleType','Currency','Quantity','Total','perUnitUsd','USD_Total'];
  let h = '<thead><tr>' + cols.map(c => `<th>${c}</th>`).join('') + '</tr></thead><tbody>';
  for (const r of rows) {
    h += '<tr>' + cols.map(c => {
      let v = r[c];
      if (v instanceof Date) v = v.toISOString().split('T')[0];
      else if (typeof v === 'number') v = ['perUnitUsd','USD_Total','perUnit','rate'].includes(c) ? v.toFixed(2) : v;
      const isNum = ['Quantity','Total','perUnitUsd','USD_Total','perUnit','rate'].includes(c);
      return `<td class="${isNum?'num':''}">${escapeHtml(String(v ?? ''))}</td>`;
    }).join('') + '</tr>';
  }
  h += '</tbody>';
  tbl.innerHTML = h;
}

function renderKPIs(curr, prev) {
  const cq = sumQty(curr), cu = sumUSD(curr);
  const pq = sumQty(prev), pu = sumUSD(prev);
  const wq = qtyByCond(curr,'Working'), dq = qtyByCond(curr,'Damaged');
  const kpis = [
    {label:'Total Qty', value: fmtNum(cq), delta: cq-pq, prev: pq},
    {label:'Working Qty', value: fmtNum(wq), delta: wq-qtyByCond(prev,'Working'), prev: qtyByCond(prev,'Working')},
    {label:'Damaged Qty', value: fmtNum(dq), delta: dq-qtyByCond(prev,'Damaged'), prev: qtyByCond(prev,'Damaged')},
    {label:'Total USD', value: fmtUSD(cu), delta: cu-pu, prev: pu, money:true},
  ];
  const grid = document.getElementById('kpiGrid');
  grid.innerHTML = kpis.map(k => {
    const pct = momPct(k.delta, k.prev);
    const cls = k.delta>0?'up':(k.delta<0?'down':'flat');
    const arrow = k.delta>0?'▲':(k.delta<0?'▼':'→');
    const deltaStr = `${arrow} ${k.money?fmtUSD(Math.abs(k.delta)):fmtNum(Math.abs(Math.round(k.delta)))} (${fmtPct(pct)})`;
    return `<div class="kpi"><div class="label">${k.label}</div><div class="value">${k.value}</div><div class="delta ${cls}">${deltaStr}</div></div>`;
  }).join('');
}

function renderCharts(curr, prev) {
  const topN = 10;
  // Top models
  const mField = FILTERS.mgMode === 'model' ? 'ModelDisplay' : 'ModelGrade';
  const modCurr = groupBy(curr, r=>r[mField]||'(blank)');
  const modPrev = groupBy(prev, r=>r[mField]||'(blank)');
  const modKeys = [...new Set([...modCurr.keys(), ...modPrev.keys()])]
    .sort((a,b)=> (sumUSD(modCurr.get(b)||[])) - (sumUSD(modCurr.get(a)||[])))
    .slice(0, topN);
  chartModels = drawBar('chartModels', chartModels, modKeys,
    modKeys.map(k=>sumUSD(modCurr.get(k)||[])),
    modKeys.map(k=>sumUSD(modPrev.get(k)||[])), 'USD', true);

  // Region (country) distribution by USD — pie chart
  const regG = groupBy(curr, r=>r.Country||'(blank)');
  const regEntries = [...regG.entries()].sort((a,b)=>sumUSD(b[1])-sumUSD(a[1]));
  const regLabels = regEntries.map(e=>e[0]);
  const regData = regEntries.map(e=>sumUSD(e[1]));
  const regColors = regLabels.map((_,i) => `hsl(${(i*47)%360} 65% 55%)`);
  const regEl = document.getElementById('chartRegion').getContext('2d');
  if (chartRegion) chartRegion.destroy();
  chartRegion = new Chart(regEl, {
    type: 'pie',
    data: { labels: regLabels, datasets: [{ data: regData, backgroundColor: regColors }] },
    options: { responsive:true, maintainAspectRatio:false, plugins:{ legend:{position:'right'} } }
  });
}

function drawBar(canvasId, existing, labels, currData, prevData, label, rotateLabels=false) {
  const ctx = document.getElementById(canvasId).getContext('2d');
  if (existing) existing.destroy();
  const ch = new Chart(ctx, {
    type: 'bar',
    data: {
      labels,
      datasets: [
        {label:'Current', data:currData, backgroundColor:'#2563eb'},
        {label:'Compare', data:prevData, backgroundColor:'#cbd5e1'},
      ]
    },
    options: {
      responsive:true, maintainAspectRatio:false,
      plugins:{ legend:{position:'bottom'} },
      scales:{
        x:{ ticks:{ autoSkip:false, maxRotation: rotateLabels?45:0, minRotation: rotateLabels?45:0 } },
        y:{ ticks:{ callback:v=>'$'+v.toLocaleString() } }
      }
    }
  });
  return ch;
}

function renderCountryTable(curr, prev) {
  const currG = groupBy(curr, r=>r.Country||'(blank)');
  const prevG = groupBy(prev, r=>r.Country||'(blank)');
  const keys = [...new Set([...currG.keys(), ...prevG.keys()])].sort();
  const totalUSD = sumUSD(curr);
  const rows = keys.map(k => {
    const c = currG.get(k)||[], p = prevG.get(k)||[];
    const cUSD = sumUSD(c), pUSD = sumUSD(p);
    const cQ = sumQty(c), pQ = sumQty(p);
    return {country:k, cQ, pQ, cUSD, pUSD, pct: totalUSD?cUSD/totalUSD*100:0,
      qd:cQ-pQ, ud:cUSD-pUSD, qp:momPct(cQ-pQ,pQ), up:momPct(cUSD-pUSD,pUSD)};
  });
  const tot = rows.reduce((a,r)=>({cQ:a.cQ+r.cQ,pQ:a.pQ+r.pQ,cUSD:a.cUSD+r.cUSD,pUSD:a.pUSD+r.pUSD}),{cQ:0,pQ:0,cUSD:0,pUSD:0});
  const cols = [
    {h:'Country', k:'country'},
    {h:'Qty (Curr)', k:'cQ', num:true, fmt:fmtNum},
    {h:'Qty (Prev)', k:'pQ', num:true, fmt:fmtNum},
    {h:'Qty Δ', k:'qd', num:true, fmt:fmtNum},
    {h:'Qty %', k:'qp', num:true, fmt:fmtPct},
    {h:'USD (Curr)', k:'cUSD', num:true, fmt:fmtUSD},
    {h:'USD (Prev)', k:'pUSD', num:true, fmt:fmtUSD},
    {h:'USD Δ', k:'ud', num:true, fmt:fmtUSD},
    {h:'USD %', k:'up', num:true, fmt:fmtPct},
    {h:'% of total', k:'pct', num:true, fmt:v=>v.toFixed(2)+'%'},
  ];
  let html = `<thead><tr>${cols.map(c=>`<th class="${c.num?'num':''}">${c.h}</th>`).join('')}</tr></thead><tbody>`;
  for (const r of rows) {
    html += `<tr>${cols.map(c=>`<td class="${c.num?'num':''}">${c.fmt?c.fmt(r[c.k]):escapeHtml(r[c.k])}</td>`).join('')}</tr>`;
  }
  html += `<tr class="total-row"><td>Total</td><td class="num">${fmtNum(tot.cQ)}</td><td class="num">${fmtNum(tot.pQ)}</td><td class="num">${fmtNum(tot.cQ-tot.pQ)}</td><td class="num">${fmtPct(momPct(tot.cQ-tot.pQ,tot.pQ))}</td><td class="num">${fmtUSD(tot.cUSD)}</td><td class="num">${fmtUSD(tot.pUSD)}</td><td class="num">${fmtUSD(tot.cUSD-tot.pUSD)}</td><td class="num">${fmtPct(momPct(tot.cUSD-tot.pUSD,tot.pUSD))}</td><td class="num"></td></tr>`;
  html += '</tbody>';
  document.getElementById('tblCountry').innerHTML = html;
  attachSort('tblCountry', cols, rows);
}

function renderModelGradeTable(curr, prev, currLabel, prevLabel) {
  const field = FILTERS.mgMode === 'model' ? 'ModelDisplay' : 'ModelGrade';
  const mgLabel = FILTERS.mgMode === 'model' ? 'Model' : 'Model Grade';
  // Update the section labels with the period names
  const elCur = document.getElementById('mgCurrentLabel');
  const elPrev = document.getElementById('mgPrevLabel');
  if (elCur) elCur.textContent = currLabel || 'current';
  if (elPrev) elPrev.textContent = prevLabel || 'previous';
  const tL = document.getElementById('mgLeftTitle'); if (tL) tL.textContent = `Current month — ${currLabel || ''}`;
  const tR = document.getElementById('mgRightTitle'); if (tR) tR.textContent = `Previous month — ${prevLabel || ''}`;

  function buildOne(rowsArr, prefix) {
    // Group by model, then split each model into one row per distinct unit price.
    const priceOf = r => Math.round(r.perUnitUsd * 100) / 100;   // cent-rounding for grouping
    const g = groupBy(rowsArr, r=>r[field]||'(blank)');
    const modelKeys = [...g.keys()].sort((a,b)=>sumQty(g.get(b))-sumQty(g.get(a)));
    const data = [];
    for (const k of modelKeys) {
      const rows = g.get(k);
      const byPrice = groupBy(rows, priceOf);
      const priceRows = [...byPrice.entries()].map(([p, rs]) => ({
        mg: k, price: p, qty: sumQty(rs), usd: sumUSD(rs),
      })).sort((a,b)=> b.qty - a.qty || a.price - b.price);
      data.push(...priceRows);
    }
    const tot = data.reduce((a,r)=>({qty:a.qty+r.qty,usd:a.usd+r.usd}),{qty:0,usd:0});
    const cols = [
      {h: mgLabel, k:'mg'},
      {h:'Unit Price (USD)', k:'price', num:true, fmt:fmtUSD},
      {h:'Quantity', k:'qty', num:true, fmt:fmtNum},
      {h:'Total (USD)', k:'usd', num:true, fmt:fmtUSD},
    ];
    let html = `<thead><tr>${cols.map(c=>`<th class="${c.num?'num':''}">${c.h}</th>`).join('')}</tr></thead><tbody>`;
    for (const r of data) html += `<tr>${cols.map(c=>`<td class="${c.num?'num':''}">${c.fmt?c.fmt(r[c.k]):escapeHtml(r[c.k])}</td>`).join('')}</tr>`;
    html += `<tr class="total-row"><td>Total</td><td></td><td class="num">${fmtNum(tot.qty)}</td><td class="num">${fmtUSD(tot.usd)}</td></tr>`;
    html += '</tbody>';
    document.getElementById(prefix).innerHTML = html;
    attachSort(prefix, cols, data);
  }
  buildOne(curr, 'tblModelGradeCurr');
  buildOne(prev, 'tblModelGradePrev');
}

function attachSort(tableId, cols, rows) {
  const table = document.getElementById(tableId);
  const ths = table.querySelectorAll('thead th');
  ths.forEach((th, i) => {
    th.onclick = () => {
      const col = cols[i];
      const dir = th.dataset.dir === 'asc' ? -1 : 1;
      th.dataset.dir = dir === 1 ? 'asc' : 'desc';
      rows.sort((a,b)=>{
        const av = a[col.k], bv = b[col.k];
        if (typeof av === 'number') return (av-bv)*dir;
        return String(av).localeCompare(String(bv))*dir;
      });
      const tbody = table.querySelector('tbody');
      const totalRow = tbody.querySelector('tr.total-row');
      [...tbody.querySelectorAll('tr:not(.total-row)')].forEach(r=>r.remove());
      const frag = document.createDocumentFragment();
      for (const r of rows) {
        const tr = document.createElement('tr');
        tr.innerHTML = cols.map(c=>`<td class="${c.num?'num':''}">${c.fmt?c.fmt(r[c.k]):escapeHtml(r[c.k])}</td>`).join('');
        frag.appendChild(tr);
      }
      tbody.insertBefore(frag, totalRow);
    };
  });
}

// ---- Excel Layout tab (matches Python script output) -------
function renderExcelLayout(curr, prev, currLabel, prevLabel) {
  const host = document.getElementById('excelLayout');
  let html = '';

  // Section 1: All-company MoM summary across the selected companies
  html += renderAllCompanyMoMTable(curr, prev, currLabel, prevLabel);

  // Section 2: Block for the selected company (matches Python script layout)
  if (SELECTED_COMPANY) {
    const currByCo = groupBy(curr, r=>r.CompanyName||'(blank)');
    const prevByCo = groupBy(prev, r=>r.CompanyName||'(blank)');
    html += renderCompanyBlock(SELECTED_COMPANY, currByCo.get(SELECTED_COMPANY)||[], prevByCo.get(SELECTED_COMPANY)||[], currLabel, prevLabel);
  }
  host.innerHTML = html;
}

function renderAllCompanyMoMTable(curr, prev, currLabel, prevLabel) {
  const compCurr = groupBy(curr, r=>r.CompanyName||'(blank)');
  const compPrev = groupBy(prev, r=>r.CompanyName||'(blank)');
  const keys = [...new Set([...compCurr.keys(), ...compPrev.keys()])].sort();
  let tQp=0,tUp=0,tQc=0,tUc=0;
  let body = '';
  for (const k of keys) {
    const c=compCurr.get(k)||[], p=compPrev.get(k)||[];
    const cQ=sumQty(c),pQ=sumQty(p),cU=sumUSD(c),pU=sumUSD(p);
    tQp+=pQ;tUp+=pU;tQc+=cQ;tUc+=cU;
    body += `<tr><td>${escapeHtml(k)}</td><td class="num">${fmtNum(pQ)}</td><td class="num">${fmtUSD(pU)}</td><td class="num">${fmtNum(cQ)}</td><td class="num">${fmtUSD(cU)}</td><td class="num">${fmtNum(cQ-pQ)}</td><td class="num">${fmtPct(momPct(cQ-pQ,pQ))}</td><td class="num">${fmtUSD(cU-pU)}</td><td class="num">${fmtPct(momPct(cU-pU,pU))}</td></tr>`;
  }
  const total = `<tr class="total-row"><td>Total</td><td class="num">${fmtNum(tQp)}</td><td class="num">${fmtUSD(tUp)}</td><td class="num">${fmtNum(tQc)}</td><td class="num">${fmtUSD(tUc)}</td><td class="num">${fmtNum(tQc-tQp)}</td><td class="num">${fmtPct(momPct(tQc-tQp,tQp))}</td><td class="num">${fmtUSD(tUc-tUp)}</td><td class="num">${fmtPct(momPct(tUc-tUp,tUp))}</td></tr>`;
  return `
  <div class="excel-block">
    <h3>📊 All-Company MoM Summary</h3>
    <div class="subtitle">Current: ${escapeHtml(currLabel)} · Compare: ${escapeHtml(prevLabel)}</div>
    <div class="table-wrap"><table>
      <thead><tr>
        <th>Company</th><th class="num">Qty (Prev)</th><th class="num">$ (Prev)</th>
        <th class="num">Qty (Curr)</th><th class="num">$ (Curr)</th>
        <th class="num">Qty Δ</th><th class="num">Qty %</th>
        <th class="num">$ Δ</th><th class="num">$ %</th>
      </tr></thead>
      <tbody>${body}${total}</tbody>
    </table></div>
  </div>`;
}

function renderCompanyBlock(company, cc, cp, currLabel, prevLabel) {
  // Group A (left): orders by ID/SaleType/Location/CompanyName/CreatedAt/OrderStatus
  const groupCols = ['ID','SaleType','Location','CreatedAt','OrderStatus'];
  const G_curr = groupBy(cc, r=>groupCols.map(k=>r[k]??'').join('||'));
  const G_prev = groupBy(cp, r=>groupCols.map(k=>r[k]??'').join('||'));
  const gKeys = [...G_curr.keys()].sort();
  const groupRows = gKeys.map(k=>{
    const cs = G_curr.get(k)||[], ps = G_prev.get(k)||[];
    return {
      parts: k.split('||'),
      cW: qtyByCond(cs,'Working'),
      cD: qtyByCond(cs,'Damaged'),
      cT: sumQty(cs),
      cU: sumUSD(cs),
      pT: sumQty(ps),
      pU: sumUSD(ps),
    };
  });
  const gTot = groupRows.reduce((a,r)=>({
    cW:a.cW+r.cW,cD:a.cD+r.cD,cT:a.cT+r.cT,cU:a.cU+r.cU,pT:a.pT+r.pT,pU:a.pU+r.pU
  }),{cW:0,cD:0,cT:0,cU:0,pT:0,pU:0});
  const gA = `
    <table>
      <thead><tr>
        <th>ID</th><th>SaleType</th><th>Location</th><th>CreatedAt</th><th>OrderStatus</th>
        <th class="num">Working(Qty)</th><th class="num">Damaged(Qty)</th>
        <th class="num">Total(Qty)</th><th class="num">Total(USD)</th>
      </tr></thead>
      <tbody>
        ${groupRows.map(r=>`<tr>
          ${r.parts.map(p=>`<td>${escapeHtml(p)}</td>`).join('')}
          <td class="num">${fmtNum(r.cW)}</td><td class="num">${fmtNum(r.cD)}</td>
          <td class="num">${fmtNum(r.cT)}</td><td class="num">${fmtUSD(r.cU)}</td>
        </tr>`).join('')}
        <tr class="total-row">
          <td colspan="5">Total</td>
          <td class="num">${fmtNum(gTot.cW)}</td><td class="num">${fmtNum(gTot.cD)}</td>
          <td class="num">${fmtNum(gTot.cT)}</td><td class="num">${fmtUSD(gTot.cU)}</td>
        </tr>
      </tbody>
    </table>`;

  // Group B (right top): country breakdown (current month)
  const ccG = groupBy(cc, r=>r.Country||'(blank)');
  const totalU = sumUSD(cc);
  const countryRows = [...ccG.keys()].sort().map(ct=>{
    const c=ccG.get(ct)||[];
    return {Country:ct, Quantity:sumQty(c), 'Total(USD)':sumUSD(c), pct: totalU?sumUSD(c)/totalU*100:0};
  });
  const cTot = countryRows.reduce((a,r)=>({Quantity:a.Quantity+r.Quantity, USD:a['Total(USD)']+r['Total(USD)']}),{Quantity:0,USD:0});
  const gB = `
    <table>
      <thead><tr><th>Country</th><th class="num">Quantity</th><th class="num">Total(USD)</th><th class="num">% of total</th></tr></thead>
      <tbody>
        ${countryRows.map(r=>`<tr><td>${escapeHtml(r.Country)}</td><td class="num">${fmtNum(r.Quantity)}</td><td class="num">${fmtUSD(r['Total(USD)'])}</td><td class="num">${r.pct.toFixed(2)}%</td></tr>`).join('')}
        <tr class="total-row"><td>Total</td><td class="num">${fmtNum(cTot.Quantity)}</td><td class="num">${fmtUSD(cTot.USD)}</td><td class="num"></td></tr>
      </tbody>
    </table>`;

  // Group C (right middle): country MoM
  const cpG = groupBy(cp, r=>r.Country||'(blank)');
  const momCkeys = [...new Set([...ccG.keys(), ...cpG.keys()])].sort();
  const momCountryRows = momCkeys.map(ct=>{
    const c=ccG.get(ct)||[], p=cpG.get(ct)||[];
    const cQ=sumQty(c),pQ=sumQty(p),cU=sumUSD(c),pU=sumUSD(p);
    return {Country:ct,pQ,pU,cQ,cU,
      qd:cQ-pQ, qp:momPct(cQ-pQ,pQ),
      ud:cU-pU, up:momPct(cU-pU,pU)};
  });
  const mcTot = momCountryRows.reduce((a,r)=>({pQ:a.pQ+r.pQ,pU:a.pU+r.pU,cQ:a.cQ+r.cQ,cU:a.cU+r.cU}),{pQ:0,pU:0,cQ:0,cU:0});
  const gC = `
    <h4 style="font-size:13px;margin:14px 0 6px">Country MoM</h4>
    <table>
      <thead><tr>
        <th>Country</th>
        <th class="num">Qty (Prev)</th><th class="num">$ (Prev)</th>
        <th class="num">Qty (Curr)</th><th class="num">$ (Curr)</th>
        <th class="num">Qty Δ</th><th class="num">Qty %</th>
        <th class="num">$ Δ</th><th class="num">$ %</th>
      </tr></thead>
      <tbody>
        ${momCountryRows.map(r=>`<tr>
          <td>${escapeHtml(r.Country)}</td>
          <td class="num">${fmtNum(r.pQ)}</td><td class="num">${fmtUSD(r.pU)}</td>
          <td class="num">${fmtNum(r.cQ)}</td><td class="num">${fmtUSD(r.cU)}</td>
          <td class="num">${fmtNum(r.qd)}</td><td class="num">${fmtPct(r.qp)}</td>
          <td class="num">${fmtUSD(r.ud)}</td><td class="num">${fmtPct(r.up)}</td>
        </tr>`).join('')}
        <tr class="total-row">
          <td>Total</td>
          <td class="num">${fmtNum(mcTot.pQ)}</td><td class="num">${fmtUSD(mcTot.pU)}</td>
          <td class="num">${fmtNum(mcTot.cQ)}</td><td class="num">${fmtUSD(mcTot.cU)}</td>
          <td class="num">${fmtNum(mcTot.cQ-mcTot.pQ)}</td><td class="num">${fmtPct(momPct(mcTot.cQ-mcTot.pQ,mcTot.pQ))}</td>
          <td class="num">${fmtUSD(mcTot.cU-mcTot.pU)}</td><td class="num">${fmtPct(momPct(mcTot.cU-mcTot.pU,mcTot.pU))}</td>
        </tr>
      </tbody>
    </table>`;

  // Group D + E: model-grade summary, current and previous (corrected layout: title above header)
  const mgField = FILTERS.mgMode === 'model' ? 'ModelDisplay' : 'ModelGrade';
  const mgLabel = FILTERS.mgMode === 'model' ? 'Model' : 'Model Grade';
  const buildMG = (rows) => {
    const g = groupBy(rows, r=>r[mgField]||'(blank)');
    return [...g.keys()]
      .sort((a,b)=>sumQty(g.get(b))-sumQty(g.get(a)))
      .map(k=>{ const v=g.get(k); return {label:k, Quantity:sumQty(v), USD:sumUSD(v)}; });
  };
  const mgCurr = buildMG(cc);
  const mgPrev = buildMG(cp);
  const mgTotals = (arr) => arr.reduce((a,r)=>({Quantity:a.Quantity+r.Quantity, USD:a.USD+r.USD}),{Quantity:0,USD:0});
  const mgCTot = mgTotals(mgCurr), mgPTot = mgTotals(mgPrev);
  const renderMGTable = (rows, tot) => `
    <table>
      <thead><tr><th>${mgLabel}</th><th class="num">Quantity</th><th class="num">Total(USD)</th></tr></thead>
      <tbody>
        ${rows.map(r=>`<tr><td>${escapeHtml(r.label)}</td><td class="num">${fmtNum(r.Quantity)}</td><td class="num">${fmtUSD(r.USD)}</td></tr>`).join('')}
        <tr class="total-row"><td>Total</td><td class="num">${fmtNum(tot.Quantity)}</td><td class="num">${fmtUSD(tot.USD)}</td></tr>
      </tbody>
    </table>`;

  return `
  <div class="excel-block">
    <h3>🏢 ${escapeHtml(company)}</h3>
    <div class="subtitle">Current: ${escapeHtml(currLabel)} · Compare: ${escapeHtml(prevLabel)}</div>
    <h4 style="font-size:13px;margin:0 0 6px">Order-level Summary</h4>
    ${gA}
    <h4 style="font-size:13px;margin:18px 0 6px">Country Breakdown — ${escapeHtml(currLabel)}</h4>
    <div class="cols-2">
      <div>${gB}</div>
      <div>${gC}</div>
    </div>
    <h4 style="font-size:13px;margin:18px 0 6px">Model Grade Summary</h4>
    <div class="cols-2">
      <div>
        <div class="subtitle" style="margin:0 0 6px">Current — ${escapeHtml(currLabel)}</div>
        ${renderMGTable(mgCurr, mgCTot)}
      </div>
      <div>
        <div class="subtitle" style="margin:0 0 6px">Previous — ${escapeHtml(prevLabel)}</div>
        ${renderMGTable(mgPrev, mgPTot)}
      </div>
    </div>
  </div>`;
}

// ---- Tabs ---------------------------------------------------
document.querySelectorAll('.tabs button').forEach(b => {
  b.addEventListener('click', () => {
    document.querySelectorAll('.tabs button').forEach(x=>x.classList.remove('active'));
    document.querySelectorAll('.tab-content').forEach(x=>x.classList.remove('active'));
    b.classList.add('active');
    document.getElementById('tab-'+b.dataset.tab).classList.add('active');
    renderAll();
    if (b.dataset.tab==='dashboard') { chartModels?.resize(); chartRegion?.resize(); }
    // PDF report only makes sense on the Company Dashboard tab (where charts live)
    const pdfBtn = document.getElementById('exportPdfBtn');
    if (pdfBtn) pdfBtn.disabled = (b.dataset.tab !== 'dashboard');
  });
});

// ---- Filter panel: collapse + resize -----------------------
function setCollapsed(collapsed) {
  document.body.classList.toggle('filters-collapsed', collapsed);
  localStorage.setItem('filterCollapsed', collapsed ? '1' : '0');
  // Chart.js canvases need a resize after their container width changes
  setTimeout(() => { chartModels?.resize(); chartRegion?.resize(); }, 200);
}
document.getElementById('filterCollapseBtn').addEventListener('click', () => setCollapsed(true));
document.getElementById('filterExpandBtn').addEventListener('click', () => setCollapsed(false));

(function setupResizer(){
  const resizer = document.getElementById('resizer');
  let dragging = false, startX = 0, startW = 0;
  resizer.addEventListener('mousedown', e => {
    dragging = true;
    document.body.classList.add('resizing');
    startX = e.clientX;
    const cur = getComputedStyle(document.documentElement).getPropertyValue('--filter-width').trim();
    startW = parseInt(cur) || 280;
    e.preventDefault();
  });
  document.addEventListener('mousemove', e => {
    if (!dragging) return;
    const w = Math.max(180, Math.min(800, startW + (e.clientX - startX)));
    document.documentElement.style.setProperty('--filter-width', w + 'px');
  });
  document.addEventListener('mouseup', () => {
    if (!dragging) return;
    dragging = false;
    document.body.classList.remove('resizing');
    const w = getComputedStyle(document.documentElement).getPropertyValue('--filter-width').trim();
    localStorage.setItem('filterWidth', w);
  });
})();

function restoreFilterPrefs() {
  const raw = localStorage.getItem('filterWidth');
  if (raw) {
    const n = parseInt(raw, 10);
    if (!isNaN(n)) document.documentElement.style.setProperty('--filter-width', Math.max(180, Math.min(800, n)) + 'px');
  }
  if (localStorage.getItem('filterCollapsed') === '1') setCollapsed(true);
}

// ---- Mode toggle + mode visibility --------------------------
document.querySelectorAll('#modeToggle button').forEach(b => b.addEventListener('click', () => {
  MODE = b.dataset.mode;
  document.querySelectorAll('#modeToggle button').forEach(x => x.classList.remove('active'));
  b.classList.add('active');
  applyModeVisibility();
}));
function applyModeVisibility() {
  // Show/hide filter groups by mode
  document.querySelectorAll('[data-mode-show]').forEach(el => {
    const modes = el.dataset.modeShow.split(',');
    el.style.display = (modes.includes(MODE)||modes.includes('both')) ? '' : 'none';
  });
  // Show/hide tab buttons by mode
  document.querySelectorAll('.tabs button[data-mode-show]').forEach(b => {
    const modes = b.dataset.modeShow.split(',');
    b.style.display = (modes.includes(MODE)||modes.includes('both')) ? '' : 'none';
  });
  // Switch to first visible tab in the active mode
  const visibleTab = [...document.querySelectorAll('.tabs button[data-mode-show]')]
    .find(b => b.dataset.modeShow.split(',').includes(MODE));
  if (visibleTab) visibleTab.click();
}

// ---- Currency rates editor ---------------------------------
const fxCodes=['USD','EUR','GBP','JPY','AUD','AED','CAD','HKD'];
const RATES=Object.create(null), overrides=new Set();
let baseRates={},fxLabel='',loadingFX;
const fxKey='sales.fx.usd.v7';
function rateFor(row){
 const code=String(row.Currency??'').trim().toUpperCase();
 if(!(RATES[code]>0))throw Error('No USD conversion for '+(code||'blank currency')+'. Check the file or refresh FX.');
 return RATES[code];
}
function fxStatus(){
 const text=fxLabel+(overrides.size?' · Manual: '+[...overrides].join(', '):'');
 for(const id of ['fxStatus','fxReview'])document.getElementById(id).textContent=text;
}
function applyRates(){
 for(const r of RAW){r.rate=rateFor(r);r.USD_Total=r.Total*r.rate;r.perUnitUsd=r.perUnit*r.rate}
 fxStatus();populateRateGrid();renderAll();
}
function populateRateGrid(){
 const grid=document.getElementById('rateGrid');grid.replaceChildren();
 for(const code of Object.keys(RATES)){
  const label=document.createElement('label'),input=document.createElement('input');
  label.textContent=code;
  input.type='number';input.step='any';input.min='0';input.value=Number(RATES[code].toPrecision(10));input.disabled=code==='USD';
  input.onchange=()=>{
   if(!Number.isFinite(input.valueAsNumber)||input.valueAsNumber<=0){input.value=RATES[code];return}
   RATES[code]=input.valueAsNumber;overrides.add(code);applyRates();
  };
  label.append(input);grid.append(label);
 }
}
function refreshFX(force=false){
 if(loadingFX)return loadingFX;
 loadingFX=(async()=>{
  let data,cached,warning='';
  try{cached=JSON.parse(localStorage.getItem(fxKey))}catch{}
  const valid=d=>d?.base_code==='USD'&&d.result==='success'&&Number.isFinite(d.time_last_update_unix)&&fxCodes.every(c=>Number.isFinite(d.rates?.[c])&&d.rates[c]>0);
  if(!force&&valid(cached)&&cached.time_next_update_unix*1000>Date.now())data=cached;
  else try{
   const res=await fetch('https://open.er-api.com/v6/latest/USD',{cache:'no-store',signal:AbortSignal.timeout(15000)});
   data=await res.json();
   if(!res.ok||!valid(data))throw Error();
   try{localStorage.setItem(fxKey,JSON.stringify(data))}catch{}
  }catch{
   if(!valid(cached)){fxLabel='FX unavailable. Refresh FX before opening reports.';fxStatus();throw Error(fxLabel)}
   data=cached;warning='Refresh failed · cached · ';
  }
  const date=new Date(data.time_last_update_unix*1000).toISOString().slice(0,10);
  if(Date.now()-data.time_last_update_unix*1000>48*3600000)warning+='Older than 48h · ';
  const values=Object.create(null);
  for(const [k,v] of Object.entries(data.rates))if(/^[A-Z]{3}$/.test(k)&&v>0)values[k]=1/v;
  values.USD=1;
  baseRates=values;
  for(const k of new Set([...fxCodes,...Object.keys(RATES)]))if(!overrides.has(k)&&values[k])RATES[k]=values[k];
  fxLabel=warning+'Daily FX · '+date+' UTC';
  applyRates();
 })().finally(()=>{loadingFX=null});
 return loadingFX;
}
async function prepareFX(rows){
 await refreshFX();
 for(const r of rows){
  const k=String(r.Currency??'').trim().toUpperCase();
  if(!RATES[k]&&baseRates[k])RATES[k]=baseRates[k];
  rateFor(r);
 }
 populateRateGrid();
}
for(const id of ['updateRates','refreshFX'])document.getElementById(id).onclick=async e=>{
 const b=e.currentTarget;b.disabled=true;
 try{await refreshFX(true)}catch(err){alert(err.message)}finally{b.disabled=false}
};
document.getElementById('resetRates').onclick=e=>{
 e.preventDefault();overrides.clear();
 for(const k of Object.keys(RATES))RATES[k]=baseRates[k];
 applyRates();
};
if(IS_SNAPSHOT){
 Object.assign(RATES,SNAPSHOT_DATA.fx?.rates);
 for(const r of RAW)RATES[String(r.Currency).trim().toUpperCase()]=r.rate;
 baseRates={...RATES};fxLabel=SNAPSHOT_DATA.fx?.label||'Snapshot FX';fxStatus();populateRateGrid();
}else refreshFX().catch(()=>{});
// ---- Excluded company patterns ------------------------------
function renderExcludedChips() {
  const host = document.getElementById('excludedChips');
  if (!host) return;
  host.innerHTML = '';
  for (const p of EXCLUDED_PATTERNS) {
    const chip = document.createElement('span');
    chip.className = 'chip active';
    chip.textContent = p + ' ';
    const x = document.createElement('span');
    x.textContent = '×';
    x.style.cursor = 'pointer';
    x.style.marginLeft = '4px';
    x.onclick = () => { EXCLUDED_PATTERNS = EXCLUDED_PATTERNS.filter(x => x !== p); renderExcludedChips(); };
    chip.appendChild(x);
    host.appendChild(chip);
  }
  // Re-filter the data immediately when patterns change
  const before = RAW.length;
  // Apply exclusions to current RAW (in-place) — rows that were previously filtered are NOT recoverable here,
  // but newly added patterns will drop rows going forward. To get a clean re-filter we rebuild from the
  // last-loaded source if available.
  if (typeof rebuildFilteredRaw === 'function') {
    rebuildFilteredRaw();
    renderAll();
  }
}
document.getElementById('addExclusion')?.addEventListener('click', () => {
  const inp = document.getElementById('exclusionInput');
  const v = inp.value.trim();
  if (v && !EXCLUDED_PATTERNS.some(p => p.toLowerCase() === v.toLowerCase())) {
    EXCLUDED_PATTERNS.push(v);
    inp.value = '';
    renderExcludedChips();
  }
});
document.getElementById('exclusionInput')?.addEventListener('keydown', e => {
  if (e.key === 'Enter') { e.preventDefault(); document.getElementById('addExclusion').click(); }
});

// ---- Pricing-mode chip filters ------------------------------
document.querySelectorAll('#dateChips .chip').forEach(c => c.addEventListener('click', () => {
  document.querySelectorAll('#dateChips .chip').forEach(x => x.classList.remove('active'));
  c.classList.add('active');
  PRICING_FILTERS.dateRange = c.dataset.d;
  renderAll();
}));
document.querySelectorAll('#priceChips .chip').forEach(c => c.addEventListener('click', () => {
  document.querySelectorAll('#priceChips .chip').forEach(x => x.classList.remove('active'));
  c.classList.add('active');
  PRICING_FILTERS.priceLock = c.dataset.pl;
  renderAll();
}));
document.querySelectorAll('#categoryChips .chip').forEach(c => c.addEventListener('click', () => {
  const v = c.dataset.cat;
  if (v === 'All') {
    document.querySelectorAll('#categoryChips .chip').forEach(x => x.classList.remove('active'));
    c.classList.add('active');
    PRICING_FILTERS.categories = new Set(['All']);
  } else {
    document.querySelector('#categoryChips .chip[data-cat="All"]').classList.remove('active');
    if (c.classList.contains('active')) { c.classList.remove('active'); PRICING_FILTERS.categories.delete(v); }
    else { c.classList.add('active'); PRICING_FILTERS.categories.add(v); }
    if (PRICING_FILTERS.categories.size === 0) {
      document.querySelector('#categoryChips .chip[data-cat="All"]').classList.add('active');
      PRICING_FILTERS.categories = new Set(['All']);
    }
  }
  renderAll();
}));
const modelInputEl = document.getElementById('modelInput');
modelInputEl?.addEventListener('keydown', e => {
  if (e.key === 'Enter') {
    e.preventDefault();
    const v = modelInputEl.value.trim();
    if (v && !PRICING_FILTERS.tokens.includes(v)) PRICING_FILTERS.tokens.push(v);
    modelInputEl.value = '';
    renderModelTokens();
    renderAll();
  }
});
function renderModelTokens() {
  const host = document.getElementById('modelTokens');
  if (!host) return;
  host.innerHTML = '';
  for (const t of PRICING_FILTERS.tokens) {
    const chip = document.createElement('span');
    chip.className = 'chip active';
    chip.textContent = t + ' ';
    const x = document.createElement('span');
    x.textContent = '×';
    x.style.cursor = 'pointer';
    x.style.marginLeft = '4px';
    x.onclick = () => {
      PRICING_FILTERS.tokens = PRICING_FILTERS.tokens.filter(x => x !== t);
      renderModelTokens(); renderAll();
    };
    chip.appendChild(x);
    host.appendChild(chip);
  }
}
renderExcludedChips();

// ---- Rebuild RAW from saved pre-filter source for exclusion edits ----
// Cache the post-enrichment RAW rows BEFORE exclusions are applied so the user can
// edit patterns and re-filter without re-uploading. Cleared whenever new data is loaded.
function rebuildFilteredRaw() {
  if (!RAW_PRE_EXCLUSION.length) return;
  const excluded = EXCLUDED_PATTERNS.map(p => p.toLowerCase());
  // Restore fully-enriched rows from the cache and re-derive anything that needs
  // the live rate table.
  RAW = RAW_PRE_EXCLUSION
    .filter(r => !excluded.some(p => r.CompanyName.toLowerCase().includes(p)))
    .map(r => {
      const copy = {...r};
      // Recompute perUnit / perUnitUsd in case rates have been edited since cache
      copy.perUnit = copy.Quantity > 0 ? copy.Total / copy.Quantity : 0;
      const rate = rateFor(copy);
      copy.rate = rate;
      copy.perUnitUsd = copy.perUnit * rate;
      copy.USD_Total = copy.Total * rate;
      return copy;
    });
}

// ---- Per-tab exports ---------------------------------------
// Each export reads the live `activeRows()` so the file matches what's on screen,
// and respects the current mode + period + filters.

// Last ASP — follows the global company picker (no tab-local scope override).
// splitByRegion: false → one sheet with Country as a column;
//                true  → one sheet per country (no Country column).
function buildAspWorkbook(splitByRegion) {
  const scoped = activeRows();
  const groups = {};
  for (const r of scoped) {
    const c = r.Country || 'Unknown', mg = r.ModelGrade;
    if (!groups[c]) groups[c] = {};
    if (!groups[c][mg] || r._date > groups[c][mg]._date) groups[c][mg] = r;
  }
  const wb = XLSX.utils.book_new();
  const countries = Object.keys(groups).sort();
  if (splitByRegion) {
    // One sheet per country
    for (const c of countries) {
      const entries = Object.values(groups[c]).sort((a,b) => a.ModelGrade.localeCompare(b.ModelGrade));
      const data = entries.map(e => ({
        ModelGrade: e.ModelGrade,
        'Last ASP (USD)': +e.perUnitUsd.toFixed(2),
        Company: e.CompanyName, Date: e._date.toISOString().split('T')[0]
      }));
      const ws = XLSX.utils.json_to_sheet(data);
      ws['!cols'] = [{wch:24},{wch:14},{wch:18},{wch:12}];
      XLSX.utils.book_append_sheet(wb, ws, c.substring(0, 31));
    }
  } else {
    // Single sheet, Country as a column
    const rowsArr = [];
    for (const c of countries) {
      const entries = Object.values(groups[c]).sort((a,b) => a.ModelGrade.localeCompare(b.ModelGrade));
      for (const e of entries) {
        rowsArr.push({
          Country: c, ModelGrade: e.ModelGrade,
          'Last ASP (USD)': +e.perUnitUsd.toFixed(2),
          Company: e.CompanyName, Date: e._date.toISOString().split('T')[0]
        });
      }
    }
    const ws = XLSX.utils.json_to_sheet(rowsArr);
    ws['!cols'] = [{wch:12},{wch:24},{wch:14},{wch:18},{wch:12}];
    XLSX.utils.book_append_sheet(wb, ws, 'LastASP');
  }
  return wb;
}

// Sales by Model — flat rows.
// splitByRegion: false → one sheet with Country as a column;
//                true  → one sheet per country (no Country column).
function buildSalesByModelWorkbook(splitByRegion) {
  const rows = activeRows();
  const byCountry = {};
  for (const r of rows) {
    const c = r.Country || 'Unknown';
    if (!byCountry[c]) byCountry[c] = [];
    byCountry[c].push(r);
  }
  const wb = XLSX.utils.book_new();
  const sortFn = (a,b) => {
    const m = a.ModelGrade.localeCompare(b.ModelGrade);
    if (m !== 0) return m;
    return b._date - a._date;
  };
  if (splitByRegion) {
    for (const c of Object.keys(byCountry).sort()) {
      const items = byCountry[c].slice().sort(sortFn);
      const sheet = XLSX.utils.json_to_sheet(items.map(r => ({
        ModelGrade: r.ModelGrade,
        Date: r._date.toISOString().split('T')[0],
        'ASP (USD)': +r.perUnitUsd.toFixed(2),
        Quantity: r.Quantity,
        Company: r.CompanyName
      })));
      sheet['!cols'] = [{wch:24},{wch:12},{wch:12},{wch:10},{wch:18}];
      XLSX.utils.book_append_sheet(wb, sheet, c.substring(0, 31));
    }
  } else {
    // Single sheet with Country as a column
    const all = [];
    for (const c of Object.keys(byCountry).sort()) {
      const items = byCountry[c].slice().sort(sortFn);
      for (const r of items) {
        all.push({
          Country: c,
          ModelGrade: r.ModelGrade,
          Date: r._date.toISOString().split('T')[0],
          'ASP (USD)': +r.perUnitUsd.toFixed(2),
          Quantity: r.Quantity,
          Company: r.CompanyName
        });
      }
    }
    const sheet = XLSX.utils.json_to_sheet(all);
    sheet['!cols'] = [{wch:12},{wch:24},{wch:12},{wch:12},{wch:10},{wch:18}];
    XLSX.utils.book_append_sheet(wb, sheet, 'SalesByModel');
  }
  return wb;
}

// Raw data — every column the app shows.
function buildRawWorkbook() {
  const rows = activeRows();
  const cols = ['ID','CreatedAt','CompanyName','Country','SKU','ModelGrade','Category','Condition','OrderStatus','SaleType','Currency','Quantity','Total','perUnitUsd','USD_Total'];
  const data = rows.map(r => {
    const o = {};
    for (const c of cols) {
      let v = r[c];
      if (v instanceof Date) v = v.toISOString().split('T')[0];
      else if (typeof v === 'number') v = ['perUnitUsd','USD_Total','perUnit','rate'].includes(c) ? +v.toFixed(2) : v;
      o[c] = v ?? '';
    }
    return o;
  });
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(data);
  ws['!cols'] = cols.map(c => ({wch: ['CompanyName','ModelGrade','Category','SaleType'].includes(c) ? 22 : (c==='SKU'?28:14)}));
  XLSX.utils.book_append_sheet(wb, ws, 'Raw');
  return wb;
}

// Country breakdown — current/compare MoM by country.
function buildCountryBreakdownWorkbook() {
  const rows = activeRows();
  const {curr, prev, currLabel, prevLabel} = splitByPeriod(rows);
  const cG = groupBy(curr, r => r.Country || '(blank)');
  const pG = groupBy(prev, r => r.Country || '(blank)');
  const keys = [...new Set([...cG.keys(), ...pG.keys()])].sort();
  const data = keys.map(k => {
    const c = cG.get(k) || [], p = pG.get(k) || [];
    const cQ = sumQty(c), pQ = sumQty(p), cU = sumUSD(c), pU = sumUSD(p);
    const total = sumUSD(curr);
    return {
      Country: k,
      'Qty (Curr)': cQ, 'Qty (Prev)': pQ,
      'Qty Δ': cQ - pQ,
      'Qty %': pQ ? (cQ - pQ) / pQ : null,
      'USD (Curr)': +cU.toFixed(2), 'USD (Prev)': +pU.toFixed(2),
      'USD Δ': +(cU - pU).toFixed(2),
      'USD %': pU ? (cU - pU) / pU : null,
      '% of total': total ? cU / total : 0
    };
  });
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(data);
  ws['!cols'] = [{wch:14},{wch:10},{wch:10},{wch:10},{wch:10},{wch:14},{wch:14},{wch:12},{wch:10},{wch:12}];
  XLSX.utils.book_append_sheet(wb, ws, 'Country');
  return wb;
}

// Model-grade summary — current and previous as two sheets.
function buildModelGradeWorkbook() {
  const rows = activeRows();
  const {curr, prev, currLabel, prevLabel} = splitByPeriod(rows);
  const field = FILTERS.mgMode === 'model' ? 'ModelDisplay' : 'ModelGrade';
  const lbl = FILTERS.mgMode === 'model' ? 'Model' : 'Model Grade';
  const build = (src) => {
    // Same split as the on-screen table: one row per model × distinct unit price.
    const priceOf = r => Math.round(r.perUnitUsd * 100) / 100;
    const g = groupBy(src, r => r[field] || '(blank)');
    const out = [];
    for (const k of [...g.keys()].sort((a,b) => sumQty(g.get(b)) - sumQty(g.get(a)))) {
      const byPrice = groupBy(g.get(k), priceOf);
      const priceRows = [...byPrice.entries()].map(([p, rs]) => ({
        [lbl]: k, 'Unit Price (USD)': +p.toFixed(2), Quantity: sumQty(rs), 'Total (USD)': +sumUSD(rs).toFixed(2),
      })).sort((a,b) => b.Quantity - a.Quantity || a['Unit Price (USD)'] - b['Unit Price (USD)']);
      out.push(...priceRows);
    }
    return out;
  };
  const wb = XLSX.utils.book_new();
  const wsCurr = XLSX.utils.json_to_sheet(build(curr, currLabel));
  wsCurr['!cols'] = [{wch:24},{wch:14},{wch:12},{wch:14}];
  XLSX.utils.book_append_sheet(wb, wsCurr, 'Current');
  const wsPrev = XLSX.utils.json_to_sheet(build(prev, prevLabel));
  wsPrev['!cols'] = [{wch:24},{wch:14},{wch:12},{wch:14}];
  XLSX.utils.book_append_sheet(wb, wsPrev, 'Previous');
  return wb;
}

// Excel layout — the rendered Excel view, exported as a single sheet that mirrors what's on screen.
function buildExcelLayoutWorkbook() {
  // Reuse the existing buildAllCompanyMoMWorkbook (summary across all companies in active filter)
  // and the per-company block builder for SELECTED_COMPANY (or all if empty).
  const rows = activeRows();
  const {curr, prev, currLabel, prevLabel} = splitByPeriod(rows);
  const wb = XLSX.utils.book_new();
  // MoM summary sheet
  const cG = groupBy(curr, r => r.CompanyName);
  const pG = groupBy(prev, r => r.CompanyName);
  const keys = SELECTED_COMPANY ? [SELECTED_COMPANY] : [...new Set([...cG.keys(),...pG.keys()])].sort();
  const momRows = keys.map(k => {
    const c = cG.get(k) || [], p = pG.get(k) || [];
    return {
      Company: k,
      'Qty (Prev)': sumQty(p), '$ (Prev)': +sumUSD(p).toFixed(2),
      'Qty (Curr)': sumQty(c), '$ (Curr)': +sumUSD(c).toFixed(2),
      'Qty Δ': sumQty(c) - sumQty(p), 'Qty %': sumQty(p) ? (sumQty(c) - sumQty(p)) / sumQty(p) : null,
      '$ Δ': +(sumUSD(c) - sumUSD(p)).toFixed(2), '$ %': sumUSD(p) ? (sumUSD(c) - sumUSD(p)) / sumUSD(p) : null
    };
  });
  const wsMom = XLSX.utils.json_to_sheet(momRows);
  wsMom['!cols'] = [{wch:30},{wch:12},{wch:14},{wch:12},{wch:14},{wch:10},{wch:10},{wch:14},{wch:10}];
  XLSX.utils.book_append_sheet(wb, wsMom, 'MoM');
  // Per-company sheets using the existing builder
  for (const company of keys) {
    const wbCo = buildCompanyWorkbook(company, cG.get(company) || [], pG.get(company) || [], currLabel, prevLabel);
    // Copy the single sheet into the combined workbook
    const sheetName = wbCo.SheetNames[0];
    const sheet = wbCo.Sheets[sheetName];
    XLSX.utils.book_append_sheet(wb, sheet, sheetName.substring(0, 31));
  }
  return wb;
}

function downloadWorkbook(wb, baseName) {
  const stamp = new Date().toISOString().split('T')[0];
  XLSX.writeFile(wb, `${baseName}_${stamp}.xlsx`);
}

// Per-tab export button listeners
// ASP + Sales-by-Model export buttons (each offers all-in-one-tab OR split-by-region).
// Filename scope tag follows the global company picker: empty → "all-companies".
function aspScopeTag() {
  return SELECTED_COMPANY ? safeFilename(SELECTED_COMPANY) : 'all-companies';
}
document.getElementById('exportAspAll')?.addEventListener('click', () => {
  if (!RAW.length) return;
  downloadWorkbook(buildAspWorkbook(false), `LastASP_${aspScopeTag()}_all-regions`);
});
document.getElementById('exportAspSplit')?.addEventListener('click', () => {
  if (!RAW.length) return;
  downloadWorkbook(buildAspWorkbook(true), `LastASP_${aspScopeTag()}_by-region`);
});
document.getElementById('exportSalesModelAll')?.addEventListener('click', () => {
  if (!RAW.length) return;
  downloadWorkbook(buildSalesByModelWorkbook(false), 'SalesByModel_all-regions');
});
document.getElementById('exportSalesModelSplit')?.addEventListener('click', () => {
  if (!RAW.length) return;
  downloadWorkbook(buildSalesByModelWorkbook(true), 'SalesByModel_by-region');
});
document.getElementById('exportRaw')?.addEventListener('click', () => {
  if (!RAW.length) return;
  downloadWorkbook(buildRawWorkbook(), 'RawData');
});
document.getElementById('exportCountry')?.addEventListener('click', () => {
  if (!RAW.length) return;
  const scope = SELECTED_COMPANY ? safeFilename(SELECTED_COMPANY) : 'all-companies';
  downloadWorkbook(buildCountryBreakdownWorkbook(), `Country_${scope}`);
});
document.getElementById('exportModelGrade')?.addEventListener('click', () => {
  if (!RAW.length) return;
  const scope = SELECTED_COMPANY ? safeFilename(SELECTED_COMPANY) : 'all-companies';
  downloadWorkbook(buildModelGradeWorkbook(), `ModelGrade_${scope}`);
});
document.getElementById('exportExcelLayout')?.addEventListener('click', () => {
  if (!RAW.length) return;
  const scope = SELECTED_COMPANY ? safeFilename(SELECTED_COMPANY) : 'all-companies';
  downloadWorkbook(buildExcelLayoutWorkbook(), `ExcelLayout_${scope}`);
});

// ---- Export to Excel (.zip) --------------------------------
document.getElementById('exportBtn').addEventListener('click', exportZip);
// "Export all companies" — same zip export, but ignores the company picker
// so every company in the filtered data is included.
document.getElementById('exportAllBtn').addEventListener('click', () => {
  if (!RAW.length) return;
  exportZip({ ignoreCompany: true });
});

// ---- PDF Report ---------------------------------------------
document.getElementById('exportPdfBtn').addEventListener('click', exportPdf);

async function exportPdf() {
  showOverlay('Building PDF report…');
  await new Promise(r=>setTimeout(r,30));
  try {
    if (typeof jspdf === 'undefined' || !jspdf.jsPDF) {
      alert('jsPDF failed to load. Check your internet connection and reload.');
      return;
    }
    const rows = activeRows();
    if (!rows.length) {
      alert('No data in the current selection — nothing to export.');
      return;
    }
    const {curr, prev, currLabel, prevLabel} = splitByPeriod(rows);
    const company = SELECTED_COMPANY || 'All Companies';
    const safe = safeFilename(SELECTED_COMPANY || 'all');
    const stamp = new Date().toISOString().split('T')[0];

    // For PDF, when 'All' is selected we group by company and build one section each
    if (!SELECTED_COMPANY) {
      const compCurr = groupBy(curr, r=>r.CompanyName||'(blank)');
      const compPrev = groupBy(prev, r=>r.CompanyName||'(blank)');
      const keys = [...new Set([...compCurr.keys(), ...compPrev.keys()])].sort();
      const doc = new jspdf.jsPDF({ orientation: 'portrait', unit: 'pt', format: 'a4' });
      for (let i = 0; i < keys.length; i++) {
        if (i > 0) doc.addPage();
        renderCompanyPdf(doc, keys[i], compCurr.get(keys[i])||[], compPrev.get(keys[i])||[], currLabel, prevLabel);
      }
      doc.save(`AllCompanies_Report_${currLabel}_vs_${prevLabel}_${stamp}.pdf`);
    } else {
      const doc = new jspdf.jsPDF({ orientation: 'portrait', unit: 'pt', format: 'a4' });
      renderCompanyPdf(doc, company, curr, prev, currLabel, prevLabel);
      doc.save(`${safe}_Report_${currLabel}_vs_${prevLabel}_${stamp}.pdf`);
    }
  } catch (err) {
    console.error(err);
    alert('PDF export failed:\n' + err.message);
  } finally {
    hideOverlay();
  }
}

function renderCompanyPdf(doc, company, cc, cp, currLabel, prevLabel) {
  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  const margin = 36;
  const totalU = sumUSD(cc);
  const totalQ = sumQty(cc);
  const prevU = sumUSD(cp);
  const prevQ = sumQty(cp);
  const momQ = prevQ ? (totalQ - prevQ) / prevQ : null;
  const momU = prevU ? (totalU - prevU) / prevU : null;

  // ----- Title block -----
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(18);
  doc.setTextColor(31, 78, 120);
  doc.text(`${company}`, margin, margin + 8);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(11);
  doc.setTextColor(80, 80, 80);
  doc.text(`${currLabel} vs ${prevLabel}`, margin, margin + 26);

  // ----- KPI bubbles (match dashboard: label + value + inline colored delta) -----
  const kpiY = margin + 50;
  const kpiH = 72;
  const kpiW = (pageW - margin * 2 - 12) / 4;
  const wq = qtyByCond(cc,'Working'), dq = qtyByCond(cc,'Damaged');
  const wqPrev = qtyByCond(cp,'Working'), dqPrev = qtyByCond(cp,'Damaged');
  const kpis = [
    { label: 'Total Qty',    value: fmtNum(cq), delta: cq - pq,     prev: pq,     money: false },
    { label: 'Working Qty',  value: fmtNum(wq), delta: wq - wqPrev,  prev: wqPrev, money: false },
    { label: 'Damaged Qty',  value: fmtNum(dq), delta: dq - dqPrev,  prev: dqPrev, money: false },
    { label: 'Total USD',    value: fmtUSD(cu), delta: cu - pu,      prev: pu,     money: true },
  ];
  const COLOR_GREEN  = [22, 163, 74];   // --green #16a34a
  const COLOR_RED    = [220, 38, 38];   // --red   #dc2626
  const COLOR_MUTED  = [107, 114, 128]; // --muted #6b7280
  const COLOR_LABEL  = [110, 110, 110];
  const COLOR_VALUE  = [31, 78, 120];
  const COLOR_BORDER = [200, 200, 200];
  const COLOR_BG     = [250, 251, 252]; // #fafbfc

  kpis.forEach((k, i) => {
    const x = margin + i * (kpiW + 4);
    doc.setFillColor(...COLOR_BG);
    doc.rect(x, kpiY, kpiW, kpiH, 'F');
    doc.setDrawColor(...COLOR_BORDER);
    doc.rect(x, kpiY, kpiW, kpiH, 'S');
    // Label (uppercase, muted)
    doc.setFontSize(8);
    doc.setTextColor(...COLOR_LABEL);
    doc.setFont('helvetica', 'normal');
    doc.text(k.label.toUpperCase(), x + 8, kpiY + 14);
    // Value (large bold blue)
    doc.setFontSize(18);
    doc.setTextColor(...COLOR_VALUE);
    doc.setFont('helvetica', 'bold');
    doc.text(String(k.value), x + 8, kpiY + 36);
    // Delta line: arrow + abs(delta) + pct, colored
    const pct = momPct(k.delta, k.prev);
    const cls = k.delta > 0 ? 'up' : (k.delta < 0 ? 'down' : 'flat');
    const arrow = k.delta > 0 ? '▲' : (k.delta < 0 ? '▼' : '→');
    const deltaStr = k.money ? fmtUSD(Math.abs(k.delta)) : fmtNum(Math.abs(Math.round(k.delta)));
    doc.setFontSize(10);
    doc.setFont('helvetica', 'bold');
    doc.setTextColor(...(cls === 'up' ? COLOR_GREEN : cls === 'down' ? COLOR_RED : COLOR_MUTED));
    doc.text(`${arrow} ${deltaStr} (${fmtPct(pct)})`, x + 8, kpiY + 56);
  });

  // ----- Charts (captured from live Chart.js instances) -----
  const chartsY = kpiY + kpiH + 18;
  const chartW = (pageW - margin * 2 - 12) / 2;
  const chartH = 160;
  try {
    if (chartModels && chartModels.canvas) {
      const img = chartModels.toBase64Image('image/png', 2);
      doc.addImage(img, 'PNG', margin, chartsY, chartW, chartH);
    }
    if (chartRegion && chartRegion.canvas) {
      const img = chartRegion.toBase64Image('image/png', 2);
      doc.addImage(img, 'PNG', margin + chartW + 12, chartsY, chartW, chartH);
    }
  } catch (err) {
    console.warn('Chart capture failed:', err);
    doc.setFontSize(10);
    doc.setTextColor(180, 50, 50);
    doc.text('(chart image unavailable)', margin, chartsY + 20);
  }

  // ----- Helper to draw a vector table -----
  // Optional 5th+ args: opts = { x, width } — overrides default full-width placement
  function drawTable(startY, title, columns, rows, opts) {
    const tableX = (opts && opts.x != null) ? opts.x : margin;
    const tableW = (opts && opts.width != null) ? opts.width : (pageW - margin * 2);
    // Page-break guard: if the table would start below the page bottom, push to next page first
    let y = startY;
    const titleH = 14, headerH = 18, rowH = 14;
    const neededH = titleH + headerH + rows.length * rowH + 6;
    if (y + neededH > pageH - margin) {
      doc.addPage();
      y = margin;
    }
    const tableTop = y;
    const colW = columns.map((c, i) => {
      const allVals = [c.label, ...rows.map(r => String(r[i] ?? ''))];
      const maxLen = Math.max(...allVals.map(s => s.length));
      // rough: 6pt per char, weight numerics smaller
      const base = c.numeric ? 7 : 5.5;
      return Math.max(40, Math.min(tableW * 0.4, maxLen * base + 12));
    });
    // Normalize so total = tableW
    const sumW = colW.reduce((a, b) => a + b, 0);
    const scale = tableW / sumW;
    const cw = colW.map(w => w * scale);

    // Title
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(11);
    doc.setTextColor(31, 78, 120);
    doc.text(title, tableX, y);
    y += titleH;

    // Header row
    doc.setFillColor(68, 114, 196);
    doc.rect(tableX, y, tableW, headerH, 'F');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9);
    doc.setTextColor(255, 255, 255);
    let cx = tableX + 4;
    columns.forEach((c, i) => {
      doc.text(c.label, cx + (c.numeric ? cw[i] - 4 : 0), y + 12, { align: c.numeric ? 'right' : 'left' });
      cx += cw[i];
    });
    y += headerH;

    // Data rows
    rows.forEach((r, idx) => {
      if (idx === rows.length - 1) {
        // last row is the Total row
        doc.setFillColor(217, 225, 242);
        doc.rect(tableX, y, tableW, rowH, 'F');
        doc.setFont('helvetica', 'bold');
      } else {
        doc.setFillColor(idx % 2 === 0 ? 255 : 248, idx % 2 === 0 ? 255 : 249, idx % 2 === 0 ? 255 : 250);
        doc.rect(tableX, y, tableW, rowH, 'F');
        doc.setFont('helvetica', 'normal');
      }
      doc.setTextColor(40, 40, 40);
      doc.setFontSize(9);
      cx = tableX + 4;
      columns.forEach((c, i) => {
        let v = r[i] ?? '';
        if (c.numeric && typeof v === 'number') {
          if (c.fmt === '$') v = '$' + round2(v).toLocaleString();
          else if (c.fmt === '%') v = (v * 100).toFixed(1) + '%';
          else if (c.fmt === 'pct') v = (v >= 0 ? '+' : '') + (v * 100).toFixed(1) + '%';
          else v = v.toLocaleString();
        } else if (c.fmt === '$' && v !== '') {
          v = '$' + round2(Number(v) || 0).toLocaleString();
        }
        const str = String(v);
        doc.text(str, cx + (c.numeric ? cw[i] - 4 : 0), y + 10, { align: c.numeric ? 'right' : 'left' });
        cx += cw[i];
      });
      // bottom border
      doc.setDrawColor(220, 220, 220);
      doc.line(tableX, y + rowH, tableX + tableW, y + rowH);
      y += rowH;
      // page break
      if (y > pageH - margin) {
        doc.addPage();
        y = margin;
      }
    });
    // outer border (using tracked tableTop so it's correct even after a page break)
    doc.setDrawColor(120, 120, 120);
    doc.rect(tableX, tableTop + titleH, tableW, y - (tableTop + titleH), 'S');
    return y + 6;
  }

  // ----- Country tables (continue on page 1, below charts) -----
  const ccG = groupBy(cc, r => r.Country || '(blank)');
  const cpG = groupBy(cp, r => r.Country || '(blank)');
  const cKeys = [...new Set([...ccG.keys(), ...cpG.keys()])].sort();

  let y = chartsY + chartH + 16;
  // Country current
  const bRows = cKeys.map(ct => {
    const c = ccG.get(ct) || [];
    return [ct, sumQty(c), round2(sumUSD(c)), totalU ? sumUSD(c) / totalU : 0];
  });
  const bTot = bRows.reduce((acc, r) => ({ q: acc.q + (r[1] || 0), u: acc.u + (r[2] || 0) }), { q: 0, u: 0 });
  bRows.push(['Total', bTot.q, round2(bTot.u), '']);
  y = drawTable(y, `Country breakdown — ${currLabel}`, [
    { label: 'Country', numeric: false },
    { label: 'Quantity', numeric: true },
    { label: 'Total USD', numeric: true, fmt: '$' },
    { label: '% of total', numeric: true, fmt: '%' },
  ], bRows);

  y += 6;
  // Country MoM
  const cRows = cKeys.map(ct => {
    const c = ccG.get(ct) || [], p = cpG.get(ct) || [];
    const cQ = sumQty(c), pQ = sumQty(p), cU = sumUSD(c), pU = sumUSD(p);
    return [ct, pQ, round2(pU), cQ, round2(cU), cQ - pQ, pQ ? (cQ - pQ) / pQ : null, round2(cU - pU), pU ? (cU - pU) / pU : null];
  });
  const cTot = cRows.reduce((acc, r) => ({
    pQ: acc.pQ + (r[1] || 0), pU: acc.pU + (r[2] || 0),
    cQ: acc.cQ + (r[3] || 0), cU: acc.cU + (r[4] || 0),
  }), { pQ: 0, pU: 0, cQ: 0, cU: 0 });
  cRows.push(['Total', cTot.pQ, round2(cTot.pU), cTot.cQ, round2(cTot.cU),
              cTot.cQ - cTot.pQ, cTot.pQ ? (cTot.cQ - cTot.pQ) / cTot.pQ : null,
              round2(cTot.cU - cTot.pU), cTot.pU ? (cTot.cU - cTot.pU) / cTot.pU : null]);
  y = drawTable(y, `Country MoM — ${currLabel} vs ${prevLabel}`, [
    { label: 'Country', numeric: false },
    { label: 'Qty (Prev)', numeric: true },
    { label: '$ (Prev)', numeric: true, fmt: '$' },
    { label: 'Qty (Curr)', numeric: true },
    { label: '$ (Curr)', numeric: true, fmt: '$' },
    { label: 'Qty Δ', numeric: true },
    { label: 'Qty %', numeric: true, fmt: 'pct' },
    { label: '$ Δ', numeric: true, fmt: '$' },
    { label: '$ %', numeric: true, fmt: 'pct' },
  ], cRows);

  // ----- Model-grade tables (page 2, side by side) -----
  doc.addPage();
  const mgField = FILTERS.mgMode === 'model' ? 'ModelDisplay' : 'ModelGrade';
  const mgLabel = FILTERS.mgMode === 'model' ? 'Model' : 'Model Grade';
  const mgCG = groupBy(cc, r => r[mgField] || '(blank)');
  const mgPG = groupBy(cp, r => r[mgField] || '(blank)');

  const halfW = (pageW - margin * 2 - 12) / 2;
  const dData = [...mgCG.keys()].sort((a, b) => sumQty(mgCG.get(b)) - sumQty(mgCG.get(a)))
    .map(k => { const v = mgCG.get(k); return [k, sumQty(v), round2(sumUSD(v))]; });
  const dTot = dData.reduce((acc, r) => ({ q: acc.q + (r[1] || 0), u: acc.u + (r[2] || 0) }), { q: 0, u: 0 });
  dData.push(['Total', dTot.q, round2(dTot.u)]);
  drawTable(margin, `Model-Grade — ${currLabel} (${mgLabel})`, [
    { label: mgLabel, numeric: false },
    { label: 'Quantity', numeric: true },
    { label: 'Total USD', numeric: true, fmt: '$' },
  ], dData, { x: margin, width: halfW });

  const eData = [...mgPG.keys()].sort((a, b) => sumQty(mgPG.get(b)) - sumQty(mgPG.get(a)))
    .map(k => { const v = mgPG.get(k); return [k, sumQty(v), round2(sumUSD(v))]; });
  const eTot = eData.reduce((acc, r) => ({ q: acc.q + (r[1] || 0), u: acc.u + (r[2] || 0) }), { q: 0, u: 0 });
  eData.push(['Total', eTot.q, round2(eTot.u)]);
  drawTable(margin, `Model-Grade — ${prevLabel} (${mgLabel})`, [
    { label: mgLabel, numeric: false },
    { label: 'Quantity', numeric: true },
    { label: 'Total USD', numeric: true, fmt: '$' },
  ], eData, { x: margin + halfW + 12, width: halfW });
}

async function exportZip(opts) {
  showOverlay('Building Excel files…');
  await new Promise(r=>setTimeout(r,30));
  try {
    // opts.ignoreCompany: export every company even when the picker has one selected
    const rows = activeRows({ ignoreCompany: !!(opts && opts.ignoreCompany) });
    const {curr, prev, currLabel, prevLabel} = splitByPeriod(rows);

    const compCurr = groupBy(curr, r=>r.CompanyName||'(blank)');
    const compPrev = groupBy(prev, r=>r.CompanyName||'(blank)');
    const keys = [...new Set([...compCurr.keys(), ...compPrev.keys()])].sort();

    // Single-company case: download the .xlsx directly, no zip wrapper
    if (keys.length === 1) {
      const company = keys[0];
      const wb = buildCompanyWorkbook(company, compCurr.get(company)||[], compPrev.get(company)||[], currLabel, prevLabel);
      const stamp = new Date().toISOString().split('T')[0];
      const safe = safeFilename(company);
      XLSX.writeFile(wb, `${safe}_Summary_${currLabel}_vs_${prevLabel}_${stamp}.xlsx`);
      return;
    }

    // Multi-company case: zip with all-company MoM + one .xlsx per company
    const zip = new JSZip();
    const folder = zip.folder('CompanyReports');

    // 1) All-company MoM summary
    const allMoM = buildAllCompanyMoMWorkbook(curr, prev, currLabel, prevLabel);
    folder.file(`All_Company_MoM_Summary_${currLabel}_vs_${prevLabel}.xlsx`, XLSX.write(allMoM,{type:'array',bookType:'xlsx'}));

    // 2) Per-company files (matches Python block layout)
    for (let i = 0; i < keys.length; i++) {
      const company = keys[i];
      // Update the overlay + yield so the browser can paint between companies
      // (a tight synchronous loop here is what makes the tab "not responding").
      showOverlay(`Building ${i+1} of ${keys.length}: ${company}…`);
      await new Promise(r => requestAnimationFrame(() => setTimeout(r, 0)));
      const safe = safeFilename(company);
      const wb = buildCompanyWorkbook(company, compCurr.get(company)||[], compPrev.get(company)||[], currLabel, prevLabel);
      folder.file(`${safe}_Summary_${currLabel}_vs_${prevLabel}.xlsx`, XLSX.write(wb,{type:'array',bookType:'xlsx'}));
    }

    showOverlay('Compressing…');
    const blob = await zip.generateAsync({type:'blob', updateCallback: meta => {
      showOverlay(`Compressing… ${Math.round(meta.percent)}%`);
    }});
    downloadBlob(blob, `CompanyReports_${currLabel}_vs_${prevLabel}.zip`);
  } catch (err) {
    console.error(err);
    alert('Export failed:\n'+err.message);
  } finally {
    hideOverlay();
  }
}

function buildAllCompanyMoMWorkbook(curr, prev, currLabel, prevLabel) {
  const compCurr = groupBy(curr, r=>r.CompanyName||'(blank)');
  const compPrev = groupBy(prev, r=>r.CompanyName||'(blank)');
  const keys = [...new Set([...compCurr.keys(), ...compPrev.keys()])].sort();
  const data = keys.map(k=>{
    const c=compCurr.get(k)||[], p=compPrev.get(k)||[];
    return {
      CompanyName:k,
      'Quantity (Prev)':sumQty(p), '$ (Prev)':round2(sumUSD(p)),
      'Quantity (Curr)':sumQty(c), '$ (Curr)':round2(sumUSD(c)),
      'Qty MoM Δ':sumQty(c)-sumQty(p),
      'Qty MoM %':sumQty(p) ? (sumQty(c)-sumQty(p))/sumQty(p) : null,
      '$ MoM Δ':round2(sumUSD(c)-sumUSD(p)),
      '$ MoM %':sumUSD(p) ? (sumUSD(c)-sumUSD(p))/sumUSD(p) : null,
    };
  });
  // total row
  data.push({
    CompanyName:'Total',
    'Quantity (Prev)':data.reduce((s,r)=>s+(r['Quantity (Prev)']||0),0),
    '$ (Prev)':round2(data.reduce((s,r)=>s+(r['$ (Prev)']||0),0)),
    'Quantity (Curr)':data.reduce((s,r)=>s+(r['Quantity (Curr)']||0),0),
    '$ (Curr)':round2(data.reduce((s,r)=>s+(r['$ (Curr)']||0),0)),
    'Qty MoM Δ':data.reduce((s,r)=>s+(r['Qty MoM Δ']||0),0),
    'Qty MoM %': null,
    '$ MoM Δ':round2(data.reduce((s,r)=>s+(r['$ MoM Δ']||0),0)),
    '$ MoM %': null,
  });
  const ws = XLSX.utils.json_to_sheet(data);
  ws['!cols'] = [{wch:30},{wch:14},{wch:14},{wch:14},{wch:14},{wch:12},{wch:12},{wch:14},{wch:12}];
  // number formats
  for (let r=1; r<=data.length; r++) {
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:1}), '#,##0');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:2}), '"$"#,##0.00');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:3}), '#,##0');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:4}), '"$"#,##0.00');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:5}), '#,##0');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:6}), '0.0%');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:7}), '"$"#,##0.00');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:8}), '0.0%');
  }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Summary');
  return wb;
}

function buildCompanyWorkbook(company, cc, cp, currLabel, prevLabel) {
  const wb = XLSX.utils.book_new();
  const ws = {};
  const mgField = FILTERS.mgMode === 'model' ? 'ModelDisplay' : 'ModelGrade';
  const mgLabel = FILTERS.mgMode === 'model' ? 'Model' : 'Model Grade';

  // ---------- Block A: Sales records (top-left, full-width across cols 0-8) ----------
  const aHeader = ['ID','SaleType','Location','CreatedAt','OrderStatus','Working(Qty)','Damaged(Qty)','Total(Qty)','Total(USD)'];
  const G_curr = groupBy(cc, r=>['ID','SaleType','Location','CreatedAt','OrderStatus'].map(k=>r[k]??'').join('||'));
  const aRows = [...G_curr.keys()].sort().map(k=>{
    const cs = G_curr.get(k)||[];
    const parts = k.split('||');
    parts[3] = fmtYYMMDD(parts[3]); // CreatedAt → YYMMDD
    return [...parts, qtyByCond(cs,'Working'), qtyByCond(cs,'Damaged'), sumQty(cs), round2(sumUSD(cs))];
  });
  const aTot = aRows.reduce((acc,r)=>({
    cW: acc.cW + (r[5]||0),
    cD: acc.cD + (r[6]||0),
    cT: acc.cT + (r[7]||0),
    cU: acc.cU + (r[8]||0),
  }), {cW:0,cD:0,cT:0,cU:0});
  const aRowsWithTotal = [...aRows, ['','','','','Total', aTot.cW, aTot.cD, aTot.cT, round2(aTot.cU)]];
  putAOA(ws, [aHeader, ...aRowsWithTotal], 0, 0);
  const aEnd = aRowsWithTotal.length; // last row index of A (0-indexed)

  // ---------- Block B: Country breakdown (current) — to the RIGHT of A, same starting row ----------
  // A occupies cols 0..8 (9 cols). B starts at row 0, col 10 (1-col gap at col 9).
  const bColStart = 10;
  const bHeader = ['Country','Quantity','Total(USD)','% of total'];
  const ccG = groupBy(cc, r=>r.Country||'(blank)');
  const totalU = sumUSD(cc);
  const bRows = [...ccG.keys()].sort().map(ct=>{
    const c = ccG.get(ct)||[];
    return [ct, sumQty(c), round2(sumUSD(c)), totalU?sumUSD(c)/totalU:0];
  });
  const bTot = bRows.reduce((acc,r)=>({q:acc.q+(r[1]||0), u:acc.u+(r[2]||0)}), {q:0,u:0});
  const bRowsWithTotal = [...bRows, ['Total', bTot.q, round2(bTot.u), '']];
  putAOA(ws, [bHeader, ...bRowsWithTotal], 0, bColStart);
  const bRowEnd = bRowsWithTotal.length; // header + data + total, starting at row 0

  // ---------- Block C: Country MoM — 2 rows BELOW B, same column 10 ----------
  const cRowStart = bRowEnd + 2; // 2-row gap below B (B occupies rows 0..bRowEnd-1)
  const cHeader = ['Country','Quantity (Prev)','$ (Prev)','Quantity (Curr)','$ (Curr)','Qty MoM Δ','Qty MoM %','$ MoM Δ','$ MoM %'];
  const cpG = groupBy(cp, r=>r.Country||'(blank)');
  const cKeys = [...new Set([...ccG.keys(), ...cpG.keys()])].sort();
  const cRows = cKeys.map(ct=>{
    const c=ccG.get(ct)||[], p=cpG.get(ct)||[];
    const cQ=sumQty(c),pQ=sumQty(p),cU=sumUSD(c),pU=sumUSD(p);
    return [ct, pQ, round2(pU), cQ, round2(cU), cQ-pQ, pQ?(cQ-pQ)/pQ:null, round2(cU-pU), pU?(cU-pU)/pU:null];
  });
  const cTot = cRows.reduce((acc,r)=>({pQ:acc.pQ+(r[1]||0),pU:acc.pU+(r[2]||0),cQ:acc.cQ+(r[3]||0),cU:acc.cU+(r[4]||0)}), {pQ:0,pU:0,cQ:0,cU:0});
  cRows.push(['Total', cTot.pQ, round2(cTot.pU), cTot.cQ, round2(cTot.cU), cTot.cQ-cTot.pQ, cTot.pQ?(cTot.cQ-cTot.pQ)/cTot.pQ:null, round2(cTot.cU-cTot.pU), cTot.pU?(cTot.cU-cTot.pU)/cTot.pU:null]);
  putAOA(ws, [cHeader, ...cRows], cRowStart, bColStart);
  const cRowEnd = cRowStart + cRows.length; // header + data + total

  // ---------- Blocks D and E: Model-grade summaries, below everything, side by side ----------
  const deStart = Math.max(aEnd, cRowEnd) + 3; // 3-row gap below the larger of A / C
  const dTitleRow = deStart;
  const dHeaderRow = deStart + 1;
  const eTitleRow = deStart;
  const eHeaderRow = deStart + 1;
  const dHeader = [mgLabel, 'Quantity', 'Total(USD)'];

  // D = current month model-grade
  const mgCG = groupBy(cc, r=>r[mgField]||'(blank)');
  const dData = [...mgCG.keys()].sort((a,b)=>sumQty(mgCG.get(b))-sumQty(mgCG.get(a)))
    .map(k=>{ const v=mgCG.get(k); return [k, sumQty(v), round2(sumUSD(v))]; });
  const dTot = dData.reduce((acc,r)=>({q:acc.q+(r[1]||0),u:acc.u+(r[2]||0)}),{q:0,u:0});
  dData.push(['Total', dTot.q, round2(dTot.u)]);
  ws[XLSX.utils.encode_cell({r:dTitleRow, c:0})]  = { v: `Model-Grade — Current Month (${currLabel})`, t: 's', s: XLSX_TITLE_STYLE };
  putAOA(ws, [dHeader, ...dData], dHeaderRow, 0);

  // E = previous month model-grade
  const mgPG = groupBy(cp, r=>r[mgField]||'(blank)');
  const eData = [...mgPG.keys()].sort((a,b)=>sumQty(mgPG.get(b))-sumQty(mgPG.get(a)))
    .map(k=>{ const v=mgPG.get(k); return [k, sumQty(v), round2(sumUSD(v))]; });
  const eTot = eData.reduce((acc,r)=>({q:acc.q+(r[1]||0),u:acc.u+(r[2]||0)}),{q:0,u:0});
  eData.push(['Total', eTot.q, round2(eTot.u)]);
  ws[XLSX.utils.encode_cell({r:eTitleRow, c:5})] = { v: `Model-Grade — Previous Month (${prevLabel})`, t: 's', s: XLSX_TITLE_STYLE };
  putAOA(ws, [dHeader, ...eData], eHeaderRow, 5);

  // ---------- Compute final range and column widths ----------
  const lastDataRow = Math.max(eHeaderRow + Math.max(dData.length, eData.length), cRowEnd - 1);
  const lastCol = Math.max(8, bColStart + cHeader.length - 1); // 18 (col 0..18)
  ws['!ref'] = XLSX.utils.encode_range({s:{r:0,c:0}, e:{r:lastDataRow, c:lastCol}});
  ws['!cols'] = [
    {wch:16}, {wch:12}, {wch:14}, {wch:10}, {wch:14}, {wch:12}, {wch:12}, {wch:12}, {wch:14}, // cols 0..8 (Block A)
    {wch:4},                                                                                   // col 9 (gap)
    {wch:16}, {wch:12}, {wch:14}, {wch:10},                                                   // cols 10..13 (Block B)
    {wch:14}, {wch:12}, {wch:12}, {wch:14}, {wch:12}                                          // cols 14..18 (Block C tail)
  ];

  // ---------- Number formats ----------
  // Block A: rows 1..aRowsWithTotal.length, cols 5..8
  for (let r=1; r<=aRowsWithTotal.length; r++) {
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:5}), '#,##0');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:6}), '#,##0');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:7}), '#,##0');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:8}), '"$"#,##0.00');
  }
  // Block B: rows 1..bRowsWithTotal.length, cols 11..13 (Quantity, Total$, % of total)
  for (let r=1; r<=bRowsWithTotal.length; r++) {
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:11}), '#,##0');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:12}), '"$"#,##0.00');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:13}), '0.00%');
  }
  // Block C: rows cRowStart+1..cRowStart+cRows.length, cols 11..18
  for (let r=cRowStart+1; r<=cRowStart+cRows.length; r++) {
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:11}), '#,##0');   // Qty (Prev)
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:12}), '"$"#,##0.00'); // $ (Prev)
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:13}), '#,##0');   // Qty (Curr)
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:14}), '"$"#,##0.00'); // $ (Curr)
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:15}), '#,##0');   // Qty Δ
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:16}), '0.0%');    // Qty %
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:17}), '"$"#,##0.00'); // $ Δ
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:18}), '0.0%');    // $ %
  }
  // Block D: cols 1..2
  for (let r=dHeaderRow+1; r<=dHeaderRow+dData.length; r++) {
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:1}), '#,##0');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:2}), '"$"#,##0.00');
  }
  // Block E: cols 6..7 (offset by 5 cols from D)
  for (let r=eHeaderRow+1; r<=eHeaderRow+eData.length; r++) {
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:6}), '#,##0');
    setCellNumFmt(ws, XLSX.utils.encode_cell({r:r,c:7}), '"$"#,##0.00');
  }

  // ---------- Borders + bold header/total rows ----------
  // Block A: header(row 0) + data + total, cols 0..8
  applyTableBorder(ws, 0, 0, aRowsWithTotal.length, 8);
  // Block B: header(row 0) + data + total, cols 10..13
  applyTableBorder(ws, 0, 10, bRowsWithTotal.length, 13);
  // Block C: header(cRowStart) + data + total, cols 10..18
  applyTableBorder(ws, cRowStart, 10, cRowStart+cRows.length, 18);
  // Block D: rows dHeaderRow..dHeaderRow+dData.length, cols 0..2
  applyTableBorder(ws, dHeaderRow, 0, dHeaderRow+dData.length, 2);
  // Block E: rows eHeaderRow..eHeaderRow+eData.length, cols 5..7
  applyTableBorder(ws, eHeaderRow, 5, eHeaderRow+eData.length, 7);

  XLSX.utils.book_append_sheet(wb, ws, 'Summary');
  return wb;
}

// Format a Date or string as YYMMDD (e.g. 2026-07-01 → "260701")
function fmtYYMMDD(d) {
  if (!d) return '';
  const dt = d instanceof Date ? d : new Date(d);
  if (isNaN(dt.getTime())) return String(d ?? '');
  const yy = String(dt.getFullYear()).slice(-2);
  const mm = String(dt.getMonth()+1).padStart(2,'0');
  const dd = String(dt.getDate()).padStart(2,'0');
  return `${yy}${mm}${dd}`;
}

// ---- Excel styling helpers (xlsx-js-style) ----
const XLSX_HEADER_STYLE = {
  font: { bold: true, color: { rgb: 'FFFFFF' } },
  fill: { fgColor: { rgb: '4472C4' } },
  alignment: { horizontal: 'center', vertical: 'center' },
  border: {
    top:    { style: 'thin', color: { rgb: '000000' } },
    bottom: { style: 'thin', color: { rgb: '000000' } },
    left:   { style: 'thin', color: { rgb: '000000' } },
    right:  { style: 'thin', color: { rgb: '000000' } },
  },
};
const XLSX_TOTAL_STYLE = {
  font: { bold: true },
  fill: { fgColor: { rgb: 'D9E1F2' } },
  border: {
    top:    { style: 'thin', color: { rgb: '000000' } },
    bottom: { style: 'thin', color: { rgb: '000000' } },
    left:   { style: 'thin', color: { rgb: '000000' } },
    right:  { style: 'thin', color: { rgb: '000000' } },
  },
};
const XLSX_TITLE_STYLE = {
  font: { bold: true, sz: 12, color: { rgb: '1F4E78' } },
};
const XLSX_BORDER = {
  top:    { style: 'thin', color: { rgb: '000000' } },
  bottom: { style: 'thin', color: { rgb: '000000' } },
  left:   { style: 'thin', color: { rgb: '000000' } },
  right:  { style: 'thin', color: { rgb: '000000' } },
};
// Shared style objects — xlsx-js-style only reads styles at write time, so cells
// can safely share references (the pre-existing code already shared font/fill
// sub-objects across cells). Sharing avoids a JSON deep-clone per cell.
const XLSX_BORDER_HEADER = Object.assign({}, XLSX_HEADER_STYLE, { border: XLSX_BORDER });
const XLSX_BORDER_TOTAL  = Object.assign({}, XLSX_TOTAL_STYLE,  { border: XLSX_BORDER });
const XLSX_BORDER_PLAIN  = { border: XLSX_BORDER };

function applyTableBorder(ws, r1, c1, r2, c2) {
  // First row of the range = header row (apply HEADER_STYLE if cell has content)
  // Last row of the range = total row (apply TOTAL_STYLE if cell has content)
  // All other cells in the range get just a border
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      if (!ws[addr]) ws[addr] = { v: '', t: 's' };
      if (r === r1) ws[addr].s = XLSX_BORDER_HEADER;
      else if (r === r2) ws[addr].s = XLSX_BORDER_TOTAL;
      else ws[addr].s = XLSX_BORDER_PLAIN;
    }
  }
}

function putAOA(ws, rows, startRow, startCol) {
  for (let r=0; r<rows.length; r++) {
    for (let c=0; c<rows[r].length; c++) {
      const addr = XLSX.utils.encode_cell({r:startRow+r, c:startCol+c});
      ws[addr] = { v: rows[r][c] ?? '', t: typeof rows[r][c] === 'number' ? 'n' : 's' };
    }
  }
}
function setCellNumFmt(ws, addr, fmt) {
  if (ws[addr]) ws[addr].z = fmt;
}
function round2(v){ return Math.round(v*100)/100; }

// ---- Snapshot -----------------------------------------------
let PAGE_HTML = null;
function capturePageHtml() {
  if (PAGE_HTML) return;
  PAGE_HTML = '<!DOCTYPE html>\n' + document.documentElement.outerHTML;
}

document.getElementById('snapshotBtn').addEventListener('click', downloadSnapshot);

function downloadSnapshot() {
  if (!PAGE_HTML) capturePageHtml();
  showOverlay('Building snapshot…');
  // Allow paint
  setTimeout(async () => {
    try {
      const data = {
        rows: RAW,
        skuNameMap: SKU_NAME_MAP,
        state: snapshotState(), fx:{rates:RATES,label:document.getElementById("fxStatus").textContent},
      };
      const json = JSON.stringify(data);
      const dataScript = `<script id="__snapshotData" type="application/json">${json.replace(/<\/script>/gi, '<\\/script>')}<\/script>`;
      // Inject the data script right after the <head> opening tag.
      let html = PAGE_HTML.replace(/<head>/i, () => '<head><base href="'+new URL('.',location.href).href+'">' + dataScript);
      const company = SELECTED_COMPANY || 'company';
      const cm = document.getElementById('currMonth').value;
      const pm = document.getElementById('prevMonth').value;
      const fname = `snapshot_${safeFilename(company)}_${cm}_vs_${pm}.html`;
      const blob = new Blob([html], {type:'text/html'});
      downloadBlob(blob, fname);
    } catch (err) {
      console.error(err);
      alert('Snapshot failed:\n'+err.message);
    } finally {
      hideOverlay();
    }
  }, 30);
}

// ---- Bootstrap ---------------------------------------------
function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(()=>URL.revokeObjectURL(url), 1000);
}

function showOverlay(msg){ document.getElementById('overlayMsg').textContent = msg; document.getElementById('overlay').classList.add('show'); }
function hideOverlay(){ document.getElementById('overlay').classList.remove('show'); }

// ---- Snapshot auto-bootstrap --------------------------------
if (IS_SNAPSHOT) {
  // data is already parsed (or needs to be re-parsed from JSON)
  // RAW rows are stored as-is; we need to make sure _date is a Date object
  if (RAW.length && typeof RAW[0]._date === 'string') {
    for (const r of RAW) {
      if (r._date && typeof r._date === 'string') r._date = new Date(r._date);
    }
  }
  buildAll({ embedded: true, rows: RAW, skuNameMap: SKU_NAME_MAP, state: SNAPSHOT_DATA.state });
}