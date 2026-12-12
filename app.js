/* System Report — quote price comparison UI (no framework, no build step). */
'use strict';

const $ = (s) => document.querySelector(s);
const $$ = (s) => [...document.querySelectorAll(s)];
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const STATUS = {
  increase: { text: '▲ Increase', cls: 'increase' }, decrease: { text: '▼ Decrease', cls: 'decrease' },
  same: { text: 'No change', cls: 'same' }, new: { text: 'New item', cls: 'new' }, missing: { text: 'Not quoted', cls: 'missing' },
  single: { text: 'One month only', cls: 'missing' }, noprice: { text: 'Price missing', cls: 'missing' },
};
/** Same order as the server/export: Increase, Decrease, No change, then the rest. */
const STATUS_RANK = { increase: 0, decrease: 1, same: 2, new: 3, single: 3, noprice: 3, missing: 4 };
const isRange = () => !$('#fCompareMode').checked;
const PAGE_SIZE = 100;
const BAD_FILENAME_CHARS = /[<>:"/\\|?*\x00-\x1F]/;

const state = {
  status: null,       // /api/status payload
  report: null,       // last /api/report result
  sort: { key: null, dir: 'asc' },   // null = server order (Increase, Decrease, No change, …)
  page: 1,
  view: 'report',
  pollTimer: null,
  reqId: 0,
};

// ------------------------------------------------------------------ utilities
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const money = (v) => (v === null || v === undefined ? '—' : `$${v.toFixed(2)}`);
const signed = (v, suffix = '', prefix = '') => (v === null || v === undefined ? '—' : `${v > 0 ? '+' : v < 0 ? '−' : ''}${prefix}${Math.abs(v).toFixed(2)}${suffix}`);
const periodLabel = (p) => `${MONTHS[+p.slice(5, 7) - 1]} ${p.slice(0, 4)}`;
const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };

/** fetch wrapper: JSON in/out with readable errors (err.fields = per-field messages). */
async function api(path, opts = {}) {
  // Phone / website version: no server, requests are answered on the device (src/web/bridge.js).
  if (window.SRLocal) return window.SRLocal.api(path, opts);
  let res;
  try {
    res = await fetch(path, {
      method: opts.method || 'GET',
      headers: opts.raw ? { 'Content-Type': 'application/octet-stream' } : opts.body ? { 'Content-Type': 'application/json' } : undefined,
      body: opts.raw || (opts.body ? JSON.stringify(opts.body) : undefined),
    });
  } catch {
    banner('Cannot reach the System Report service. Close this window and open the app again.');
    throw new Error('Cannot reach the System Report service.');
  }
  banner(null);
  let data = null;
  try { data = await res.json(); } catch { /* empty body */ }
  if (!res.ok) {
    const err = new Error((data && data.error) || `Request failed (${res.status}).`);
    err.fields = data && data.fields;
    err.status = res.status;
    throw err;
  }
  return data;
}

function toast(msg, kind = 'info', ms = 3800) {
  const el = document.createElement('div');
  el.className = `toast ${kind}`;
  el.textContent = msg;
  $('#toasts').appendChild(el);
  setTimeout(() => el.remove(), ms);
}

function banner(msg, kind) {
  const b = $('#banner');
  if (!msg) { b.classList.add('hidden'); return; }
  b.className = `banner ${kind === 'warn' ? 'warn' : ''}`;
  b.textContent = msg;
}

/** Show/clear the error text under a field and mark the field red. scope = container element. */
function setFieldError(scope, name, msg) {
  const el = scope.querySelector(`.err[data-for="${name}"]`);
  if (!el) return;
  el.textContent = msg || '';
  const field = el.closest('.f, .field');
  if (field) field.classList.toggle('invalid', !!msg);
}

function fillSelect(sel, items, allText) {
  const prev = sel.value;
  sel.innerHTML = (allText ? `<option value="">${esc(allText)}</option>` : '') +
    items.map((i) => (typeof i === 'string' ? `<option>${esc(i)}</option>` : `<option value="${esc(i.value)}">${esc(i.label)}</option>`)).join('');
  if ([...sel.options].some((o) => o.value === prev)) sel.value = prev;
}

// ------------------------------------------------------------------ status / data file
async function refreshStatus() {
  const st = await api('/api/status');
  state.status = st;
  $('#version').textContent = `v${st.version}`;
  $('#reportsDir').textContent = `Saved to: ${st.reportsDir}`;
  renderFileInfo();

  const d = st.data;
  $('#loadingData').classList.toggle('hidden', !st.loading);
  $('#loadingMsg').textContent = `Reading "${st.loading}"… large files take a few seconds.`;
  $('#noData').classList.toggle('hidden', !!(st.loading || d.loaded));
  $('#noDataMsg').textContent = st.loadError
    ? `The last file could not be loaded: ${st.loadError}`
    : 'Choose your quote Excel file (with the "Data" sheet) to start.';
  $('#reportBody').classList.toggle('hidden', !!(st.loading || !d.loaded));
  $('#openExport').disabled = !d.loaded || !!st.loading;

  // Keep polling while the server is still reading the workbook.
  clearTimeout(state.pollTimer);
  if (st.loading) state.pollTimer = setTimeout(() => refreshStatus().then(() => state.status.data.loaded && !state.status.loading && setupFilters(true)).catch(() => {}), 1000);
  return st;
}

function renderFileInfo() {
  const st = state.status, d = st.data;
  if (d.loaded) {
    $('#fileBadge').innerHTML = `<b>${esc(d.fileName)}</b>${d.rows.toLocaleString()} rows · ${esc(d.periods[0].label)} – ${esc(d.periods[d.periods.length - 1].label)}`;
    $('#fileInfo').innerHTML = `<dl class="kv">
      <dt>File</dt><dd>${esc(d.fileName)}</dd><dt>Location</dt><dd>${esc(d.file)}</dd>
      <dt>Sheet</dt><dd>${esc(d.sheet)}</dd><dt>Data rows</dt><dd>${d.rows.toLocaleString()}</dd>
      <dt>Price lines</dt><dd>${d.lines.toLocaleString()} (item × supplier)</dd>
      <dt>Months</dt><dd>${esc(d.periods[0].label)} – ${esc(d.periods[d.periods.length - 1].label)} (${d.periods.length})</dd>
      <dt>Suppliers</dt><dd>${d.options.supplier.length}</dd>
      <dt>Loaded</dt><dd>${new Date(d.loadedAt).toLocaleString()}</dd></dl>`;
  } else {
    $('#fileBadge').innerHTML = st.loading ? `<b>Loading…</b>${esc(st.loading)}` : '<b>No file loaded</b>Go to “Data file”.';
    $('#fileInfo').innerHTML = `<p class="empty">${st.loadError ? esc(st.loadError) : 'No file loaded yet.'}</p>`;
  }
  $('#reloadFile').disabled = !d.loaded || !!st.loading;
  $('#openSource').disabled = !d.loaded;
  const warns = [...(st.configWarnings || []), ...(d.warnings || [])];
  $('#warnCard').classList.toggle('hidden', !warns.length);
  $('#warnList').innerHTML = warns.map((w) => `<li>${esc(w)}</li>`).join('');
}

async function loadByPath(p) {
  const form = $('#pathForm');
  setFieldError(form, 'path', '');
  const value = (p ?? form.path.value).trim().replace(/^"(.*)"$/, '$1');
  if (!value) { setFieldError(form, 'path', 'Enter the full path of the Excel file.'); form.path.focus(); return; }
  if (!/\.(xlsx|xlsm)$/i.test(value)) { setFieldError(form, 'path', 'The path must end with .xlsx or .xlsm.'); form.path.focus(); return; }
  await runLoad(() => api('/api/load', { method: 'POST', body: { path: value } }), value.split(/[\\/]/).pop(), (e) => setFieldError(form, 'path', e.message));
}

async function uploadFile(file) {
  if (!file) return;
  if (!/\.(xlsx|xlsm)$/i.test(file.name)) { toast('Please choose an Excel workbook (.xlsx or .xlsm).', 'error'); return; }
  if (file.size > 150 * 1024 * 1024) { toast('That file is larger than 150 MB.', 'error'); return; }
  await runLoad(() => api(`/api/upload?name=${encodeURIComponent(file.name)}`, { method: 'POST', raw: file }), file.name);
}

/** Shared flow for loading a workbook: show progress, then refresh everything. */
async function runLoad(fn, name, onError) {
  $('#loadingData').classList.remove('hidden');
  $('#loadingMsg').textContent = `Reading "${name}"… large files take a few seconds.`;
  $('#reportBody').classList.add('hidden');
  $('#noData').classList.add('hidden');
  const btns = $$('#reloadFile, #pathForm button');
  btns.forEach((b) => { b.disabled = true; });
  toast(`Loading ${name}…`);
  try {
    await fn();
    await refreshStatus();
    setupFilters(true);
    toast(`Loaded ${name}.`, 'success');
    showView('report');
  } catch (e) {
    if (onError) onError(e);
    toast(e.message, 'error', 8000);
    await refreshStatus().catch(() => {});
    if (state.status && state.status.data.loaded) setupFilters(false);
  } finally {
    btns.forEach((b) => { b.disabled = false; });
  }
}

// ------------------------------------------------------------------ filters
/** Populate filter dropdowns from the loaded data. reset=true selects the latest month. */
function setupFilters(reset) {
  const d = state.status.data;
  if (!d.loaded) return;
  const f = $('#filters');
  fillSelect(f.year, d.years.map((y) => ({ value: y, label: y })));
  if (reset || !d.years.includes(f.year.value)) f.year.value = d.years[d.years.length - 1];
  fillMonths(reset);
  // Range mode: From / To lists contain every month in the file. Default = all months of the latest year.
  const all = d.periods.map((p) => ({ value: p.value, label: p.label }));
  fillSelect(f.from, all);
  fillSelect(f.to, all);
  if (reset || !f.from.value) f.from.value = d.periods.find((p) => p.value.startsWith(d.years[d.years.length - 1])).value;
  if (reset || !f.to.value) f.to.value = d.periods[d.periods.length - 1].value;
  applyMode();
  fillSelect(f.orderList, d.options.orderList, 'All order lists');
  fillSelect(f.store, d.options.store, 'All stores');
  fillSelect(f.cat, d.options.cat, 'All categories');
  $('#supplierList').innerHTML = d.options.supplier.map((s) => `<option value="${esc(s)}">`).join('');
  if (reset) { f.supplier.value = ''; f.search.value = ''; f.minPct.value = ''; f.status.value = 'all'; f.orderList.value = ''; f.store.value = ''; f.cat.value = ''; }
  runReport();
}

/** Month list = months that have data in the chosen year; compare list = all other months. */
function fillMonths(pickLatest) {
  const f = $('#filters');
  const d = state.status.data;
  const months = d.periods.filter((p) => p.value.startsWith(f.year.value)).map((p) => ({ value: p.value.slice(5), label: MONTHS[+p.value.slice(5) - 1] }));
  fillSelect(f.month, months);
  if (pickLatest || !months.some((m) => m.value === f.month.value)) f.month.value = months.length ? months[months.length - 1].value : '';
  fillCompare();
}

function fillCompare() {
  const f = $('#filters');
  const cur = `${f.year.value}-${f.month.value}`;
  const others = state.status.data.periods.filter((p) => p.value !== cur).reverse();
  const prev = f.compare.value;
  f.compare.innerHTML = `<option value="">Previous month</option>` + others.map((p) => `<option value="${p.value}">${esc(p.label)}</option>`).join('');
  if (others.some((p) => p.value === prev)) f.compare.value = prev;
}

/** Show the fields for the chosen mode and the status options that apply to it. */
function applyMode() {
  const f = $('#filters');
  const range = isRange();
  f.classList.toggle('range', range);
  [...f.status.options].forEach((o) => {
    const hide = o.dataset.mode && o.dataset.mode !== (range ? 'range' : 'compare');
    o.hidden = hide; o.disabled = hide;
  });
  if (f.status.selectedOptions[0] && f.status.selectedOptions[0].disabled) f.status.value = 'all';
  state.sort = { key: null, dir: 'asc' };
}

/** Read and validate the filter form. Returns filters or null (errors shown inline). */
function readFilters() {
  const f = $('#filters');
  const d = state.status.data;
  ['year', 'month', 'compare', 'from', 'to', 'supplier', 'orderList', 'store', 'cat', 'minPct'].forEach((n) => setFieldError(f, n, ''));
  let ok = true;
  const range = isRange();
  if (range && f.from.value && f.to.value && f.from.value > f.to.value) {
    setFieldError(f, 'to', '"To month" must be the same as or after "From month".'); ok = false;
  }
  const supplier = f.supplier.value.trim();
  if (supplier && !d.options.supplier.includes(supplier)) {
    // Accept a case-insensitive exact match, otherwise ask the user to pick from the list.
    const hit = d.options.supplier.find((s) => s.toLowerCase() === supplier.toLowerCase());
    if (hit) f.supplier.value = hit;
    else { setFieldError(f, 'supplier', 'No supplier with this name. Pick one from the list.'); ok = false; }
  }
  const minRaw = f.minPct.value.trim();
  if (f.minPct.validity.badInput || (minRaw && (!Number.isFinite(+minRaw) || +minRaw < 0 || +minRaw > 10000))) {
    setFieldError(f, 'minPct', 'Enter a number from 0 to 10000.'); ok = false;
  }
  if (!range && !f.month.value) { setFieldError(f, 'month', 'No months with data in this year.'); ok = false; }
  if (!ok) return null;
  const period = range
    ? { mode: 'range', from: f.from.value, to: f.to.value }
    : { mode: 'compare', year: f.year.value, month: f.month.value, compare: f.compare.value || undefined };
  return {
    ...period,
    supplier: f.supplier.value.trim(), orderList: f.orderList.value, store: f.store.value, cat: f.cat.value,
    status: f.status.value, search: f.search.value.trim(), minPct: minRaw === '' ? undefined : +minRaw,
  };
}

async function runReport() {
  const filters = readFilters();
  if (!filters) return;
  const id = ++state.reqId;            // ignore out-of-order responses
  $('#tableWrap').style.opacity = '.5';
  try {
    const r = await api('/api/report', { method: 'POST', body: { filters } });
    if (id !== state.reqId) return;
    state.report = r;
    state.page = 1;
    renderReport();
  } catch (e) {
    if (id !== state.reqId) return;
    if (e.fields) Object.entries(e.fields).forEach(([k, v]) => setFieldError($('#filters'), k, v));
    toast(e.message, 'error', 6000);
  } finally {
    if (id === state.reqId) $('#tableWrap').style.opacity = '';
  }
}

// ------------------------------------------------------------------ rendering
function renderReport() {
  const r = state.report;
  const s = r.summary;
  $('#reportSub').textContent = r.mode === 'range' ? `Months ${r.periodText} · change = first month → last month quoted` : r.periodText;
  const st = $('#filters').status.value;
  const card = (key, num, label, cls = '') =>
    `<button type="button" class="stat ${key === st ? 'on' : ''}" data-status="${key}"><b class="${cls}">${num}</b><span>${label}</span></button>`;
  $('#stats').innerHTML =
    card('all', s.total.toLocaleString(), 'All items') +
    card('increase', s.increase, '▲ Price increased', 'up') +
    card('decrease', s.decrease, '▼ Price decreased', 'down') +
    card('same', s.same.toLocaleString(), 'No change') +
    (r.mode === 'range'
      ? card('single', s.single, 'Quoted in one month only')
      : card('new', s.new, 'New items', 'newc') + card('missing', s.missing, 'Not quoted this month')) +
    `<div class="stat static"><b class="${s.avgPct > 0 ? 'up' : s.avgPct < 0 ? 'down' : ''}">${signed(s.avgPct, '%')}</b><span>Average change</span></div>`;
  renderTable();
  renderSuppliers();
}

/** Value used for sorting a column ("m:2026-07" = price of that month). */
function sortValue(row, key) {
  if (key === 'status') return STATUS_RANK[row.status];
  if (key.startsWith('m:')) return row.months ? row.months[key.slice(2)] ?? null : null;
  return row[key];
}

function sortedRows() {
  const { key, dir } = state.sort;
  if (!key) return state.report.rows;          // server order: Increase → Decrease → No change → …
  const m = dir === 'asc' ? 1 : -1;
  return [...state.report.rows].sort((a, b) => {
    const x = sortValue(a, key), y = sortValue(b, key);
    if (x === null || x === undefined) return 1;   // blanks always last
    if (y === null || y === undefined) return -1;
    return (typeof x === 'number' ? x - y : String(x).localeCompare(String(y), undefined, { sensitivity: 'base' })) * m;
  });
}

function renderTable() {
  const r = state.report;
  const rows = sortedRows();
  const pages = Math.max(1, Math.ceil(rows.length / PAGE_SIZE));
  state.page = Math.min(state.page, pages);
  const start = (state.page - 1) * PAGE_SIZE;
  const pageRows = rows.slice(start, start + PAGE_SIZE);
  // [key, header, numeric?, extra class]
  const priceCols = r.mode === 'range'
    ? [...r.months.map((m) => [`m:${m.value}`, m.label.replace(' 20', ' ’'), 1, 'mcol']), ['monthsCount', 'Months', 1], ['totalPrice', 'Total', 1], ['avgPrice', 'Average', 1]]
    : [['prevPrice', r.compareLabel, 1], ['curPrice', r.currentLabel, 1]];
  const cols = [
    ['item', 'Item name'], ['supplier', 'Supplier name'], ...priceCols,
    ['diff', r.mode === 'range' ? 'Change ($) first→last' : 'Change ($)', 1], ['pct', r.mode === 'range' ? 'Change (%) first→last' : 'Change (%)', 1], ['status', 'Status'],
  ];
  const th = cols.map(([k, l, n, c]) => `<th class="sort ${n ? 'num' : ''} ${c || ''}" data-key="${k}" ${state.sort.key === k ? `data-dir="${state.sort.dir}"` : ''}>${esc(l)}</th>`).join('');
  const cell = (x, k) => {
    if (k.startsWith('m:')) return money(x.months[k.slice(2)] ?? null);
    if (k === 'monthsCount') return String(x.monthsCount);
    return money(x[k]);
  };
  const body = pageRows.map((x, i) => {
    const s = STATUS[x.status];
    const tone = x.status === 'increase' ? 'up' : x.status === 'decrease' ? 'down' : '';
    return `<tr>
      <td class="num muted">${start + i + 1}</td>
      <td class="item">${esc(x.item)}${x.unit || x.itemNo ? `<br><small class="muted">${esc([x.artNo, x.itemNo, x.unit].filter(Boolean).join(' · '))}</small>` : ''}</td>
      <td class="sup">${esc(x.supplier)}</td>
      ${priceCols.map(([k, , , c]) => `<td class="num ${c || ''}">${cell(x, k)}</td>`).join('')}
      <td class="num ${tone}">${signed(x.diff, '', '$')}</td><td class="num ${tone}">${signed(x.pct, '%')}</td>
      <td><span class="badge ${s.cls}">${s.text}</span></td></tr>`;
  }).join('');
  $('#tableWrap').innerHTML = rows.length
    ? `<table><thead><tr><th class="num">#</th>${th}</tr></thead><tbody>${body}</tbody></table>`
    : '<p class="empty">No items match these filters. Try clearing some filters.</p>';
  $('#tableTitle').textContent = `Items (${rows.length.toLocaleString()})`;
  $('#rowInfo').textContent = rows.length ? `Showing ${start + 1}–${start + pageRows.length} of ${rows.length.toLocaleString()}` : '';
  const pager = pages > 1
    ? `<button class="btn small" data-page="${state.page - 1}" ${state.page === 1 ? 'disabled' : ''}>‹ Prev</button><span>Page ${state.page} / ${pages}</span><button class="btn small" data-page="${state.page + 1}" ${state.page === pages ? 'disabled' : ''}>Next ›</button>`
    : '';
  $('#pagerTop').innerHTML = pager;
  $('#pagerBottom').innerHTML = pager;
}

function renderSuppliers() {
  const list = state.report.suppliers;
  const range = state.report.mode === 'range';
  if (!list.length) { $('#supplierWrap').innerHTML = '<p class="empty">No suppliers in this selection.</p>'; return; }
  $('#supplierWrap').innerHTML = `<table><thead><tr><th>Supplier</th><th class="num">Items</th><th class="num">▲ Increased</th><th class="num">▼ Decreased</th>
    <th class="num">No change</th><th class="num">${range ? 'One month only' : 'New'}</th><th class="num">Avg. change</th><th></th></tr></thead><tbody>${
    list.slice(0, 50).map((s) => `<tr><td class="sup">${esc(s.supplier)}</td><td class="num">${s.total}</td>
      <td class="num ${s.increase ? 'up' : ''}">${s.increase}</td><td class="num ${s.decrease ? 'down' : ''}">${s.decrease}</td>
      <td class="num">${s.same}</td><td class="num">${range ? s.single : s.new}</td>
      <td class="num ${s.avgPct > 0 ? 'up' : s.avgPct < 0 ? 'down' : ''}">${signed(s.avgPct, '%')}</td>
      <td><button class="link" data-supplier="${esc(s.supplier)}">Filter</button></td></tr>`).join('')
  }</tbody></table>${list.length > 50 ? `<p class="muted small">Showing the 50 suppliers with the most price changes of ${list.length}. The Excel export includes all.</p>` : ''}`;
}

// ------------------------------------------------------------------ export
/** target = 'report' (month report from the data file) or 'docs' (Compare files page). */
async function openExport(target = 'report') {
  // Make sure the table (and so the export) reflects the filters as they are now,
  // e.g. when Export is clicked right after typing in Search.
  if (target === 'report') { await runReport(); if (!readFilters()) { toast('Please fix the highlighted filters first.', 'error'); return; } }
  const r = target === 'docs' ? docs.result : state.report;
  if (!r) return;
  if (!r.rows.length) { toast('There are no items to export.', 'error'); return; }
  const mode = target === 'docs' ? 'docs' : r.mode;
  const form = $('#exportForm');
  if (form.dataset.target !== mode) form.dataset.auto = '1';
  form.dataset.target = mode;
  if (!form.title.value || form.dataset.auto === '1') {
    const first = (r.months || [])[0], last = (r.months || []).slice(-1)[0];
    const supplier = target === 'docs' ? (docs.new.supplier || docs.old.supplier).replace(/^\d+\s*-?\s*/, '') : '';
    form.title.value = (mode === 'docs'
      ? `${supplier ? `${supplier} ` : ''}price comparison ${r.currentLabel} vs ${r.compareLabel}`
      : r.mode === 'range'
        ? `Price report ${first.label} - ${last.label}`
        : `Price comparison ${r.currentLabel} vs ${r.compareLabel}`).replace(/[<>:"/\\|?*]/g, '-').slice(0, 80);
    form.dataset.auto = '1';
  }
  // Column choices depend on the mode; keep the user's ticks when the mode didn't change.
  const box = $('#columnChecks');
  if (box.dataset.mode !== mode) {
    const docLabels = { artNo: 'WS No.', itemNo: 'Article No.', supplier: 'Supplier' };
    box.innerHTML = state.status.columns.filter((c) => c.modes.includes(mode)).map((c) =>
      `<label><input type="checkbox" value="${c.key}" ${c.def || (mode === 'docs' && ['artNo', 'itemNo', 'unit'].includes(c.key)) ? 'checked' : ''}> ${esc((mode === 'docs' && docLabels[c.key]) || c.label)}</label>`).join('');
    box.dataset.mode = mode;
  }
  $('#exportScope').textContent = mode === 'docs'
    ? `${r.rows.length.toLocaleString()} item(s) · ${r.periodText} · all items of both lists. Order: Increase → Decrease → No change → others.`
    : `${r.rows.length.toLocaleString()} item(s) · ${r.periodText} · uses the filters currently applied. Order: Increase → Decrease → No change.`;
  form.querySelectorAll('.err').forEach((e) => setFieldError(form, e.dataset.for, ''));
  updateCounter();
  $('#exportDlg').showModal();
  form.title.focus();
}

function updateCounter() {
  const i = $('#eTitle');
  $('[data-count="eTitle"]').textContent = `${i.value.length}/80`;
}

async function onExport(ev) {
  ev.preventDefault();
  const form = $('#exportForm');
  const title = form.title.value.trim();
  const preparedBy = form.preparedBy.value.trim();
  const format = (form.querySelector('input[name=format]:checked') || {}).value;
  const columns = $$('#columnChecks input:checked').map((c) => c.value);
  const errors = {};
  if (!title) errors.title = 'Please enter a report title.';
  else if (BAD_FILENAME_CHARS.test(title)) errors.title = 'Title cannot contain any of these characters: < > : " / \\ | ? *';
  else if (/^[. ]+$/.test(title)) errors.title = 'Title must contain letters or numbers.';
  if (preparedBy.length > 60) errors.preparedBy = 'Name must be 60 characters or fewer.';
  if (!format) errors.format = 'Choose a format.';
  if (!columns.some((c) => c !== 'no')) errors.columns = 'Select at least one column.';
  ['title', 'preparedBy', 'format', 'columns'].forEach((k) => setFieldError(form, k, errors[k]));
  if (Object.keys(errors).length) return;

  const isDocs = form.dataset.target === 'docs';
  let path, body;
  if (isDocs) {
    const err = docsInputError();
    if (err || !docs.old || !docs.new) { $('#exportDlg').close(); toast(err || 'Add both lists first.', 'error'); return; }
    path = '/api/docs/export';
    body = { old: docPayload(docs.old), new: docPayload(docs.new), title, preparedBy, format, columns };
  } else {
    const filters = readFilters();
    if (!filters) { $('#exportDlg').close(); toast('Please fix the highlighted filters first.', 'error'); return; }
    path = '/api/export';
    body = { filters, title, preparedBy, format, columns };
  }
  const btn = $('#exportBtn');
  btn.disabled = true; btn.textContent = 'Saving…';
  try {
    const out = await api(path, { method: 'POST', body });
    $('#exportDlg').close();
    toast(`Saved "${out.fileName}" (${out.rows} items).`, 'success', 6000);
    api('/api/open', { method: 'POST', body: { name: out.fileName } }).catch(() => {});
  } catch (e) {
    if (e.fields) Object.entries(e.fields).forEach(([k, v]) => setFieldError(form, k, v));
    toast(e.message, 'error', 7000);
  } finally {
    btn.disabled = false; btn.textContent = 'Save report';
  }
}

// ------------------------------------------------------------------ compare files
const DOC_EXT = /\.(pdf|xlsx|xlsm|csv|png|jpe?g|webp|bmp|tiff?|gif)$/i;
const IMG_EXT = /\.(png|jpe?g|webp|bmp|tiff?|gif)$/i;
const SLOT_NAME = { old: 'Previous list', new: 'New list' };
const docs = {
  old: null, new: null,         // { name, kind, supplier, month, label, rows[], warnings[] }
  both: null,                   // last "one picture with both lists": { file, splitAt }
  result: null,                 // last /api/docs/compare result
  filter: 'all',
  reqId: 0,
  gen: { old: 0, new: 0 },      // bumped on every load into a slot; stale results are ignored
  busyBoth: false,
};

/** Check a dropped file before sending it. Returns an error message or ''. */
function docFileError(file, imageOnly) {
  if (!file) return 'No file was dropped.';
  if (/\.xls$/i.test(file.name)) return 'Old .xls files are not supported. Open it in Excel and save as .xlsx first.';
  if (imageOnly && !IMG_EXT.test(file.name)) return 'This box is for one picture that shows both lists. Drop PDF or Excel files into the Previous / New boxes below.';
  if (!DOC_EXT.test(file.name)) return `"${file.name}" is not supported. Use PDF, Excel (.xlsx), CSV or a picture (PNG, JPG, WEBP).`;
  if (!file.size) return 'The file is empty.';
  if (file.size > 60 * 1024 * 1024) return 'The file is larger than 60 MB.';
  return '';
}

const readDocFile = (file, split) =>
  api(`/api/docs/read?name=${encodeURIComponent(file.name)}&split=${encodeURIComponent(split)}`, { method: 'POST', raw: file }).then((r) => r.docs);

/** Turn a server document into slot state (rows copied so they can be edited). */
function toSlotDoc(d) {
  const shortName = d.name.replace(/\.[^.]+$/, '').slice(0, 40);
  return {
    name: d.name, kind: d.kind, supplier: d.supplier || '', month: d.month || null,
    label: d.month ? d.month.label : shortName,
    rows: d.rows.map((r) => ({ ws: r.ws || '', item: r.item, article: r.article || '', unit: r.unit || '', price: r.price ?? null, check: !!r.check })),
    warnings: d.warnings || [],
  };
}

function setSlotBusy(slot, msg) {
  const el = $(`#slot-${slot}`);
  el.querySelector('.slot-busy').classList.toggle('hidden', !msg);
  el.querySelector('.slot-busy span').textContent = msg || '';
  el.querySelector('.drop').classList.toggle('hidden', !!msg);
  if (msg) el.querySelector('.slot-err').textContent = '';
}
const busyText = (file) => (IMG_EXT.test(file.name) ? `Reading the text in “${file.name}”… pictures take 10–30 seconds.` : `Reading “${file.name}”…`);

async function loadSlot(slot, file) {
  const err = docFileError(file);
  const errEl = $(`#slot-${slot} .slot-err`);
  if (err) { errEl.textContent = err; return; }
  const gen = ++docs.gen[slot];
  setSlotBusy(slot, busyText(file));
  try {
    const list = await readDocFile(file, 'none');
    if (gen !== docs.gen[slot]) return;           // another file was dropped meanwhile
    const d = list[0];
    if (!d || !d.rows.length) throw new Error(`No prices were found in “${file.name}”. Make sure it is a price list with item names and prices.`);
    docs[slot] = toSlotDoc(d);
    docs.both = null;
    orderByMonth(true);
  } catch (e) {
    if (gen !== docs.gen[slot]) return;
    setSlotBusy(slot, null);
    errEl.textContent = e.message;
    return;
  }
  setSlotBusy(slot, null);
  renderSlots();
  runDocsCompare();
}

/** One picture with both lists: split it, read both halves, put the older month in "Previous". */
async function loadBoth(file, split = 'auto') {
  const err = docFileError(file, true);
  setFieldError($('#splitRow'), 'splitAt', '');
  if (err) { toast(err, 'error', 7000); return; }
  if (docs.busyBoth) { toast('Still reading the previous picture. Please wait.', 'info'); return; }
  docs.busyBoth = true;
  const gens = { old: ++docs.gen.old, new: ++docs.gen.new };
  const current = () => gens.old === docs.gen.old && gens.new === docs.gen.new;
  ['old', 'new'].forEach((s) => setSlotBusy(s, busyText(file)));
  $('#resplit').disabled = true;
  $('#dropBoth').classList.add('disabled');
  try {
    const list = await readDocFile(file, split);
    if (!current()) return;                       // a file was dropped into a box meanwhile
    if (list.length < 2) throw new Error('Could not find two lists in this picture. Drop each list into its own box instead.');
    const [left, right] = list.map(toSlotDoc);
    if (!left.rows.length && !right.rows.length) throw new Error('No prices were found in this picture. Use a sharper screenshot (zoom in so the text is bigger).');
    left.label = left.month ? left.month.label : 'Left list';
    right.label = right.month ? right.month.label : 'Right list';
    docs.old = left; docs.new = right;
    docs.both = { file, splitAt: list[0].splitAt };
    if (!orderByMonth(false) && !(left.month && right.month)) {
      toast('Could not tell which list is older: the left list is used as “Previous”. Use Swap if that is wrong.', 'info', 8000);
    }
    $('#splitAt').value = docs.both.splitAt ?? 50;
  } catch (e) {
    if (current()) toast(e.message, 'error', 8000);
  } finally {
    docs.busyBoth = false;
    $('#resplit').disabled = false;
    $('#dropBoth').classList.remove('disabled');
    ['old', 'new'].forEach((s) => { if (gens[s] === docs.gen[s]) setSlotBusy(s, null); });
  }
  if (!current()) return;
  renderSlots();
  runDocsCompare();
}

/** If both lists have a month and "Previous" is the newer one, swap them. Returns true if swapped. */
function orderByMonth(announce) {
  const o = docs.old, n = docs.new;
  if (!o || !n || !o.month || !n.month || o.month.key <= n.month.key) return false;
  docs.old = n; docs.new = o;
  if (announce) toast(`Swapped so the older month (${n.month.label}) is “Previous”.`);
  return true;
}

function renderSlots() {
  for (const slot of ['old', 'new']) {
    const d = docs[slot];
    const el = $(`#slot-${slot}`);
    el.querySelector('[data-clear]').classList.toggle('hidden', !d);
    el.querySelector('.drop').classList.toggle('compact', !!d);
    const info = el.querySelector('.slot-info');
    if (!d) { info.innerHTML = ''; continue; }
    const check = d.rows.filter((r) => r.check).length;
    const kind = { pdf: 'PDF', excel: 'Excel', csv: 'CSV', image: 'Picture (text recognition)' }[d.kind] || d.kind;
    info.innerHTML = `
      <div class="field"><label>Name used in the report</label>
        <input class="slot-label" maxlength="40" value="${esc(d.label)}" data-slot="${slot}">
        <span class="err" data-for="label-${slot}"></span></div>
      <dl class="kv">
        <dt>File</dt><dd>${esc(d.name)} <span class="muted">· ${esc(kind)}</span></dd>
        <dt>Supplier</dt><dd>${esc(d.supplier || '—')}</dd>
        <dt>Month</dt><dd>${esc(d.month ? d.month.label : 'not found in the file')}</dd>
        <dt>Items</dt><dd>${d.rows.length}${check ? ` · <b class="warn-text">${check} to check</b>` : ''}</dd>
      </dl>
      ${d.warnings.length ? `<ul class="slot-warn">${d.warnings.map((w) => `<li>${esc(w)}</li>`).join('')}</ul>` : ''}
      <details ${check && d.kind === 'image' ? 'open' : ''}>
        <summary>Items read (${d.rows.length}) — check or correct prices</summary>
        <div class="table-wrap rows-edit"><table><thead><tr><th>#</th><th>Item</th><th class="num">Price ($)</th><th></th></tr></thead><tbody>
        ${d.rows.map((r, i) => `<tr class="${r.check ? 'flag' : ''}">
          <td class="num muted">${i + 1}</td>
          <td class="item">${esc(r.item)}<br><small class="muted">${esc([r.ws, r.article, r.unit].filter(Boolean).join(' · '))}${r.check ? ' · <b class="warn-text">check</b>' : ''}</small></td>
          <td class="num"><input class="price-in" inputmode="decimal" value="${r.price ?? ''}" data-slot="${slot}" data-i="${i}" aria-label="Price of ${esc(r.item)}"></td>
          <td><button class="x" title="Remove this row" data-slot="${slot}" data-del-row="${i}">✕</button></td></tr>`).join('')}
        </tbody></table></div>
      </details>`;
  }
  $('#swapDocs').disabled = !(docs.old || docs.new);
  $('#splitRow').classList.toggle('hidden', !docs.both);
}

/** Parse a price typed by the user. Returns a number, null (blank) or NaN (invalid). */
function parsePriceInput(v) {
  const t = String(v).trim().replace(/[$\s]/g, '').replace(/,(\d{1,2})$/, '.$1').replace(/,/g, '');
  if (!t) return null;
  const n = Number(t);
  return Number.isFinite(n) && n >= 0 && n <= 1e9 ? n : NaN;
}

const docPayload = (d) => ({ label: d.label, name: d.name, supplier: d.supplier, rows: d.rows });

/** Validate both lists in the browser first; returns an error message or ''. */
function docsInputError() {
  let msg = '';
  for (const slot of ['old', 'new']) {
    const d = docs[slot];
    setFieldError($(`#slot-${slot}`), `label-${slot}`, '');
    if (!d) continue;
    if (!d.label.trim()) { setFieldError($(`#slot-${slot}`), `label-${slot}`, 'Enter a short name, e.g. Nov 2026.'); msg = 'Enter a name for each list.'; }
    if (d.rows.some((r) => Number.isNaN(r.price))) msg = `${SLOT_NAME[slot]}: fix the prices marked in red (numbers only, e.g. 3.15).`;
  }
  if (docs.old && docs.new && docs.old.label.trim() && docs.old.label.trim() === docs.new.label.trim()) {
    setFieldError($('#slot-new'), 'label-new', 'Use a different name from the previous list.');
    msg = 'The two lists need different names.';
  }
  return msg;
}

async function runDocsCompare() {
  const id = ++docs.reqId;                // also cancels any older request still running
  const ready = docs.old && docs.new;
  $('#docsResult').classList.toggle('hidden', !ready);
  $('#docsExport').disabled = true;
  docs.result = null;
  if (!ready) return;
  const err = docsInputError();
  if (err) { $('#docTableWrap').innerHTML = `<p class="err">${esc(err)}</p>`; $('#docStats').innerHTML = ''; return; }
  $('#docTableWrap').style.opacity = '.5';
  try {
    const r = await api('/api/docs/compare', { method: 'POST', body: { old: docPayload(docs.old), new: docPayload(docs.new) } });
    if (id !== docs.reqId) return;
    docs.result = r;
    $('#docsExport').disabled = false;
    renderDocsResult();
  } catch (e) {
    if (id !== docs.reqId) return;
    $('#docTableWrap').innerHTML = `<p class="err">${esc(e.message)}</p>`;
    $('#docStats').innerHTML = '';
  } finally {
    if (id === docs.reqId) $('#docTableWrap').style.opacity = '';
  }
}

function renderDocsResult() {
  const r = docs.result;
  const s = r.summary;
  const f = docs.filter;
  const card = (key, num, label, cls = '') =>
    `<button type="button" class="stat ${key === f ? 'on' : ''}" data-dstatus="${key}"><b class="${cls}">${num}</b><span>${label}</span></button>`;
  $('#docStats').innerHTML =
    card('all', s.total, 'All items') + card('increase', s.increase, '▲ Price increased', 'up') +
    card('decrease', s.decrease, '▼ Price decreased', 'down') + card('same', s.same, 'No change') +
    card('new', s.new, 'Only in new list', 'newc') + card('missing', s.missing, 'Not in new list') +
    (s.check ? card('check', s.check, '⚠ Please check', 'warn-text') : '');
  const rows = r.rows.filter((x) => (f === 'all' ? true : f === 'check' ? x.check : x.status === f));
  $('#docPeriod').textContent = r.periodText;
  $('#docTableTitle').textContent = `Comparison (${rows.length})`;
  const shown = rows.slice(0, 1000);
  $('#docTableWrap').innerHTML = rows.length ? `<table><thead><tr><th class="num">#</th><th>Item name</th>
      <th class="num">${esc(r.compareLabel)}</th><th class="num">${esc(r.currentLabel)}</th><th class="num">Change ($)</th><th class="num">Change (%)</th><th>Status</th></tr></thead><tbody>${
    shown.map((x, i) => {
      const st = x.status === 'missing' ? { text: 'Not in new list', cls: 'missing' } : x.status === 'new' ? { text: 'Only in new list', cls: 'new' } : STATUS[x.status] || { text: x.status, cls: 'missing' };
      const tone = x.status === 'increase' ? 'up' : x.status === 'decrease' ? 'down' : '';
      return `<tr class="${x.check ? 'flag' : ''}"><td class="num muted">${i + 1}</td>
        <td class="item">${esc(x.item)}<br><small class="muted">${esc([x.artNo, x.itemNo, x.unit].filter(Boolean).join(' · '))}${x.matchedBy && x.matchedBy !== 'Article No.' ? ` · matched by ${esc(x.matchedBy.toLowerCase())}` : ''}${x.check ? ' · <b class="warn-text">please check</b>' : ''}</small></td>
        <td class="num">${money(x.prevPrice)}</td><td class="num">${money(x.curPrice)}</td>
        <td class="num ${tone}">${signed(x.diff, '', '$')}</td><td class="num ${tone}">${signed(x.pct, '%')}</td>
        <td><span class="badge ${st.cls}">${st.text}</span></td></tr>`;
    }).join('')}</tbody></table>${rows.length > shown.length ? `<p class="muted small">Showing the first 1,000 of ${rows.length}. The export includes all.</p>` : ''}`
    : '<p class="empty">No items in this group.</p>';
}

// ------------------------------------------------------------------ saved reports
async function loadSaved() {
  try {
    const list = await api('/api/reports');
    $('#savedList').innerHTML = list.length ? list.map((f) => `
      <div class="saved">
        <span class="ext">${esc(f.name.split('.').pop())}</span>
        <div class="name" title="${esc(f.name)}">${esc(f.name)}<small>${new Date(f.modified).toLocaleString()} · ${f.sizeKB} KB</small></div>
        <button class="btn small" data-open="${esc(f.name)}">Open</button>
        <button class="btn small ghost" data-del="${esc(f.name)}">Delete</button>
      </div>`).join('') : '<p class="empty">No reports saved yet. Use “Export report” on the Price report page.</p>';
  } catch (e) { $('#savedList').innerHTML = `<p class="err">${esc(e.message)}</p>`; }
}

async function onSavedClick(ev) {
  const open = ev.target.closest('[data-open]');
  const del = ev.target.closest('[data-del]');
  try {
    if (open) await api('/api/open', { method: 'POST', body: { name: open.dataset.open } });
    if (del) {
      if (!confirm(`Delete "${del.dataset.del}"? This cannot be undone.`)) return;
      await api(`/api/reports?name=${encodeURIComponent(del.dataset.del)}`, { method: 'DELETE' });
      toast('Report deleted.');
      loadSaved();
    }
  } catch (e) { toast(e.message, 'error'); if (e.status === 404) loadSaved(); }
}

// ------------------------------------------------------------------ navigation & init
function showView(name) {
  state.view = name;
  $$('.nav-item').forEach((b) => b.classList.toggle('active', b.dataset.view === name));
  $$('.view').forEach((v) => v.classList.toggle('hidden', v.id !== `view-${name}`));
  if (name === 'saved') loadSaved();
}

function bindEvents() {
  $('#nav').addEventListener('click', (e) => { const b = e.target.closest('.nav-item'); if (b) showView(b.dataset.view); });
  document.addEventListener('click', (e) => { const g = e.target.closest('[data-goto]'); if (g) showView(g.dataset.goto); });

  const f = $('#filters');
  const rerun = debounce(runReport, 300);
  f.year.addEventListener('change', () => { fillMonths(true); runReport(); });
  f.month.addEventListener('change', () => { fillCompare(); runReport(); });
  ['compare', 'from', 'to', 'orderList', 'store', 'cat', 'status'].forEach((n) => f[n].addEventListener('change', runReport));
  $('#fCompareMode').addEventListener('change', () => { applyMode(); runReport(); });
  f.search.addEventListener('input', rerun);
  f.minPct.addEventListener('input', rerun);
  f.supplier.addEventListener('change', runReport);
  f.supplier.addEventListener('input', () => { if (!f.supplier.value) runReport(); });
  f.addEventListener('submit', (e) => { e.preventDefault(); runReport(); });
  $('#resetFilters').addEventListener('click', () => setupFilters(true));

  $('#stats').addEventListener('click', (e) => {
    const c = e.target.closest('[data-status]');
    if (!c) return;
    f.status.value = c.dataset.status === f.status.value ? 'all' : c.dataset.status;
    runReport();
  });
  $('#tableWrap').addEventListener('click', (e) => {
    const th = e.target.closest('th.sort');
    if (!th) return;
    const k = th.dataset.key;
    state.sort = { key: k, dir: state.sort.key === k && state.sort.dir === 'asc' ? 'desc' : 'asc' };
    renderTable();
  });
  $$('#pagerTop, #pagerBottom').forEach((p) => p.addEventListener('click', (e) => {
    const b = e.target.closest('[data-page]');
    if (b) { state.page = +b.dataset.page; renderTable(); $('#tableWrap').scrollIntoView({ block: 'start' }); }
  }));
  $('#supplierWrap').addEventListener('click', (e) => {
    const b = e.target.closest('[data-supplier]');
    if (b) { f.supplier.value = b.dataset.supplier; runReport(); window.scrollTo({ top: 0, behavior: 'smooth' }); }
  });

  // Data file page
  $('#pathForm').addEventListener('submit', (e) => { e.preventDefault(); loadByPath(); });
  $('#reloadFile').addEventListener('click', () => loadByPath(state.status.data.file));
  $('#openSource').addEventListener('click', () => api('/api/open', { method: 'POST', body: { target: 'source' } }).catch((e) => toast(e.message, 'error')));
  $('#filePick').addEventListener('change', (e) => { uploadFile(e.target.files[0]); e.target.value = ''; });
  const drop = $('#drop');
  drop.addEventListener('dragover', (e) => { e.preventDefault(); drop.classList.add('over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('over'));
  drop.addEventListener('drop', (e) => { e.preventDefault(); drop.classList.remove('over'); uploadFile(e.dataTransfer.files[0]); });

  // Export dialog
  $('#openExport').addEventListener('click', () => openExport('report'));
  $('#closeExport').addEventListener('click', () => $('#exportDlg').close());
  $('#cancelExport').addEventListener('click', () => $('#exportDlg').close());
  $('#exportForm').addEventListener('submit', onExport);
  $('#eTitle').addEventListener('input', () => { $('#exportForm').dataset.auto = '0'; updateCounter(); setFieldError($('#exportForm'), 'title', ''); });
  $('#columnChecks').addEventListener('change', () => setFieldError($('#exportForm'), 'columns', ''));

  // Compare files page
  const bindDrop = (zone, onFile) => {
    const input = zone.querySelector('input[type=file]');
    input.addEventListener('change', (e) => { if (e.target.files[0]) onFile(e.target.files[0]); e.target.value = ''; });
    zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('over'); });
    zone.addEventListener('dragleave', () => zone.classList.remove('over'));
    zone.addEventListener('drop', (e) => {
      e.preventDefault(); zone.classList.remove('over');
      const files = [...e.dataTransfer.files];
      if (files.length > 1) toast('Only the first file was used. Drop one file per box.', 'info');
      if (files[0]) onFile(files[0]);
    });
  };
  bindDrop($('#dropBoth'), (file) => loadBoth(file));
  ['old', 'new'].forEach((slot) => bindDrop($(`#slot-${slot} .drop`), (file) => loadSlot(slot, file)));
  $('#resplit').addEventListener('click', () => {
    const v = Number($('#splitAt').value);
    if (!Number.isFinite(v) || v < 20 || v > 80) { setFieldError($('#splitRow'), 'splitAt', 'Enter a number from 20 to 80.'); return; }
    if (docs.both) loadBoth(docs.both.file, String(v));
  });
  $('#swapDocs').addEventListener('click', () => {
    [docs.old, docs.new] = [docs.new, docs.old];
    renderSlots(); runDocsCompare();
  });
  const recompare = debounce(runDocsCompare, 400);
  $('#view-docs').addEventListener('click', (e) => {
    const clear = e.target.closest('[data-clear]');
    if (clear) { docs.gen[clear.dataset.clear]++; docs[clear.dataset.clear] = null; docs.both = null; renderSlots(); runDocsCompare(); return; }
    const del = e.target.closest('[data-del-row]');
    if (del) { docs[del.dataset.slot].rows.splice(+del.dataset.delRow, 1); renderSlots(); runDocsCompare(); return; }
    const st = e.target.closest('[data-dstatus]');
    if (st) { docs.filter = st.dataset.dstatus === docs.filter ? 'all' : st.dataset.dstatus; renderDocsResult(); }
  });
  $('#view-docs').addEventListener('input', (e) => {
    const t = e.target;
    if (t.classList.contains('price-in')) {
      const v = parsePriceInput(t.value);
      t.classList.toggle('bad', Number.isNaN(v));
      const row = docs[t.dataset.slot].rows[+t.dataset.i];
      row.price = v;
      row.check = false;
      recompare();
    } else if (t.classList.contains('slot-label')) {
      docs[t.dataset.slot].label = t.value;
      recompare();
    }
  });
  $('#docsExport').addEventListener('click', () => openExport('docs'));

  // Saved reports
  $('#savedList').addEventListener('click', onSavedClick);
  $('#openFolder').addEventListener('click', () => api('/api/open', { method: 'POST', body: { target: 'folder' } }).catch((e) => toast(e.message, 'error')));
}

async function init() {
  if (window.SRLocal) document.body.classList.add('web');
  bindEvents();
  try {
    const st = await refreshStatus();
    if (st.data.loaded && !st.loading) setupFilters(true);
    else if (!st.loading) showView(st.loadError ? 'data' : 'report');
  } catch (e) {
    toast(e.message, 'error', 8000);
  }
  // Heartbeat keeps the background service alive while this window is open.
  if (!window.SRLocal) setInterval(() => { fetch('/api/ping', { method: 'POST' }).catch(() => {}); }, 10000);
}

init();
