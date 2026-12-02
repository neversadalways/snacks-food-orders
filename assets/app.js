'use strict';

/* =========================================================
   Snacks / food orders dashboard
   - Data is pasted from the ERP query (TSV from clipboard) or loaded from xlsx/csv.
   - Everything lives in localStorage; nothing is sent anywhere.
   - "Delivered" marks are stored per document number (מספר מסמך), so they
     survive pasting a fresh query.
   ========================================================= */

const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];

const LS = {
  rows: 'sfo.rows.v1',
  delivered: 'sfo.delivered.v1',
  meta: 'sfo.meta.v1',
  ui: 'sfo.ui.v1',
};

const store = {
  get(key, fallback) {
    try { const v = localStorage.getItem(key); return v == null ? fallback : JSON.parse(v); }
    catch (e) { return fallback; }
  },
  set(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); return true; }
    catch (e) { return false; }
  },
  del(key) { try { localStorage.removeItem(key); } catch (e) { /* ignore */ } },
};

const uiSaved = store.get(LS.ui, {}) || {};
const state = {
  rows: store.get(LS.rows, []) || [],
  delivered: store.get(LS.delivered, {}) || {},
  meta: store.get(LS.meta, null),
  tab: uiSaved.tab || 'items',
  custFilter: uiSaved.custFilter || 'all',
  filters: { from: '', to: '', supplier: '', urgency: '', q: '' },
  sort: { key: 'qty', dir: -1 },
  open: new Set(),
};

/* ---------------- formatting ---------------- */

const WEEKDAYS = ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת'];
const nf0 = new Intl.NumberFormat('he-IL', { maximumFractionDigits: 0 });
const nf2 = new Intl.NumberFormat('he-IL', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fmtNum = (n) => nf0.format(Math.round(n * 100) / 100);
const fmtQty = (n) => (Number.isInteger(n) ? nf0.format(n) : nf2.format(n));
const fmtMoney = (n) => '₪' + nf0.format(n);
const fmtPrice = (n) => '₪' + nf2.format(n);

function esc(s) {
  return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function pad2(n) { return String(n).padStart(2, '0'); }
function isoFromParts(y, m, d) { return `${y}-${pad2(m)}-${pad2(d)}`; }
function todayISO() { const t = new Date(); return isoFromParts(t.getFullYear(), t.getMonth() + 1, t.getDate()); }
function isoToDate(iso) { const [y, m, d] = iso.split('-').map(Number); return new Date(y, m - 1, d); }
function fmtDate(iso) {
  if (!iso) return '—';
  const [y, m, d] = iso.split('-');
  return `${d}/${m}/${y.slice(2)}`;
}
function weekday(iso) { return iso ? 'יום ' + WEEKDAYS[isoToDate(iso).getDay()] : ''; }
function daysFromToday(iso) {
  if (!iso) return null;
  return Math.round((isoToDate(iso) - isoToDate(todayISO())) / 86400000);
}
function dueBadge(iso, delivered) {
  if (delivered) return '<span class="badge ok">סופק</span>';
  const d = daysFromToday(iso);
  if (d === null) return '';
  if (d === -1) return '<span class="badge danger">באיחור יום</span>';
  if (d < 0) return `<span class="badge danger">באיחור ${-d} ימים</span>`;
  if (d === 0) return '<span class="badge warn">היום</span>';
  if (d === 1) return '<span class="badge warn">מחר</span>';
  if (d <= 7) return `<span class="badge">בעוד ${d} ימים</span>`;
  return '';
}

/* ---------------- parsing ---------------- */

/** Parse tab/comma/semicolon separated text into a matrix. Handles Excel-style quoted cells. */
function parseDelimited(text) {
  text = String(text).replace(/^﻿/, '').replace(/\r\n?/g, '\n');
  const first = text.split('\n', 1)[0];
  const d = first.includes('\t') ? '\t' : (first.split(';').length > first.split(',').length ? ';' : ',');
  const out = [];
  let row = [];
  let i = 0;
  const n = text.length;
  while (i < n) {
    let val;
    if (text[i] === '"') {
      let j = i + 1, buf = '', ok = false;
      while (j < n) {
        if (text[j] === '"') {
          if (text[j + 1] === '"') { buf += '"'; j += 2; continue; }
          const nx = text[j + 1];
          if (nx === undefined || nx === d || nx === '\n') { ok = true; j++; }
          break;
        }
        buf += text[j++];
      }
      if (ok) { val = buf; i = j; }
    }
    if (val === undefined) {
      let j = i;
      while (j < n && text[j] !== d && text[j] !== '\n') j++;
      val = text.slice(i, j);
      i = j;
    }
    row.push(val);
    if (i >= n) break;
    if (text[i] === d) {
      i++;
      if (i >= n) row.push('');
      continue;
    }
    if (text[i] === '\n') { out.push(row); row = []; i++; }
  }
  if (row.length) out.push(row);
  return out.filter((r) => r.some((c) => String(c).trim() !== ''));
}

const norm = (s) => String(s ?? '').replace(/["'״׳`\s]/g, '').trim();

// Order matters: first matching rule wins for each header cell.
const FIELD_RULES = [
  ['supplierName', (h) => h === 'שםספק'],
  ['supplierCode', (h) => h === 'ספק' || h === 'קודספק'],
  ['custCode', (h) => h.startsWith('קודלקוח')],
  ['custName', (h) => h.startsWith('שםלקוח') || h === 'לקוח'],
  ['delivery', (h) => h.includes('אספקה')],
  ['refDate', (h) => h.includes('אסמכתא')],
  ['doc', (h) => h.includes('מסמך') || h.includes('מספרהזמנה')],
  ['urgency', (h) => h.includes('דחיפות')],
  ['sku', (h) => h === 'מקט' || h.includes('קודפריט')],
  ['desc', (h) => h.includes('תיאור')],
  ['qty', (h) => h.includes('כמות')],
  ['price', (h) => h.includes('מחיר')],
];
// Fallback when the header row was not copied — same column order as the query.
const POSITIONAL = ['idx', 'custCode', 'custName', 'refDate', 'delivery', 'doc', 'urgency', 'sku', 'desc', 'qty', 'supplierCode', 'supplierName', 'price', 'extra'];

function toNum(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v ?? '').replace(/[,\s₪]/g, ''));
  return Number.isFinite(n) ? n : 0;
}

function toISODate(v) {
  if (v instanceof Date && !isNaN(v)) return isoFromParts(v.getFullYear(), v.getMonth() + 1, v.getDate());
  if (typeof v === 'number') {
    if (v > 20000 && v < 80000) { // Excel serial date
      const dt = new Date(Math.round((v - 25569) * 86400000));
      return isoFromParts(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
    }
    return '';
  }
  const s = String(v ?? '').trim();
  if (!s) return '';
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return isoFromParts(+m[1], +m[2], +m[3]);
  m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})/); // Israeli d/m/y
  if (m) { let y = +m[3]; if (y < 100) y += 2000; return isoFromParts(y, +m[2], +m[1]); }
  if (/^\d+(\.\d+)?$/.test(s)) return toISODate(+s);
  return '';
}

function cellStr(v) {
  if (v == null) return '';
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(v);
  return String(v).trim();
}

/** Convert a matrix (array of arrays) into normalized order rows. */
function matrixToRows(matrix) {
  const hIdx = matrix.findIndex((r, i) => i < 15 && r.some((c) => norm(c) === 'מקט') && r.some((c) => norm(c).includes('כמות')));
  const map = {};
  if (hIdx >= 0) {
    matrix[hIdx].map(norm).forEach((h, ci) => {
      if (!h) { if (ci > 0 && map.extra === undefined) map.extra = ci; return; }
      for (const [field, test] of FIELD_RULES) {
        if (map[field] === undefined && test(h)) { map[field] = ci; return; }
      }
    });
  } else {
    POSITIONAL.forEach((f, ci) => { map[f] = ci; });
  }
  if (map.custName === undefined && map.custCode !== undefined) map.custName = map.custCode;
  const missing = [['sku', 'מק"ט'], ['qty', 'כמות'], ['custName', 'שם לקוח']].filter(([f]) => map[f] === undefined).map(([, l]) => l);
  if (missing.length) throw new Error('לא נמצאו העמודות: ' + missing.join(', '));

  const get = (r, f) => (map[f] === undefined ? '' : r[map[f]]);
  const rows = [];
  for (const r of matrix.slice(hIdx + 1)) {
    const sku = cellStr(get(r, 'sku'));
    const qty = toNum(get(r, 'qty'));
    const custName = cellStr(get(r, 'custName'));
    if (!sku || !custName || !qty) continue;
    const delivery = toISODate(get(r, 'delivery'));
    const custCode = cellStr(get(r, 'custCode')) || custName;
    let doc = cellStr(get(r, 'doc'));
    if (!doc) doc = `${custCode}|${delivery}`;
    rows.push({
      custCode,
      custName,
      refDate: toISODate(get(r, 'refDate')),
      delivery,
      doc,
      urgency: cellStr(get(r, 'urgency')),
      sku,
      desc: cellStr(get(r, 'desc')) || sku,
      qty,
      supplierCode: cellStr(get(r, 'supplierCode')),
      supplierName: cellStr(get(r, 'supplierName')),
      price: toNum(get(r, 'price')),
      extra: cellStr(get(r, 'extra')),
    });
  }
  if (!rows.length) throw new Error('לא נמצאו שורות נתונים. ודאו שהעתקתם את הטבלה כולל שורת הכותרות.');
  return rows;
}

/* ---------------- data helpers ---------------- */

const supLabel = (r) => r.supplierName || r.supplierCode || 'ללא ספק';
const isUrgent = (r) => /דחוף/.test(r.urgency);
const isDelivered = (r) => !!state.delivered[r.doc];

function filteredRows() {
  const { from, to, supplier, urgency, q } = state.filters;
  const qq = q.trim().toLowerCase();
  return state.rows.filter((r) => {
    if (from && (!r.delivery || r.delivery < from)) return false;
    if (to && (!r.delivery || r.delivery > to)) return false;
    if (supplier && supLabel(r) !== supplier) return false;
    if (urgency === 'urgent' && !isUrgent(r)) return false;
    if (urgency === 'normal' && isUrgent(r)) return false;
    if (qq) {
      const hay = `${r.custName} ${r.custCode} ${r.desc} ${r.sku} ${r.doc} ${r.supplierName}`.toLowerCase();
      if (!hay.includes(qq)) return false;
    }
    return true;
  });
}

function aggItems(rows) {
  const m = new Map();
  for (const r of rows) {
    let it = m.get(r.sku);
    if (!it) {
      it = { sku: r.sku, desc: r.desc, supplier: supLabel(r), price: r.price, qty: 0, value: 0, custs: new Set(), docs: new Set(), first: '', lines: [] };
      m.set(r.sku, it);
    }
    it.qty += r.qty;
    it.value += r.qty * r.price;
    it.custs.add(r.custCode);
    it.docs.add(r.doc);
    if (r.delivery && (!it.first || r.delivery < it.first)) it.first = r.delivery;
    it.lines.push(r);
  }
  return [...m.values()];
}

/** Group lines by document, merging duplicate SKUs inside the same document. */
function aggOrders(rows) {
  const m = new Map();
  for (const r of rows) {
    let o = m.get(r.doc);
    if (!o) {
      o = { doc: r.doc, custCode: r.custCode, custName: r.custName, refDate: r.refDate, delivery: r.delivery, urgent: false, qty: 0, value: 0, lines: [] };
      m.set(r.doc, o);
    }
    o.urgent = o.urgent || isUrgent(r);
    o.qty += r.qty;
    o.value += r.qty * r.price;
    o.lines.push(r);
  }
  return [...m.values()];
}

function groupBy(rows, keyFn) {
  const m = new Map();
  for (const r of rows) {
    const k = keyFn(r);
    if (!m.has(k)) m.set(k, []);
    m.get(k).push(r);
  }
  return m;
}

const sumQty = (rows) => rows.reduce((a, r) => a + r.qty, 0);
const sumValue = (rows) => rows.reduce((a, r) => a + r.qty * r.price, 0);

/* ---------------- persistence ---------------- */

function saveRows() {
  if (!store.set(LS.rows, state.rows)) toast('לא ניתן לשמור בדפדפן — הנתונים יישארו רק עד רענון העמוד', true);
  store.set(LS.meta, state.meta);
}
function saveDelivered() { store.set(LS.delivered, state.delivered); }
function saveUI() { store.set(LS.ui, { tab: state.tab, custFilter: state.custFilter }); }

function loadRows(rows, source) {
  state.rows = rows;
  state.meta = { loadedAt: new Date().toISOString(), source, count: rows.length };
  state.open.clear();
  saveRows();
  populateSupplierFilter();
  render();
  const docs = new Set(rows.map((r) => r.doc));
  const marked = [...docs].filter((d) => state.delivered[d]).length;
  toast(`נטענו ${fmtNum(rows.length)} שורות, ${fmtNum(docs.size)} הזמנות` + (marked ? ` · ${marked} כבר מסומנות כסופקו` : ''));
}

function setDelivered(docs, value) {
  for (const d of docs) {
    if (value) state.delivered[d] = new Date().toISOString();
    else delete state.delivered[d];
  }
  saveDelivered();
  render();
}

/* ---------------- rendering ---------------- */

function render() {
  const has = state.rows.length > 0;
  $('#empty').hidden = has;
  $('#dash').hidden = !has;
  $('#btn-export').disabled = !has;
  $('#btn-clear').disabled = !has;
  renderMeta();
  if (!has) return;

  $$('.tabs button').forEach((b) => b.setAttribute('aria-selected', String(b.dataset.tab === state.tab)));

  const base = filteredRows();
  const active = base.filter((r) => !isDelivered(r));
  renderKPIs(base, active);

  const view = $('#view');
  if (state.tab === 'items') view.innerHTML = viewItems(active);
  else if (state.tab === 'suppliers') view.innerHTML = viewSuppliers(active);
  else if (state.tab === 'customers') view.innerHTML = viewCustomers(base);
  else view.innerHTML = viewDates(active);
}

function renderMeta() {
  const el = $('#meta-line');
  if (!state.meta || !state.rows.length) { el.textContent = 'אין נתונים טעונים'; return; }
  const dt = new Date(state.meta.loadedAt);
  el.textContent = `עודכן ${dt.toLocaleDateString('he-IL')} ${dt.toLocaleTimeString('he-IL', { hour: '2-digit', minute: '2-digit' })} · ${state.meta.source} · ${fmtNum(state.rows.length)} שורות`;
}

function renderKPIs(base, active) {
  const activeOrders = aggOrders(active);
  const allDocs = new Set(base.map((r) => r.doc));
  const deliveredRows = base.filter(isDelivered);
  const deliveredDocs = new Set(deliveredRows.map((r) => r.doc));
  const overdue = activeOrders.filter((o) => (daysFromToday(o.delivery) ?? 0) < 0);
  const custs = new Set(active.map((r) => r.custCode));
  const skus = new Set(active.map((r) => r.sku));
  const k = (label, value, sub = '', cls = '') =>
    `<div class="kpi ${cls}"><div class="label">${label}</div><div class="value">${value}</div><div class="sub">${sub}</div></div>`;
  $('#kpis').innerHTML = [
    k('הזמנות פתוחות', fmtNum(activeOrders.length), `מתוך ${fmtNum(allDocs.size)} בשאילתה`),
    k('לקוחות', fmtNum(custs.size), 'עם הזמנה פתוחה'),
    k('פריטים שונים', fmtNum(skus.size)),
    k('סה״כ יחידות להזמנה', fmtQty(sumQty(active))),
    k('שווי (מחירון)', fmtMoney(sumValue(active))),
    k('הזמנות באיחור', fmtNum(overdue.length), 'תאריך אספקה עבר', overdue.length ? 'danger' : ''),
    k('סומנו כסופקו', fmtNum(deliveredDocs.size), `${fmtQty(sumQty(deliveredRows))} יח׳ לא נספרות`, deliveredDocs.size ? 'ok' : ''),
  ].join('');
}

function sortTh(key, label) {
  const on = state.sort.key === key;
  const arrow = on ? (state.sort.dir > 0 ? '▲' : '▼') : '';
  return `<th class="sortable" data-action="sort" data-key="${key}" aria-sort="${on ? (state.sort.dir > 0 ? 'ascending' : 'descending') : 'none'}">${label} <span class="arrow">${arrow}</span></th>`;
}

function emptyView(msg) { return `<div class="panel"><div class="empty-view">${msg}</div></div>`; }

/* ----- by item ----- */
function viewItems(active) {
  if (!active.length) return emptyView('אין פריטים פתוחים לפי הסינון הנוכחי.');
  const items = aggItems(active);
  const { key, dir } = state.sort;
  const val = (it) => (key === 'custs' ? it.custs.size : key === 'first' ? (it.first || '9999') : it[key]);
  items.sort((a, b) => {
    const va = val(a), vb = val(b);
    if (typeof va === 'number') return (va - vb) * dir;
    return String(va).localeCompare(String(vb), 'he') * dir;
  });

  const rowsHtml = items.map((it) => {
    const open = state.open.has('item:' + it.sku);
    let html = `<tr class="clickable ${open ? 'open' : ''}" data-action="toggle" data-key="item:${esc(it.sku)}">
      <td><span class="chev">◀</span></td>
      <td class="num">${esc(it.sku)}</td>
      <td>${esc(it.desc)}</td>
      <td>${esc(it.supplier)}</td>
      <td class="num qty">${fmtQty(it.qty)}</td>
      <td class="num">${fmtNum(it.custs.size)}</td>
      <td class="num">${fmtPrice(it.price)}</td>
      <td class="num">${fmtMoney(it.value)}</td>
      <td class="num">${fmtDate(it.first)} ${dueBadge(it.first)}</td>
    </tr>`;
    if (open) {
      const perDoc = aggOrders(it.lines).sort((a, b) => (a.delivery || '').localeCompare(b.delivery || ''));
      html += `<tr class="detail"><td colspan="9"><div class="table-wrap"><table>
        <thead><tr><th>לקוח</th><th>מס׳ מסמך</th><th>תאריך אספקה</th><th>דחיפות</th><th>כמות</th></tr></thead>
        <tbody>${perDoc.map((o) => `<tr>
          <td>${esc(o.custName)}</td>
          <td class="num">${esc(o.doc)}</td>
          <td class="num">${fmtDate(o.delivery)} ${dueBadge(o.delivery)}</td>
          <td>${o.urgent ? '<span class="badge danger">דחוף</span>' : ''}</td>
          <td class="num qty">${fmtQty(o.qty)}</td></tr>`).join('')}</tbody>
      </table></div></td></tr>`;
    }
    return html;
  }).join('');

  return `<div class="panel">
    <div class="panel-head">
      <h3>סיכום כמויות לפי פריט</h3>
      <div class="stats"><span>פריטים: <b>${fmtNum(items.length)}</b></span><span>יחידות: <b>${fmtQty(sumQty(active))}</b></span><span>שווי: <b>${fmtMoney(sumValue(active))}</b></span></div>
    </div>
    <div class="table-wrap"><table>
      <thead><tr><th></th>${sortTh('sku', 'מק״ט')}${sortTh('desc', 'תיאור פריט')}${sortTh('supplier', 'ספק')}${sortTh('qty', 'כמות כוללת')}${sortTh('custs', 'לקוחות')}${sortTh('price', 'מחיר')}${sortTh('value', 'שווי')}${sortTh('first', 'אספקה ראשונה')}</tr></thead>
      <tbody>${rowsHtml}</tbody>
    </table></div>
  </div>`;
}

/* ----- by supplier ----- */
function viewSuppliers(active) {
  if (!active.length) return emptyView('אין פריטים פתוחים לפי הסינון הנוכחי.');
  const groups = [...groupBy(active, supLabel).entries()]
    .map(([name, rows]) => ({ name, rows, value: sumValue(rows), qty: sumQty(rows), items: aggItems(rows).sort((a, b) => a.desc.localeCompare(b.desc, 'he')) }))
    .sort((a, b) => b.value - a.value);

  return `<div class="grid-2">${groups.map((g) => `<div class="panel">
      <div class="panel-head">
        <div><h3>${esc(g.name)}</h3>
          <div class="stats"><span>פריטים: <b>${g.items.length}</b></span><span>יחידות: <b>${fmtQty(g.qty)}</b></span><span>שווי: <b>${fmtMoney(g.value)}</b></span></div>
        </div>
        <div class="head-actions"><button class="btn sm" type="button" data-action="copy-supplier" data-supplier="${esc(g.name)}">העתקת רשימה</button></div>
      </div>
      <div class="table-wrap"><table>
        <thead><tr><th>מק״ט</th><th>תיאור</th><th>כמות</th><th>אספקה ראשונה</th></tr></thead>
        <tbody>${g.items.map((it) => `<tr>
          <td class="num">${esc(it.sku)}</td><td>${esc(it.desc)}</td>
          <td class="num qty">${fmtQty(it.qty)}</td>
          <td class="num">${fmtDate(it.first)} ${dueBadge(it.first)}</td></tr>`).join('')}</tbody>
      </table></div>
    </div>`).join('')}</div>`;
}

function supplierText(name) {
  const active = filteredRows().filter((r) => !isDelivered(r) && supLabel(r) === name);
  const items = aggItems(active).sort((a, b) => a.desc.localeCompare(b.desc, 'he'));
  const lines = [`הזמנה - ${name}`, `מק"ט\tתיאור\tכמות`];
  for (const it of items) lines.push(`${it.sku}\t${it.desc}\t${it.qty}`);
  return lines.join('\n');
}

/* ----- by customer ----- */
function viewCustomers(base) {
  if (!base.length) return emptyView('אין הזמנות לפי הסינון הנוכחי.');
  const customers = [...groupBy(base, (r) => r.custCode).entries()].map(([code, rows]) => {
    const orders = aggOrders(rows).sort((a, b) => (a.delivery || '').localeCompare(b.delivery || ''));
    const doneCount = orders.filter((o) => state.delivered[o.doc]).length;
    const openOrders = orders.filter((o) => !state.delivered[o.doc]);
    const first = openOrders.reduce((m, o) => (o.delivery && (!m || o.delivery < m) ? o.delivery : m), '');
    return {
      code, name: rows[0].custName, orders, doneCount, first,
      status: doneCount === 0 ? 'open' : doneCount === orders.length ? 'done' : 'partial',
      openQty: openOrders.reduce((a, o) => a + o.qty, 0),
      openValue: openOrders.reduce((a, o) => a + o.value, 0),
    };
  });

  const counts = { all: customers.length, open: customers.filter((c) => c.status !== 'done').length, done: customers.filter((c) => c.status !== 'open').length };
  const shown = customers.filter((c) => state.custFilter === 'all' || (state.custFilter === 'open' ? c.status !== 'done' : c.status !== 'open'))
    .sort((a, b) => (a.status === 'done') - (b.status === 'done') || (a.first || '9999').localeCompare(b.first || '9999') || a.name.localeCompare(b.name, 'he'));

  const seg = (k, label) => `<button type="button" data-action="cust-filter" data-filter="${k}" aria-pressed="${state.custFilter === k}">${label} (${counts[k]})</button>`;
  const toolbar = `<div class="toolbar">
      <div class="seg">${seg('all', 'הכל')}${seg('open', 'פתוחים')}${seg('done', 'סופקו')}</div>
      <p class="small muted">סימון "סופק" מוציא את פריטי ההזמנה מכל החישובים. הסימון נשמר לפי מספר מסמך.</p>
    </div>`;
  if (!shown.length) return toolbar + emptyView('אין לקוחות בקטגוריה זו.');

  return toolbar + shown.map((c) => {
    const allDone = c.status === 'done';
    const statusBadge = allDone ? '<span class="badge ok">סופק</span>' : c.status === 'partial' ? `<span class="badge accent">סופקו ${c.doneCount}/${c.orders.length}</span>` : '';
    return `<div class="panel ${allDone ? 'is-delivered' : ''}">
      <div class="panel-head">
        <div>
          <h3>${esc(c.name)} ${statusBadge}</h3>
          <div class="stats"><span>קוד: <b>${esc(c.code)}</b></span><span>הזמנות: <b>${c.orders.length}</b></span><span>יחידות פתוחות: <b>${fmtQty(c.openQty)}</b></span><span>שווי פתוח: <b>${fmtMoney(c.openValue)}</b></span></div>
        </div>
        <div class="head-actions">
          <button class="btn sm ${allDone ? '' : 'ok'}" type="button" data-action="toggle-cust" data-cust="${esc(c.code)}">${allDone ? 'ביטול סימון סופק' : 'סמן לקוח כסופק'}</button>
        </div>
      </div>
      <div class="table-wrap"><table>
        <thead><tr><th></th><th>מס׳ מסמך</th><th>תאריך אסמכתא</th><th>תאריך אספקה</th><th>דחיפות</th><th>שורות</th><th>יחידות</th><th>שווי</th><th>סופק</th></tr></thead>
        <tbody>${c.orders.map((o) => orderRow(o)).join('')}</tbody>
      </table></div>
    </div>`;
  }).join('');
}

function orderRow(o) {
  const done = !!state.delivered[o.doc];
  const open = state.open.has('order:' + o.doc);
  let html = `<tr class="clickable ${done ? 'is-delivered' : ''} ${open ? 'open' : ''}" data-action="toggle" data-key="order:${esc(o.doc)}">
    <td><span class="chev">◀</span></td>
    <td class="num strike">${esc(o.doc)}</td>
    <td class="num">${fmtDate(o.refDate)}</td>
    <td class="num">${fmtDate(o.delivery)} ${dueBadge(o.delivery, done)}</td>
    <td>${o.urgent ? '<span class="badge danger">דחוף</span>' : ''}</td>
    <td class="num">${o.lines.length}</td>
    <td class="num strike">${fmtQty(o.qty)}</td>
    <td class="num strike">${fmtMoney(o.value)}</td>
    <td><label class="switch" data-stop><input type="checkbox" data-action="toggle-doc" data-doc="${esc(o.doc)}" ${done ? 'checked' : ''}> סופק</label></td>
  </tr>`;
  if (open) {
    const items = aggItems(o.lines).sort((a, b) => a.desc.localeCompare(b.desc, 'he'));
    const extras = new Map();
    for (const l of o.lines) if (l.extra && l.extra.toUpperCase() !== 'Y') extras.set(l.sku, l.extra);
    html += `<tr class="detail"><td colspan="9"><div class="table-wrap"><table>
      <thead><tr><th>מק״ט</th><th>תיאור</th><th>ספק</th><th>כמות</th><th>מחיר</th><th>שווי</th>${extras.size ? '<th>הזמנת רכש</th>' : ''}</tr></thead>
      <tbody>${items.map((it) => `<tr>
        <td class="num">${esc(it.sku)}</td><td>${esc(it.desc)}</td><td>${esc(it.supplier)}</td>
        <td class="num qty">${fmtQty(it.qty)}</td><td class="num">${fmtPrice(it.price)}</td><td class="num">${fmtMoney(it.value)}</td>
        ${extras.size ? `<td class="num">${extras.has(it.sku) ? `<span class="badge accent">${esc(extras.get(it.sku))}</span>` : ''}</td>` : ''}
      </tr>`).join('')}</tbody>
    </table></div></td></tr>`;
  }
  return html;
}

/* ----- by delivery date ----- */
function viewDates(active) {
  if (!active.length) return emptyView('אין הזמנות פתוחות לפי הסינון הנוכחי.');
  const groups = [...groupBy(active, (r) => r.delivery || '').entries()]
    .sort((a, b) => (a[0] || '9999').localeCompare(b[0] || '9999'));

  return groups.map(([date, rows]) => {
    const orders = aggOrders(rows);
    const items = aggItems(rows).sort((a, b) => b.qty - a.qty);
    const key = 'date:' + date;
    const collapsed = state.open.has(key); // dates are expanded by default; "open" set marks collapsed
    return `<div class="panel">
      <div class="panel-head clickable" data-action="toggle" data-key="${esc(key)}" style="cursor:pointer">
        <div>
          <h3><span class="chev" style="${collapsed ? '' : 'transform:rotate(-90deg)'}">◀</span> ${date ? `${fmtDate(date)} · ${weekday(date)}` : 'ללא תאריך אספקה'} ${dueBadge(date)}</h3>
          <div class="stats"><span>הזמנות: <b>${orders.length}</b></span><span>פריטים: <b>${items.length}</b></span><span>יחידות: <b>${fmtQty(sumQty(rows))}</b></span><span>שווי: <b>${fmtMoney(sumValue(rows))}</b></span></div>
        </div>
      </div>
      ${collapsed ? '' : `<div class="table-wrap"><table>
        <thead><tr><th>מק״ט</th><th>תיאור</th><th>ספק</th><th>כמות</th></tr></thead>
        <tbody>${items.map((it) => `<tr><td class="num">${esc(it.sku)}</td><td>${esc(it.desc)}</td><td>${esc(it.supplier)}</td><td class="num qty">${fmtQty(it.qty)}</td></tr>`).join('')}</tbody>
      </table></div>
      <div class="chips">${orders.map((o) => `<span class="chip">${esc(o.custName)} · ${esc(o.doc)}${o.urgent ? ' · <b style="color:var(--danger)">דחוף</b>' : ''}</span>`).join('')}</div>`}
    </div>`;
  }).join('');
}

/* ---------------- supplier filter ---------------- */

function populateSupplierFilter() {
  const sel = $('#f-supplier');
  const cur = state.filters.supplier;
  const names = [...new Set(state.rows.map(supLabel))].sort((a, b) => a.localeCompare(b, 'he'));
  sel.innerHTML = '<option value="">כל הספקים</option>' + names.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join('');
  if (names.includes(cur)) sel.value = cur; else state.filters.supplier = '';
}

/* ---------------- export ---------------- */

function exportExcel() {
  const active = filteredRows().filter((r) => !isDelivered(r));
  const items = aggItems(active).sort((a, b) => a.supplier.localeCompare(b.supplier, 'he') || a.desc.localeCompare(b.desc, 'he'));
  const sheetItems = [['מק"ט', 'תיאור פריט', 'ספק', 'כמות כוללת', 'מס׳ לקוחות', 'מחיר', 'שווי', 'אספקה ראשונה'],
    ...items.map((it) => [it.sku, it.desc, it.supplier, it.qty, it.custs.size, it.price, Math.round(it.value * 100) / 100, fmtDate(it.first)])];
  const sheetLines = [['לקוח', 'קוד לקוח', 'מס׳ מסמך', 'תאריך אסמכתא', 'תאריך אספקה', 'דחיפות', 'מק"ט', 'תיאור', 'כמות', 'ספק', 'מחיר'],
    ...[...active].sort((a, b) => (a.delivery || '').localeCompare(b.delivery || '') || a.custName.localeCompare(b.custName, 'he'))
      .map((r) => [r.custName, r.custCode, r.doc, fmtDate(r.refDate), fmtDate(r.delivery), r.urgency, r.sku, r.desc, r.qty, supLabel(r), r.price])];
  const deliveredDocs = aggOrders(state.rows.filter(isDelivered));
  const sheetDelivered = [['לקוח', 'מס׳ מסמך', 'תאריך אספקה', 'יחידות', 'סומן כסופק'],
    ...deliveredDocs.map((o) => [o.custName, o.doc, fmtDate(o.delivery), o.qty, new Date(state.delivered[o.doc]).toLocaleDateString('he-IL')])];
  const stamp = todayISO();

  if (window.XLSX) {
    const wb = XLSX.utils.book_new();
    wb.Workbook = { Views: [{ RTL: true }] };
    const add = (aoa, name, widths) => {
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = widths.map((w) => ({ wch: w }));
      XLSX.utils.book_append_sheet(wb, ws, name);
    };
    add(sheetItems, 'סיכום פריטים', [10, 40, 24, 12, 10, 10, 12, 14]);
    add(sheetLines, 'פירוט הזמנות פתוחות', [24, 14, 12, 14, 14, 10, 10, 40, 10, 24, 10]);
    add(sheetDelivered, 'סומנו כסופקו', [24, 12, 14, 10, 14]);
    XLSX.writeFile(wb, `הזמנות-חטיפים-${stamp}.xlsx`);
  } else {
    // Fallback: CSV of the item summary (Excel-friendly, with BOM)
    const csv = sheetItems.map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(',')).join('\r\n');
    const blob = new Blob(['﻿' + csv], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `סיכום-פריטים-${stamp}.csv`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }
}

/* ---------------- toast ---------------- */

let toastTimer;
function toast(msg, isError = false) {
  const t = $('#toast');
  t.textContent = msg;
  t.classList.toggle('error', isError);
  t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { t.hidden = true; }, isError ? 6000 : 3500);
}

/* ---------------- input handling ---------------- */

function tryParseText(text) {
  return matrixToRows(parseDelimited(text));
}

function previewPaste() {
  const text = $('#paste-area').value;
  const out = $('#paste-preview');
  const btn = $('#paste-load');
  if (!text.trim()) { out.textContent = ''; btn.disabled = true; return; }
  try {
    const rows = tryParseText(text);
    const docs = new Set(rows.map((r) => r.doc)).size;
    const custs = new Set(rows.map((r) => r.custCode)).size;
    out.innerHTML = `<span class="badge ok">תקין</span> ${fmtNum(rows.length)} שורות · ${fmtNum(docs)} הזמנות · ${fmtNum(custs)} לקוחות`;
    btn.disabled = false;
  } catch (e) {
    out.innerHTML = `<span class="badge danger">שגיאה</span> ${esc(e.message)}`;
    btn.disabled = true;
  }
}

async function handleFile(file) {
  try {
    let matrix;
    if (/\.(xlsx|xls)$/i.test(file.name)) {
      if (!window.XLSX) throw new Error('ספריית האקסל לא נטענה — בדקו חיבור לאינטרנט, או הדביקו את הנתונים במקום.');
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      matrix = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
    } else {
      matrix = parseDelimited(await file.text());
    }
    loadRows(matrixToRows(matrix), `קובץ: ${file.name}`);
  } catch (e) {
    toast(e.message || 'שגיאה בקריאת הקובץ', true);
  }
}

function bind() {
  const dlg = $('#paste-dialog');
  const openPaste = () => { $('#paste-area').value = ''; previewPaste(); dlg.showModal(); $('#paste-area').focus(); };
  $('#btn-paste').addEventListener('click', openPaste);
  $$('[data-open-paste]').forEach((b) => b.addEventListener('click', openPaste));
  $('#paste-area').addEventListener('input', previewPaste);
  $('#paste-load').addEventListener('click', () => {
    try { loadRows(tryParseText($('#paste-area').value), 'הדבקה'); dlg.close(); }
    catch (e) { toast(e.message, true); }
  });

  // Paste anywhere on the page (outside of inputs) loads directly
  document.addEventListener('paste', (e) => {
    const t = e.target;
    if (dlg.open || (t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA' || t.isContentEditable))) return;
    const text = e.clipboardData && e.clipboardData.getData('text/plain');
    if (!text) return;
    e.preventDefault();
    try { loadRows(tryParseText(text), 'הדבקה'); }
    catch (err) { toast(err.message, true); }
  });

  const fileInput = $('#file-input');
  fileInput.addEventListener('change', () => { if (fileInput.files[0]) handleFile(fileInput.files[0]); fileInput.value = ''; });
  fileInput.parentElement.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInput.click(); } });

  $('#btn-export').addEventListener('click', exportExcel);
  $('#btn-clear').addEventListener('click', () => {
    if (!confirm('למחוק את נתוני השאילתה הטעונים? (סימוני "סופק" יישמרו)')) return;
    state.rows = []; state.meta = null;
    store.del(LS.rows); store.del(LS.meta);
    render();
  });

  // Filters
  const f = state.filters;
  const bindFilter = (id, key, evt = 'input') => $(id).addEventListener(evt, (e) => { f[key] = e.target.value; render(); });
  bindFilter('#f-from', 'from', 'change');
  bindFilter('#f-to', 'to', 'change');
  bindFilter('#f-supplier', 'supplier', 'change');
  bindFilter('#f-urgency', 'urgency', 'change');
  bindFilter('#f-q', 'q');
  $('#f-reset').addEventListener('click', () => {
    Object.assign(f, { from: '', to: '', supplier: '', urgency: '', q: '' });
    ['#f-from', '#f-to', '#f-supplier', '#f-urgency', '#f-q'].forEach((id) => { $(id).value = ''; });
    render();
  });

  // Tabs
  $$('.tabs button').forEach((b) => b.addEventListener('click', () => { state.tab = b.dataset.tab; saveUI(); render(); }));

  // View interactions (event delegation)
  const view = $('#view');
  view.addEventListener('click', async (e) => {
    if (e.target.closest('[data-stop]')) return; // checkbox labels handle themselves
    const el = e.target.closest('[data-action]');
    if (!el) return;
    const a = el.dataset.action;
    if (a === 'sort') {
      const key = el.dataset.key;
      state.sort = state.sort.key === key ? { key, dir: -state.sort.dir } : { key, dir: ['qty', 'value', 'custs', 'price'].includes(key) ? -1 : 1 };
      render();
    } else if (a === 'toggle') {
      const k = el.dataset.key;
      state.open.has(k) ? state.open.delete(k) : state.open.add(k);
      render();
    } else if (a === 'toggle-cust') {
      const docs = [...new Set(state.rows.filter((r) => r.custCode === el.dataset.cust).map((r) => r.doc))];
      const allDone = docs.every((d) => state.delivered[d]);
      setDelivered(docs, !allDone);
    } else if (a === 'cust-filter') {
      state.custFilter = el.dataset.filter; saveUI(); render();
    } else if (a === 'copy-supplier') {
      const text = supplierText(el.dataset.supplier);
      try { await navigator.clipboard.writeText(text); toast('הרשימה הועתקה — אפשר להדביק במייל / וואטסאפ / אקסל'); }
      catch (err) { prompt('העתיקו את הטקסט:', text); }
    }
  });
  view.addEventListener('change', (e) => {
    const el = e.target;
    if (el.dataset && el.dataset.action === 'toggle-doc') setDelivered([el.dataset.doc], el.checked);
  });
}

/* ---------------- init ---------------- */
bind();
populateSupplierFilter();
render();
