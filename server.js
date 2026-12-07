const express = require('express');
const { google } = require('googleapis');
const compression = require('compression');
const cors = require('cors');
const path = require('path');
const fs = require('fs');

const app = express();
app.use(compression());
app.use(cors());
app.use(express.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname, 'public')));

// ── Google Sheets Auth ────────────────────────────────────────────
let sheetsAuth = null;
let DB_ID = null;

function getAuth() {
  if (sheetsAuth) return sheetsAuth;
  const keyFile = path.join(__dirname, 'credentials.json');
  if (!fs.existsSync(keyFile)) throw new Error('credentials.json not found');
  const key = JSON.parse(fs.readFileSync(keyFile));
  sheetsAuth = new google.auth.JWT(
    key.client_email, null, key.private_key,
    ['https://www.googleapis.com/auth/spreadsheets']
  );
  return sheetsAuth;
}

function getSheets() {
  return google.sheets({ version: 'v4', auth: getAuth() });
}

function getDbId() {
  if (DB_ID) return DB_ID;
  const cfgFile = path.join(__dirname, 'db_config.json');
  if (fs.existsSync(cfgFile)) {
    DB_ID = JSON.parse(fs.readFileSync(cfgFile)).id;
  }
  if (!DB_ID) throw new Error('No database connected');
  return DB_ID;
}

function saveDbId(id) {
  DB_ID = id;
  fs.writeFileSync(path.join(__dirname, 'db_config.json'), JSON.stringify({ id }));
}

// Sheet name constants
const S = {
  PRODUCTS: 'Products',
  CUSTOMERS: 'Customers',
  ORDERS: 'Orders',
  ITEMS: 'Order Items',
  BOSSES: 'Bosses',
  CP: 'Customer Prices',
  EXPENSES: 'Expenses',
  DASH: 'Dashboard',
  REPORTS: 'Reports'
};

// ── Helpers ───────────────────────────────────────────────────────
function _n(v) { const n = parseFloat(String(v || 0).replace(/[£,\s]/g, '')); return isNaN(n) ? 0 : n; }

function _parseDate(s) {
  if (!s) return null;
  if (s instanceof Date) return s;
  const m = String(s).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  const d = new Date(String(s));
  return isNaN(d) ? null : d;
}

function fmtDate(d) {
  if (!d || isNaN(d)) return '';
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

function todayStr() { return fmtDate(new Date()); }

// ── Sheet Reading ────────────────────────────────────────────────
let _cache = {};
const CACHE_TTL = 30000; // 30 seconds

async function getSheetData(sheetName, useCache = true) {
  const cacheKey = sheetName;
  if (useCache && _cache[cacheKey] && (Date.now() - _cache[cacheKey].ts) < CACHE_TTL) {
    return _cache[cacheKey].data;
  }
  const sheets = getSheets();
  const id = getDbId();
  try {
    const res = await sheets.spreadsheets.values.get({
      spreadsheetId: id,
      range: `'${sheetName}'`
    });
    const rows = res.data.values || [];
    if (useCache) _cache[cacheKey] = { data: rows, ts: Date.now() };
    return rows;
  } catch (e) {
    if (e.message && e.message.includes('Unable to parse range')) return [];
    throw e;
  }
}

function invalidateCache(...names) {
  if (names.length === 0) { _cache = {}; return; }
  names.forEach(n => delete _cache[n]);
}

async function appendRow(sheetName, values) {
  const sheets = getSheets();
  invalidateCache(sheetName);
  await sheets.spreadsheets.values.append({
    spreadsheetId: getDbId(),
    range: `'${sheetName}'!A1`,
    valueInputOption: 'RAW',
    resource: { values: [values] }
  });
}

async function updateRow(sheetName, row, values) {
  // row is 1-based
  const sheets = getSheets();
  invalidateCache(sheetName);
  const colLetter = String.fromCharCode(64 + values.length);
  await sheets.spreadsheets.values.update({
    spreadsheetId: getDbId(),
    range: `'${sheetName}'!A${row}:${colLetter}${row}`,
    valueInputOption: 'RAW',
    resource: { values: [values] }
  });
}

async function batchUpdate(sheetName, rowValues) {
  // rowValues: array of {row, values}
  if (!rowValues.length) return;
  const sheets = getSheets();
  invalidateCache(sheetName);
  const data = rowValues.map(({ row, values }) => {
    const colLetter = String.fromCharCode(64 + values.length);
    return {
      range: `'${sheetName}'!A${row}:${colLetter}${row}`,
      values: [values]
    };
  });
  await sheets.spreadsheets.values.batchUpdate({
    spreadsheetId: getDbId(),
    resource: { valueInputOption: 'RAW', data }
  });
}

// Delete a row by sheet row index (1-based)
async function deleteRow(sheetName, rowIndex) {
  const sheets = getSheets();
  const id = getDbId();
  invalidateCache(sheetName);
  // Get spreadsheet to find sheetId
  const meta = await sheets.spreadsheets.get({ spreadsheetId: id });
  const sheet = meta.data.sheets.find(s => s.properties.title === sheetName);
  if (!sheet) throw new Error(`Sheet ${sheetName} not found`);
  const sheetId = sheet.properties.sheetId;
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: id,
    resource: {
      requests: [{
        deleteDimension: {
          range: { sheetId, dimension: 'ROWS', startIndex: rowIndex - 1, endIndex: rowIndex }
        }
      }]
    }
  });
}

// ── Week Settings ────────────────────────────────────────────────
let weekSettings = null;
const WEEK_CFG = path.join(__dirname, 'week_config.json');

function getWeekSettings() {
  let stored = null;
  if (fs.existsSync(WEEK_CFG)) stored = JSON.parse(fs.readFileSync(WEEK_CFG)).startISO;
  const now = new Date();
  let start;
  if (stored) {
    start = new Date(stored);
  } else {
    start = new Date(now);
    const d = start.getDay();
    start.setDate(start.getDate() - (d === 0 ? 6 : d - 1));
    start.setHours(0, 0, 0, 0);
  }
  const week = Math.max(1, Math.floor((now - start) / (7 * 24 * 60 * 60 * 1000)) + 1);
  return {
    startISO: start.toISOString().slice(0, 10),
    startDisplay: fmtDate(start),
    currentWeek: week,
    todayISO: now.toISOString().slice(0, 10),
    todayDisplay: todayStr()
  };
}

function saveWeekStart(iso) {
  fs.writeFileSync(WEEK_CFG, JSON.stringify({ startISO: iso }));
  return getWeekSettings();
}

// ── Products ─────────────────────────────────────────────────────
async function getProducts() {
  const rows = await getSheetData(S.PRODUCTS);
  if (rows.length < 2) return [];
  const hdr = rows[0].map(h => String(h).toLowerCase().replace(/[^a-z]/g, ''));
  let ci = hdr.indexOf('id') >= 0 ? hdr.indexOf('id') : 0;
  let cn = hdr.findIndex(h => h === 'productname' || h === 'name'); if (cn < 0) cn = 1;
  let cs = hdr.findIndex(h => h === 'sell' || h === 'sell£' || h === 'sellprice'); if (cs < 0) cs = 3;
  let cc = hdr.findIndex(h => h === 'cost' || h === 'cost£' || h === 'costprice'); if (cc < 0) cc = 4;
  return rows.slice(1).map((r, i) => {
    const name = String(r[cn] || '').trim();
    if (!name) return null;
    return { row: i + 2, id: String(r[ci] || ''), name, sell: _n(r[cs]), cost: _n(r[cc]) };
  }).filter(Boolean);
}

async function getCustomerPrices(customerName) {
  const rows = await getSheetData(S.CP);
  const out = {};
  if (rows.length < 2) return out;
  const q = String(customerName || '').toLowerCase().trim();
  rows.slice(1).forEach(r => {
    if (String(r[0] || '').toLowerCase().trim() === q) {
      const p = String(r[1] || '').toLowerCase().trim();
      if (p) out[p] = _n(r[2]);
    }
  });
  return out;
}

// ── Parse Order Text ──────────────────────────────────────────────
function parseOrderText(raw) {
  const lines = raw.split('\n').map(l => l.trim()).filter(Boolean);
  let customer = '', ref = '', items = [];
  const skipKw = ['total', 'previous', 'updated', 'balance', 'invoice', 'subtotal'];
  if (lines.length) {
    const first = lines[0];
    const m1 = first.match(/^\(?([^)#\n]+?)\)?\s*[-:]\s*#?(\w{3,})\s*$/);
    if (m1) { customer = m1[1].trim().replace(/^\(|\)$/g, '').trim(); ref = '#' + m1[2]; }
    else {
      const m2 = first.match(/^(.+?)\s+#(\w{3,})\s*$/);
      if (m2) { customer = m2[1].trim(); ref = '#' + m2[2]; }
      else if (!/\(\s*[\d.]+\s*[xX]/.test(first)) customer = first.replace(/[:#()]/g, '').trim();
    }
  }
  const re = /^(.+?)\s*\(\s*([\d.]+)\s*[xX]\s*([\d.]+)\s*\)\s*[-=]\s*\(?[£$]?([\d,]+\.?\d*)\)?/i;
  lines.forEach(line => {
    const low = line.toLowerCase();
    for (const k of skipKw) { if (low.indexOf(k) === 0) return; }
    const m = line.match(re);
    if (m) {
      const qty = parseFloat(m[2]) || 1, price = parseFloat(m[3]) || 0;
      const total = parseFloat(m[4].replace(/,/g, '')) || (qty * price);
      items.push({ name: m[1].trim(), qty, unitSell: price, total: +total.toFixed(2), unitCost: 0 });
    }
  });
  return { customer, ref, items };
}

// ── Fuzzy Cost Lookup ─────────────────────────────────────────────
function findCostFuzzy(name, products) {
  const k = name.toLowerCase().trim();
  // Exact match first
  for (const p of products) {
    if (p.cost > 0 && p.name.toLowerCase().trim() === k) return p.cost;
  }
  // Fuzzy fallback
  for (const p of products) {
    if (p.cost > 0 && (p.name.toLowerCase().trim().indexOf(k) >= 0 || k.indexOf(p.name.toLowerCase().trim()) >= 0)) return p.cost;
  }
  return 0;
}

// ── Duplicate Check ───────────────────────────────────────────────
async function checkDuplicate(boss, customer, ref) {
  boss = String(boss || '').trim();
  customer = String(customer || '').trim();
  ref = String(ref || '').trim();
  const rows = await getSheetData(S.ORDERS);
  if (rows.length < 2) return { isDuplicate: false };
  for (const r of rows.slice(1)) {
    if (String(r[2] || '').trim() === boss &&
      String(r[3] || '').trim().toLowerCase() === customer.toLowerCase() &&
      String(r[4] || '').trim() === ref) {
      return { isDuplicate: true, existingId: String(r[0]), existingDate: String(r[1]) };
    }
  }
  return { isDuplicate: false };
}

// ── Save Order ────────────────────────────────────────────────────
async function saveOrder(od) {
  invalidateCache(S.ORDERS, S.ITEMS, S.PRODUCTS);
  const products = await getProducts();
  const costMap = {};
  products.forEach(p => { if (p.cost > 0) costMap[p.name.toLowerCase().trim()] = p.cost; });

  // Get next order ID
  const oRows = await getSheetData(S.ORDERS, false);
  let nextNum = 1;
  if (oRows.length > 1) {
    oRows.slice(1).forEach(r => {
      const m = String(r[0] || '').match(/ORD-(\d+)/);
      if (m) nextNum = Math.max(nextNum, parseInt(m[1]) + 1);
    });
  }
  const orderId = 'ORD-' + String(nextNum).padStart(4, '0');

  const dateObj = od.date ? new Date(od.date) : new Date();
  const month = dateObj.toLocaleString('en-GB', { month: 'short', year: 'numeric' });
  const dateStr = od.date ? od.date : todayStr();

  let tR = 0, tC = 0, tP = 0;
  const missing = [];
  const itemRows = [];
  const iRows = await getSheetData(S.ITEMS, false);
  let nextItem = iRows.length > 1 ? iRows.length : 1;

  od.items.forEach(it => {
    const qty = parseFloat(it.qty) || 0;
    const sell = parseFloat(it.unitSell) || 0;
    const rev = parseFloat(it.total) || (qty * sell);
    let cost = parseFloat(it.unitCost) || 0;
    if (cost <= 0) {
      cost = findCostFuzzy(it.name, products);
      if (cost <= 0) missing.push(it.name);
    }
    const tc = +(cost * qty).toFixed(2);
    const profit = +(rev - tc).toFixed(2);
    tR += rev; tC += tc; tP += profit;
    nextItem++;
    itemRows.push([nextItem - 1, orderId, it.name, qty, sell, rev, cost, tc, profit, od.type]);
  });

  const margin = tR > 0 ? ((tP / tR) * 100).toFixed(1) + '%' : '0%';
  const orderRow = [orderId, dateStr, od.boss, od.customer, od.ref, od.type, od.items.length, +tR.toFixed(2), +tC.toFixed(2), +tP.toFixed(2), margin, od.week, month, 'Complete'];

  // Write items and order in parallel
  const sheets = getSheets();
  const id = getDbId();

  if (itemRows.length) {
    await sheets.spreadsheets.values.append({
      spreadsheetId: id,
      range: `'${S.ITEMS}'!A1`,
      valueInputOption: 'RAW',
      resource: { values: itemRows }
    });
  }

  await sheets.spreadsheets.values.append({
    spreadsheetId: id,
    range: `'${S.ORDERS}'!A1`,
    valueInputOption: 'RAW',
    resource: { values: [orderRow] }
  });

  invalidateCache(S.ORDERS, S.ITEMS);
  return { orderId, revenue: +tR.toFixed(2), cost: +tC.toFixed(2), profit: +tP.toFixed(2), missing };
}

// ── Get Orders ────────────────────────────────────────────────────
async function getOrders(f) {
  const rows = await getSheetData(S.ORDERS);
  if (rows.length < 2) return [];
  let data = rows.slice(1).filter(r => r[0]).map(r => ({
    orderId: String(r[0] || ''),
    date: String(r[1] || ''),
    boss: String(r[2] || ''),
    customer: String(r[3] || ''),
    ref: String(r[4] || ''),
    type: String(r[5] || ''),
    items: r[6] || 0,
    revenue: _n(r[7]),
    cost: _n(r[8]),
    profit: _n(r[9]),
    margin: String(r[10] || '0%'),
    week: r[11] || 0,
    month: String(r[12] || ''),
    status: String(r[13] || 'Complete')
  }));
  f = f || {};
  if (f.boss) data = data.filter(r => r.boss.trim() === f.boss);
  if (f.type) data = data.filter(r => r.type.trim() === f.type);
  if (f.week) data = data.filter(r => String(r.week) === String(f.week));
  if (f.customer) {
    const q = f.customer.toLowerCase();
    data = data.filter(r => r.customer.toLowerCase().includes(q) || r.ref.toLowerCase().includes(q));
  }
  return data.reverse();
}

// ── Get Order Items ───────────────────────────────────────────────
async function getOrderItems(orderId) {
  const rows = await getSheetData(S.ITEMS);
  if (rows.length < 2) return [];
  return rows.slice(1)
    .filter(r => String(r[1]) === String(orderId))
    .map(r => ({
      name: String(r[2] || ''),
      qty: _n(r[3]),
      unitSell: _n(r[4]),
      revenue: _n(r[5]),
      unitCost: _n(r[6]),
      totalCost: _n(r[7]),
      profit: _n(r[8]),
      type: String(r[9] || '')
    }));
}

async function getOrderItemsForEdit(orderId) {
  const rows = await getSheetData(S.ITEMS, false);
  if (rows.length < 2) return [];
  const out = [];
  rows.slice(1).forEach((r, i) => {
    if (String(r[1]) === String(orderId)) {
      out.push({ rowNum: i + 2, name: String(r[2] || ''), qty: _n(r[3]), unitSell: _n(r[4]), revenue: _n(r[5]), unitCost: _n(r[6]), totalCost: _n(r[7]), profit: _n(r[8]) });
    }
  });
  return out;
}

// ── Delete Order ──────────────────────────────────────────────────
async function deleteOrder(orderId) {
  invalidateCache(S.ORDERS, S.ITEMS);
  // Find order row
  const oRows = await getSheetData(S.ORDERS, false);
  let oRowIdx = -1;
  for (let i = 1; i < oRows.length; i++) {
    if (String(oRows[i][0]) === String(orderId)) { oRowIdx = i + 1; break; }
  }
  // Find item rows
  const iRows = await getSheetData(S.ITEMS, false);
  const itemRowIdxs = [];
  for (let i = 1; i < iRows.length; i++) {
    if (String(iRows[i][1]) === String(orderId)) itemRowIdxs.push(i + 1);
  }

  const sheets = getSheets();
  const id = getDbId();
  const meta = await sheets.spreadsheets.get({ spreadsheetId: id });

  const getSheetId = name => meta.data.sheets.find(s => s.properties.title === name)?.properties.sheetId;

  const requests = [];
  // Delete in reverse order to maintain row indices
  [...itemRowIdxs].sort((a, b) => b - a).forEach(row => {
    requests.push({ deleteDimension: { range: { sheetId: getSheetId(S.ITEMS), dimension: 'ROWS', startIndex: row - 1, endIndex: row } } });
  });
  if (oRowIdx > 0) {
    requests.push({ deleteDimension: { range: { sheetId: getSheetId(S.ORDERS), dimension: 'ROWS', startIndex: oRowIdx - 1, endIndex: oRowIdx } } });
  }

  if (requests.length) {
    await sheets.spreadsheets.batchUpdate({ spreadsheetId: id, resource: { requests } });
  }
  return { ok: oRowIdx > 0 };
}

// ── Update Order Items ────────────────────────────────────────────
async function updateOrderItems(orderId, updates, meta) {
  invalidateCache(S.ORDERS, S.ITEMS);
  const sheets = getSheets();
  const id = getDbId();

  if (meta && !updates.length) {
    // Just update metadata (boss/type)
    const oRows = await getSheetData(S.ORDERS, false);
    for (let i = 1; i < oRows.length; i++) {
      if (String(oRows[i][0]) === String(orderId)) {
        const data = [];
        if (meta.boss !== undefined) {
          data.push({ range: `'${S.ORDERS}'!C${i + 1}`, values: [[meta.boss]] });
        }
        if (meta.type !== undefined) {
          data.push({ range: `'${S.ORDERS}'!F${i + 1}`, values: [[meta.type]] });
        }
        if (data.length) {
          await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: id, resource: { valueInputOption: 'RAW', data } });
        }
        break;
      }
    }
    return { ok: true, totRev: 0, totCost: 0, totProfit: 0, hasReturn: false };
  }

  // Get item rows
  const iRowsFull = await getSheetData(S.ITEMS, false);
  const updateData = [];
  updates.forEach(u => {
    const row = u.rowNum;
    const q = parseFloat(u.newQty), s = parseFloat(u.newUnitSell) || 0;
    const cost = _n(iRowsFull[row - 2] && iRowsFull[row - 2][6]);
    const rev = +(q * s).toFixed(2), tc = +(cost * q).toFixed(2), profit = +(rev - tc).toFixed(2);
    updateData.push(
      { range: `'${S.ITEMS}'!D${row}`, values: [[q]] },
      { range: `'${S.ITEMS}'!E${row}:I${row}`, values: [[s, rev, cost, tc, profit]] }
    );
  });
  if (updateData.length) {
    await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: id, resource: { valueInputOption: 'RAW', data: updateData } });
  }

  // Recalculate totals
  const iRows = await getSheetData(S.ITEMS, false);
  const upd = iRows.slice(1).filter(r => String(r[1]) === String(orderId));
  let tR = 0, tC = 0, tP = 0;
  upd.forEach(r => { tR += _n(r[5]); tC += _n(r[7]); tP += _n(r[8]); });
  const margin = tR !== 0 ? ((tP / Math.abs(tR)) * 100).toFixed(1) + '%' : '0%';
  const hasReturn = upd.some(r => _n(r[3]) < 0);
  const now = todayStr() + ' ' + new Date().toTimeString().slice(0, 5);
  const statusNote = hasReturn ? `Edited + Return (${now})` : `Complete (edited ${now})`;

  const oRows = await getSheetData(S.ORDERS, false);
  for (let i = 1; i < oRows.length; i++) {
    if (String(oRows[i][0]) === String(orderId)) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId: id,
        resource: {
          valueInputOption: 'RAW',
          data: [
            { range: `'${S.ORDERS}'!G${i + 1}:K${i + 1}`, values: [[upd.length, +tR.toFixed(2), +tC.toFixed(2), +tP.toFixed(2), margin]] },
            { range: `'${S.ORDERS}'!N${i + 1}`, values: [[statusNote]] }
          ]
        }
      });
      break;
    }
  }

  invalidateCache(S.ORDERS, S.ITEMS);
  return { ok: true, orderId, totRev: +tR.toFixed(2), totCost: +tC.toFixed(2), totProfit: +tP.toFixed(2), margin, hasReturn, itemCount: upd.length };
}

// ── Customers & Bosses ────────────────────────────────────────────
async function getCustomers() {
  const rows = await getSheetData(S.CUSTOMERS);
  if (rows.length < 2) return [];
  return rows.slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]), name: String(r[1] || ''), phone: String(r[2] || ''),
    type: String(r[3] || 'Retail'), created: String(r[4] || ''), orders: r[5] || 0
  }));
}

async function saveCustomer(c) {
  invalidateCache(S.CUSTOMERS);
  const rows = await getSheetData(S.CUSTOMERS, false);
  if (c.id && rows.length > 1) {
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(c.id)) {
        await updateRow(S.CUSTOMERS, i + 1, [rows[i][0], c.name, c.phone || '', c.type || 'Retail', rows[i][4] || todayStr(), rows[i][5] || 0]);
        return { ok: true, action: 'updated' };
      }
    }
  }
  let n = 1;
  if (rows.length > 1) rows.slice(1).forEach(r => { const m = String(r[0] || '').match(/C(\d+)/); if (m) n = Math.max(n, parseInt(m[1]) + 1); });
  await appendRow(S.CUSTOMERS, ['C' + String(n).padStart(4, '0'), c.name, c.phone || '', c.type || 'Retail', todayStr(), 0]);
  return { ok: true, action: 'created' };
}

async function getBosses() {
  const rows = await getSheetData(S.BOSSES);
  if (rows.length < 2) return [];
  return rows.slice(1).filter(r => r[0] && r[1]).map(r => ({
    id: String(r[0]), name: String(r[1]), email: String(r[2] || ''),
    role: String(r[3] || ''), active: String(r[4] || 'Yes')
  }));
}

async function saveBoss(b) {
  invalidateCache(S.BOSSES);
  const rows = await getSheetData(S.BOSSES, false);
  if (b.id && rows.length > 1) {
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(b.id)) {
        await updateRow(S.BOSSES, i + 1, [b.id, b.name, b.email || '', b.role || 'Manager', b.active || 'Yes']);
        return { ok: true, action: 'updated' };
      }
    }
  }
  let n = 1;
  if (rows.length > 1) rows.slice(1).forEach(r => { const m = String(r[0] || '').match(/B(\d+)/); if (m) n = Math.max(n, parseInt(m[1]) + 1); });
  await appendRow(S.BOSSES, ['B' + String(n).padStart(3, '0'), b.name, b.email || '', b.role || 'Manager', b.active || 'Yes']);
  return { ok: true, action: 'created' };
}

// ── Form Data ─────────────────────────────────────────────────────
async function getFormData() {
  const [bosses, customers] = await Promise.all([getBosses(), getCustomers()]);
  const week = getWeekSettings();
  return { bosses, customers, week };
}

// ── Expenses ──────────────────────────────────────────────────────
async function getExpenses(f) {
  const rows = await getSheetData(S.EXPENSES);
  if (rows.length < 2) return [];
  f = f || {};
  const dtFrom = f.df ? new Date(f.df) : null;
  const dtTo = f.dt ? new Date(f.dt) : null;
  if (dtTo) dtTo.setHours(23, 59, 59, 999);
  return rows.slice(1).filter(r => r[0]).map(r => {
    const dObj = _parseDate(r[1]);
    if (dtFrom && dObj && dObj < dtFrom) return null;
    if (dtTo && dObj && dObj > dtTo) return null;
    if (f.boss && String(r[5]) !== f.boss) return null;
    if (f.category && String(r[2]) !== f.category) return null;
    return { id: String(r[0]), date: String(r[1] || ''), category: String(r[2] || ''), description: String(r[3] || ''), amount: _n(r[4]), boss: String(r[5] || ''), notes: String(r[6] || '') };
  }).filter(Boolean).sort((a, b) => b.id > a.id ? 1 : -1);
}

async function saveExpense(d) {
  invalidateCache(S.EXPENSES);
  const amt = parseFloat(String(d.amount || 0).replace(/[£,]/g, '')) || 0;
  if (amt <= 0) throw new Error('Amount must be greater than 0');
  if (!d.date) throw new Error('Date is required');
  if (!d.category) throw new Error('Category is required');
  if (d.id) {
    const rows = await getSheetData(S.EXPENSES, false);
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(d.id)) {
        await updateRow(S.EXPENSES, i + 1, [d.id, d.date, d.category, d.description || '', amt, d.boss || '', d.notes || '']);
        return { ok: true, id: d.id };
      }
    }
    throw new Error('Expense not found');
  }
  const newId = 'EXP' + Date.now();
  await appendRow(S.EXPENSES, [newId, d.date, d.category, d.description || '', amt, d.boss || '', d.notes || '']);
  return { ok: true, id: newId };
}

async function deleteExpense(id) {
  invalidateCache(S.EXPENSES);
  const rows = await getSheetData(S.EXPENSES, false);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) {
      await deleteRow(S.EXPENSES, i + 1);
      return { ok: true };
    }
  }
  throw new Error('Expense not found');
}

// ── Analytics ────────────────────────────────────────────────────
async function getAnalytics(period, df, dt) {
  const empty = { totRev: 0, totCost: 0, totProfit: 0, totExpenses: 0, expCount: 0, netProfit: 0, totalOrders: 0, wRev: 0, wProfit: 0, rRev: 0, rProfit: 0, bossMap: {}, weekTrend: [], topProds: [], topCusts: [], allBossList: [], allWeeks: [], bossTypeWeek: {}, bossTopProdsList: {} };
  const [oRows, iRows, expRows] = await Promise.all([
    getSheetData(S.ORDERS),
    getSheetData(S.ITEMS),
    getSheetData(S.EXPENSES)
  ]);
  if (oRows.length < 2) return empty;

  let dtFrom = df ? new Date(df) : null;
  let dtTo = dt ? new Date(dt) : null;
  if (dtTo) dtTo.setHours(23, 59, 59, 999);

  // Filter orders by period
  const ws = getWeekSettings();
  const weekStart = new Date(ws.startISO);

  const orders = oRows.slice(1).filter(r => r[0]).map(r => {
    const d = _parseDate(r[1]);
    return { orderId: String(r[0]), date: d, boss: String(r[2] || ''), customer: String(r[3] || ''), type: String(r[5] || ''), items: r[6] || 0, revenue: _n(r[7]), cost: _n(r[8]), profit: _n(r[9]), week: r[11] || 0, month: String(r[12] || '') };
  });

  let filtered = orders;
  if (period === 'week') { filtered = orders.filter(o => o.week === ws.currentWeek); }
  else if (period === 'month') {
    const now = new Date();
    filtered = orders.filter(o => o.date && o.date.getMonth() === now.getMonth() && o.date.getFullYear() === now.getFullYear());
  } else if (period === 'today') {
    const todayStart = new Date(); todayStart.setHours(0, 0, 0, 0);
    const todayEnd = new Date(); todayEnd.setHours(23, 59, 59, 999);
    filtered = orders.filter(o => o.date && o.date >= todayStart && o.date <= todayEnd);
  } else if (period === 'yesterday') {
    const yStart = new Date(); yStart.setDate(yStart.getDate() - 1); yStart.setHours(0, 0, 0, 0);
    const yEnd = new Date(); yEnd.setDate(yEnd.getDate() - 1); yEnd.setHours(23, 59, 59, 999);
    filtered = orders.filter(o => o.date && o.date >= yStart && o.date <= yEnd);
  } else if (period === 'lastmonth') {
    const now = new Date();
    const lmYear = now.getMonth() === 0 ? now.getFullYear() - 1 : now.getFullYear();
    const lmMonth = now.getMonth() === 0 ? 11 : now.getMonth() - 1;
    filtered = orders.filter(o => o.date && o.date.getMonth() === lmMonth && o.date.getFullYear() === lmYear);
  } else if (period === 'custom' && (dtFrom || dtTo)) {
    filtered = orders.filter(o => {
      if (!o.date) return true;
      if (dtFrom && o.date < dtFrom) return false;
      if (dtTo && o.date > dtTo) return false;
      return true;
    });
  }

  let totRev = 0, totCost = 0, totProfit = 0, wRev = 0, wProfit = 0, rRev = 0, rProfit = 0;
  const bossMap = {}, weekMap = {}, custMap = {};
  filtered.forEach(o => {
    totRev += o.revenue; totCost += o.cost; totProfit += o.profit;
    if (o.type.toLowerCase().includes('whole')) { wRev += o.revenue; wProfit += o.profit; }
    else { rRev += o.revenue; rProfit += o.profit; }
    if (!bossMap[o.boss]) bossMap[o.boss] = { rev: 0, profit: 0, orders: 0 };
    bossMap[o.boss].rev += o.revenue; bossMap[o.boss].profit += o.profit; bossMap[o.boss].orders++;
    const wk = String(o.week);
    if (!weekMap[wk]) weekMap[wk] = { week: wk, rev: 0, profit: 0, orders: 0 };
    weekMap[wk].rev += o.revenue; weekMap[wk].profit += o.profit; weekMap[wk].orders++;
    if (!custMap[o.customer]) custMap[o.customer] = { name: o.customer, rev: 0, profit: 0, orders: 0 };
    custMap[o.customer].rev += o.revenue; custMap[o.customer].profit += o.profit; custMap[o.customer].orders++;
  });

  // Product performance from items
  const prodMap = {};
  const filteredIds = new Set(filtered.map(o => o.orderId));
  if (iRows.length > 1) {
    iRows.slice(1).forEach(r => {
      if (!filteredIds.has(String(r[1]))) return;
      const pName = String(r[2] || '').trim();
      if (!pName) return;
      if (!prodMap[pName]) prodMap[pName] = { name: pName, rev: 0, profit: 0, qty: 0 };
      prodMap[pName].rev += _n(r[5]); prodMap[pName].profit += _n(r[8]); prodMap[pName].qty += _n(r[3]);
    });
  }

  // Expenses
  let totExpenses = 0, expCount = 0;
  if (expRows.length > 1) {
    expRows.slice(1).forEach(r => {
      if (!r[0]) return;
      const d = _parseDate(r[1]);
      if (dtFrom && d && d < dtFrom) return;
      if (dtTo && d && d > dtTo) return;
      if (period === 'week') { if (!d || d < weekStart) return; }
      else if (period === 'month') { const now = new Date(); if (!d || d.getMonth() !== now.getMonth() || d.getFullYear() !== now.getFullYear()) return; }
      else if (period === 'today') { const ts = new Date(); ts.setHours(0,0,0,0); const te = new Date(); te.setHours(23,59,59,999); if (!d || d < ts || d > te) return; }
      else if (period === 'yesterday') { const ys = new Date(); ys.setDate(ys.getDate()-1); ys.setHours(0,0,0,0); const ye = new Date(); ye.setDate(ye.getDate()-1); ye.setHours(23,59,59,999); if (!d || d < ys || d > ye) return; }
      else if (period === 'lastmonth') { const now = new Date(); const lm = now.getMonth()===0?11:now.getMonth()-1; const ly = now.getMonth()===0?now.getFullYear()-1:now.getFullYear(); if (!d || d.getMonth()!==lm || d.getFullYear()!==ly) return; }
      totExpenses += _n(r[4]); expCount++;
    });
  }

  const topProds = Object.values(prodMap).sort((a, b) => b.profit - a.profit).slice(0, 10);
  const topCusts = Object.values(custMap).sort((a, b) => b.rev - a.rev).slice(0, 10);
  const weekTrend = Object.values(weekMap).sort((a, b) => Number(a.week) - Number(b.week));
  const allWeeks = [...new Set(orders.map(o => String(o.week)).filter(Boolean))].sort((a, b) => Number(a) - Number(b));
  const allBossList = Object.keys(bossMap);

  return {
    totRev: +totRev.toFixed(2), totCost: +totCost.toFixed(2), totProfit: +totProfit.toFixed(2),
    totExpenses: +totExpenses.toFixed(2), expCount, netProfit: +(totProfit - totExpenses).toFixed(2),
    totalOrders: filtered.length, wRev: +wRev.toFixed(2), wProfit: +wProfit.toFixed(2),
    rRev: +rRev.toFixed(2), rProfit: +rProfit.toFixed(2),
    bossMap, weekTrend, topProds, topCusts, allBossList, allWeeks, bossTypeWeek: {}, bossTopProdsList: {}
  };
}

// ── Products Management ───────────────────────────────────────────
async function updatePrice(row, sell, cost) {
  row = parseInt(row);
  const s = _n(sell), c = _n(cost), p = s - c, m = s > 0 ? ((p / s) * 100).toFixed(1) + '%' : '0%';
  invalidateCache(S.PRODUCTS);
  await updateRow(S.PRODUCTS, row, null); // Partial — update specific cells
  const sheets = getSheets();
  await sheets.spreadsheets.values.batchUpdate({
    spreadsheetId: getDbId(),
    resource: {
      valueInputOption: 'RAW',
      data: [
        { range: `'${S.PRODUCTS}'!D${row}:G${row}`, values: [[s, c, p, m]] }
      ]
    }
  });
  invalidateCache(S.PRODUCTS);
  return { ok: true };
}

async function addProduct(name, sell, cost) {
  invalidateCache(S.PRODUCTS);
  const rows = await getSheetData(S.PRODUCTS, false);
  let n = 1;
  if (rows.length > 1) rows.slice(1).forEach(r => { const m = String(r[0] || '').match(/P(\d+)/); if (m) n = Math.max(n, parseInt(m[1]) + 1); });
  const id = 'P' + String(n).padStart(4, '0');
  const s = _n(sell), c = _n(cost), p = s - c, mg = s > 0 ? ((p / s) * 100).toFixed(1) + '%' : '0%';
  await appendRow(S.PRODUCTS, [id, name, '', s, c, p, mg, 'Yes']);
  return { ok: true, id };
}

async function bulkUpdateCostPrice(productName, newCost, filterBoss, filterFrom, filterTo) {
  invalidateCache(S.ORDERS, S.ITEMS, S.PRODUCTS);
  newCost = parseFloat(newCost) || 0;
  if (newCost <= 0) throw new Error('Cost must be > 0');
  const pLow = productName.toLowerCase().trim();
  const dtFrom = filterFrom ? new Date(filterFrom) : null;
  const dtTo = filterTo ? new Date(filterTo) : null;
  if (dtTo) dtTo.setHours(23, 59, 59, 999);

  const [oRows, iRows, pRows] = await Promise.all([
    getSheetData(S.ORDERS, false),
    getSheetData(S.ITEMS, false),
    getSheetData(S.PRODUCTS, false)
  ]);

  // Build order map
  const ordMap = {};
  if (oRows.length > 1) {
    oRows.slice(1).forEach((r, i) => {
      if (!r[0]) return;
      ordMap[String(r[0])] = { boss: String(r[2] || ''), date: _parseDate(r[1]), row: i + 2 };
    });
  }

  // Find matching item rows
  const updatedRows = [];
  const updOrds = new Set();
  const iData = iRows.slice(1);
  iData.forEach((r, ii) => {
    if (String(r[2] || '').toLowerCase().trim() !== pLow) return;
    const oid = String(r[1]);
    const ord = ordMap[oid]; if (!ord) return;
    if (filterBoss && ord.boss !== filterBoss) return;
    if (dtFrom && ord.date && ord.date < dtFrom) return;
    if (dtTo && ord.date && ord.date > dtTo) return;
    const qty = _n(r[3]), rev = _n(r[5]);
    const tc = +(newCost * qty).toFixed(2), profit = +(rev - tc).toFixed(2);
    iData[ii][6] = newCost; iData[ii][7] = tc; iData[ii][8] = profit;
    updatedRows.push({ row: ii + 2, values: [newCost, tc, profit] });
    updOrds.add(oid);
  });

  if (!updatedRows.length) return { ok: true, itemsUpdated: 0, ordersAffected: 0, newCost };

  const sheets = getSheets();
  const id = getDbId();

  // Write item updates
  const itemData = updatedRows.map(({ row, values }) => ({
    range: `'${S.ITEMS}'!G${row}:I${row}`, values: [values]
  }));
  await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: id, resource: { valueInputOption: 'RAW', data: itemData } });

  // Recalculate order totals
  const ordTotals = {};
  iData.forEach(r => {
    const oid = String(r[1]);
    if (!ordMap[oid]) return;
    if (!ordTotals[oid]) ordTotals[oid] = { tR: 0, tC: 0, tP: 0 };
    ordTotals[oid].tR += _n(r[5]); ordTotals[oid].tC += _n(r[7]); ordTotals[oid].tP += _n(r[8]);
  });
  const now = todayStr() + ' ' + new Date().toTimeString().slice(0, 5);
  const ordData = [...updOrds].map(oid => {
    const ord = ordMap[oid], tot = ordTotals[oid];
    if (!ord || !tot) return null;
    const mg = tot.tR > 0 ? ((tot.tP / tot.tR) * 100).toFixed(1) + '%' : '0%';
    return { range: `'${S.ORDERS}'!H${ord.row}:N${ord.row}`, values: [[+tot.tR.toFixed(2), +tot.tC.toFixed(2), +tot.tP.toFixed(2), mg, '', '', `Cost updated ${now}`]] };
  }).filter(Boolean);
  if (ordData.length) {
    await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: id, resource: { valueInputOption: 'RAW', data: ordData } });
  }

  // Update product master
  if (pRows.length > 1) {
    for (let i = 1; i < pRows.length; i++) {
      if (String(pRows[i][1] || '').toLowerCase().trim() === pLow) {
        await sheets.spreadsheets.values.update({
          spreadsheetId: id,
          range: `'${S.PRODUCTS}'!E${i + 1}`,
          valueInputOption: 'RAW',
          resource: { values: [[newCost]] }
        });
        break;
      }
    }
  }

  invalidateCache(S.ORDERS, S.ITEMS, S.PRODUCTS);
  return { ok: true, itemsUpdated: updatedRows.length, ordersAffected: updOrds.size, newCost };
}

// ── DB Management ─────────────────────────────────────────────────
async function dbConnect(input, testOnly = false) {
  try {
    const m = String(input || '').match(/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
    const id = m ? m[1] : (String(input || '').trim().match(/^[a-zA-Z0-9_-]{20,}$/) ? String(input).trim() : null);
    if (!id) throw new Error('Invalid Spreadsheet URL or ID');
    const sheets = getSheets();
    const res = await sheets.spreadsheets.get({ spreadsheetId: id });
    const name = res.data.properties.title;
    const sheetNames = (res.data.sheets || []).map(s => s.properties.title);
    const required = Object.values(S);
    const missing = required.filter(n => !sheetNames.includes(n));
    if (!testOnly) { saveDbId(id); invalidateCache(); }
    return { ok: true, id, name, sheetCount: sheetNames.length, missing };
  } catch (e) { return { ok: false, error: e.message }; }
}

async function dbGetStatus() {
  try {
    const id = getDbId();
    const sheets = getSheets();
    const res = await sheets.spreadsheets.get({ spreadsheetId: id });
    const sheetNames = res.data.sheets.map(s => s.properties.title);
    const required = Object.values(S);
    const missing = required.filter(n => !sheetNames.includes(n));
    return { connected: true, id, name: res.data.properties.title, sheetCount: sheetNames.length, sheets: sheetNames, missing, issues: [], lastConn: new Date().toISOString() };
  } catch (e) {
    if (e.message === 'No database connected') return { connected: false, id: '', name: '', sheetCount: 0, missing: [], issues: [], lastConn: '' };
    return { connected: false, error: e.message, missing: [], issues: [] };
  }
}

async function dbCreateStructure() {
  const id = getDbId();
  const sheets = getSheets();
  const res = await sheets.spreadsheets.get({ spreadsheetId: id });
  const existing = res.data.sheets.map(s => s.properties.title);
  const headers = {
    [S.PRODUCTS]: ['SKU', 'Name', 'Sell Price', 'Cost Price', 'Category', 'Active', 'Created'],
    [S.CUSTOMERS]: ['ID', 'Name', 'Phone', 'Type', 'Created', 'Orders'],
    [S.ORDERS]: ['Order ID', 'Date', 'Boss', 'Customer', 'Ref', 'Type', 'Items', 'Revenue', 'Cost', 'Profit', 'Margin', 'Week', 'Month'],
    [S.ITEMS]: ['Item ID', 'Order ID', 'Product', 'Qty', 'Sell Price', 'Revenue', 'Cost Price', 'Cost', 'Profit'],
    [S.BOSSES]: ['ID', 'Name', 'Role', 'Email', 'Created'],
    [S.CP]: ['Customer', 'Product', 'Price', 'Updated'],
    [S.EXPENSES]: ['ID', 'Date', 'Category', 'Description', 'Amount', 'Boss'],
    [S.DASH]: ['Metric', 'Value', 'Updated'],
    [S.REPORTS]: ['Report', 'Period', 'Data', 'Generated']
  };
  const toCreate = Object.keys(headers).filter(n => !existing.includes(n));
  if (toCreate.length === 0) return { ok: true, message: 'All sheets already exist', created: [] };
  const requests = toCreate.map(title => ({ addSheet: { properties: { title } } }));
  await sheets.spreadsheets.batchUpdate({ spreadsheetId: id, resource: { requests } });
  // Add header rows
  const headerUpdates = toCreate.map(title => ({
    range: `${title}!A1`,
    values: [headers[title]]
  }));
  await sheets.spreadsheets.values.batchUpdate({
    spreadsheetId: id,
    resource: { valueInputOption: 'RAW', data: headerUpdates }
  });
  invalidateCache();
  return { ok: true, message: `Created ${toCreate.length} sheet(s)`, created: toCreate };
}

// ── API Routes ────────────────────────────────────────────────────
const wrap = fn => (req, res) => {
  Promise.resolve(fn(req, res)).catch(e => {
    console.error(e.message);
    res.status(500).json({ ok: false, error: e.message });
  });
};

app.post('/api/db/connect', wrap(async (req, res) => { res.json(await dbConnect(req.body.input, req.body.testOnly)); }));
app.get('/api/db/status', wrap(async (req, res) => { res.json(await dbGetStatus()); }));
app.post('/api/db/disconnect', (req, res) => { DB_ID = null; if (fs.existsSync(path.join(__dirname, 'db_config.json'))) fs.unlinkSync(path.join(__dirname, 'db_config.json')); invalidateCache(); res.json({ ok: true }); });
app.post('/api/db/setup', wrap(async (req, res) => { res.json(await dbCreateStructure()); }));

app.get('/api/formdata', wrap(async (req, res) => { res.json(await getFormData()); }));
app.get('/api/products', wrap(async (req, res) => { res.json(await getProducts()); }));
app.post('/api/products/add', wrap(async (req, res) => { res.json(await addProduct(req.body.name, req.body.sell, req.body.cost)); }));
app.post('/api/products/updatePrice', wrap(async (req, res) => { res.json(await updatePrice(req.body.row, req.body.sell, req.body.cost)); }));
app.post('/api/products/bulkCost', wrap(async (req, res) => { res.json(await bulkUpdateCostPrice(req.body.productName, req.body.newCost, req.body.filterBoss, req.body.filterFrom, req.body.filterTo)); }));
app.get('/api/customerprices', wrap(async (req, res) => { res.json(await getCustomerPrices(req.query.customer)); }));

app.post('/api/orders/parse', (req, res) => { res.json(parseOrderText(req.body.raw || '')); });
app.post('/api/orders/checkDuplicate', wrap(async (req, res) => { res.json(await checkDuplicate(req.body.boss, req.body.customer, req.body.ref)); }));
app.post('/api/orders/save', wrap(async (req, res) => { res.json(await saveOrder(req.body)); }));
app.get('/api/orders', wrap(async (req, res) => { res.json(await getOrders(req.query)); }));
app.get('/api/orders/:id/items', wrap(async (req, res) => { res.json(await getOrderItems(req.params.id)); }));
app.get('/api/orders/:id/items/edit', wrap(async (req, res) => { res.json(await getOrderItemsForEdit(req.params.id)); }));
app.post('/api/orders/:id/update', wrap(async (req, res) => { res.json(await updateOrderItems(req.params.id, req.body.updates || [], req.body.meta)); }));
app.delete('/api/orders/:id', wrap(async (req, res) => { res.json(await deleteOrder(req.params.id)); }));

app.get('/api/customers', wrap(async (req, res) => { res.json(await getCustomers()); }));
app.post('/api/customers/save', wrap(async (req, res) => { res.json(await saveCustomer(req.body)); }));
app.get('/api/bosses', wrap(async (req, res) => { res.json(await getBosses()); }));
app.post('/api/bosses/save', wrap(async (req, res) => { res.json(await saveBoss(req.body)); }));

app.get('/api/analytics', wrap(async (req, res) => { res.json(await getAnalytics(req.query.period, req.query.df, req.query.dt)); }));

app.get('/api/expenses', wrap(async (req, res) => { res.json(await getExpenses(req.query)); }));
app.post('/api/expenses/save', wrap(async (req, res) => { res.json(await saveExpense(req.body)); }));
app.delete('/api/expenses/:id', wrap(async (req, res) => { res.json(await deleteExpense(req.params.id)); }));

app.get('/api/week', (req, res) => { res.json(getWeekSettings()); });
app.post('/api/week/save', (req, res) => { res.json(saveWeekStart(req.body.iso)); });

// ── WhatsApp (Evolution API, called directly — no n8n, no third-party gateway) ──
// Settings live in whatsapp_config.json on the server (never in git): evoUrl, instance, apiKey, phone.
// Env vars override the file: EVO_URL, EVO_INSTANCE, EVO_API_KEY, WA_PHONE.
const WA_CFG_FILE = path.join(__dirname, 'whatsapp_config.json');
const EVO_DEFAULT_URL = 'https://evo-api.myvtrading.cloud';

function waReadCfg() {
  let f = {};
  try { f = JSON.parse(fs.readFileSync(WA_CFG_FILE, 'utf8')); } catch { f = {}; }
  return {
    evoUrl: String(process.env.EVO_URL || f.evoUrl || EVO_DEFAULT_URL).replace(/\/+$/, ''),
    instance: String(process.env.EVO_INSTANCE || f.instance || ''),
    apiKey: String(process.env.EVO_API_KEY || f.apiKey || ''),
    phone: String(process.env.WA_PHONE || f.phone || ''),
    fromEnv: !!process.env.EVO_API_KEY
  };
}
function waWriteCfg(cfg) {
  const keep = { evoUrl: cfg.evoUrl, instance: cfg.instance, apiKey: cfg.apiKey, phone: cfg.phone };
  fs.writeFileSync(WA_CFG_FILE, JSON.stringify(keep, null, 2), { mode: 0o600 });
}
const cleanPhone = v => String(v || '').replace(/\D/g, '').replace(/^0(7\d{9})$/, '44$1');   // UK 07… → 447…

async function waSend(cfg, to, text) {
  if (!cfg.apiKey) throw new Error('No Evolution API key saved. Open the WhatsApp page and save it.');
  if (!cfg.instance) throw new Error('No Evolution instance name saved.');
  const number = cleanPhone(to);
  if (!/^\d{8,15}$/.test(number)) throw new Error('The WhatsApp number looks wrong. Use country code + number, e.g. 447912345678.');
  let r, j = {};
  try {
    r = await fetch(`${cfg.evoUrl}/message/sendText/${encodeURIComponent(cfg.instance)}`, {
      method: 'POST',
      headers: { apikey: cfg.apiKey, 'Content-Type': 'application/json' },
      body: JSON.stringify({ number, text }),
      signal: AbortSignal.timeout(30000)
    });
    j = await r.json().catch(() => ({}));
  } catch (e) {
    throw new Error('Could not reach Evolution API at ' + cfg.evoUrl + ' (' + (e.name === 'TimeoutError' ? 'timed out' : e.message) + ').');
  }
  if (r.status === 401 || r.status === 403) throw new Error('Evolution API did not accept the API key.');
  if (r.status === 404) throw new Error('Evolution API has no instance called "' + cfg.instance + '".');
  if (!r.ok) {
    const m = j && ((j.response && JSON.stringify(j.response.message || j.response)) || j.message || j.error);
    throw new Error('Evolution API error ' + r.status + (m ? ': ' + String(m).slice(0, 200) : ''));
  }
  return j;
}

app.get('/api/whatsapp/config', (req, res) => {
  const cfg = waReadCfg();
  res.json({ phone: cfg.phone, evoUrl: cfg.evoUrl, instance: cfg.instance, hasKey: !!cfg.apiKey, keyHint: cfg.apiKey ? '••••' + cfg.apiKey.slice(-4) : '', fromEnv: cfg.fromEnv });
});

app.post('/api/whatsapp/config', (req, res) => {
  const cfg = waReadCfg();
  const b = req.body || {};
  if (b.evoUrl !== undefined) {
    const u = String(b.evoUrl).trim().replace(/\/+$/, '');
    if (u && !/^https?:\/\/[^\s]+$/.test(u)) return res.status(400).json({ ok: false, error: 'The Evolution API address must start with https:// (or http:// on the same server).' });
    cfg.evoUrl = u || EVO_DEFAULT_URL;
  }
  if (b.instance !== undefined) {
    const i = String(b.instance).trim();
    if (i && !/^[A-Za-z0-9_.-]{1,80}$/.test(i)) return res.status(400).json({ ok: false, error: 'The instance name can only use letters, numbers, - _ and .' });
    cfg.instance = i;
  }
  if (b.apiKey) cfg.apiKey = String(b.apiKey).trim();
  if (b.phone !== undefined) cfg.phone = cleanPhone(b.phone);
  waWriteCfg(cfg);
  res.json({ ok: true });
});

app.post('/api/whatsapp/test', wrap(async (req, res) => {
  const cfg = waReadCfg();
  if (!cfg.phone) throw new Error('No phone number saved. Please save config first.');
  const text = `✅ *MYV Profit Tracker*\n\nTest message — WhatsApp is connected! 🎉\n\n_Sent: ${new Date().toLocaleString('en-GB')}_`;
  await waSend(cfg, cfg.phone, text);
  res.json({ ok: true });
}));

app.post('/api/whatsapp/send-report', wrap(async (req, res) => {
  const cfg = waReadCfg();
  const to = req.body.to || cfg.phone;
  if (!to) throw new Error('No phone number. Save config first.');
  const period = req.body.period || 'daily';
  const a = await getAnalytics(period === 'daily' ? 'today' : period === 'week' ? 'week' : 'month');
  const pLabel = period === 'daily' ? 'Today' : period === 'week' ? 'This Week' : 'This Month';
  const margin = a.totRev > 0 ? ((a.totProfit / a.totRev) * 100).toFixed(1) + '%' : '0%';
  const nMargin = a.totRev > 0 ? ((a.netProfit / a.totRev) * 100).toFixed(1) + '%' : '0%';
  const fmtW = n => '£' + Math.abs(parseFloat(n) || 0).toFixed(2);
  let text = `📊 *MYV Profit Tracker — ${pLabel}*\n\n`;
  text += `💰 Revenue: *${fmtW(a.totRev)}*\n`;
  text += `✅ Profit: *${fmtW(a.totProfit)}* (${margin})\n`;
  text += `💸 Expenses: *-${fmtW(a.totExpenses)}*\n`;
  text += `🏆 Net Profit: *${fmtW(a.netProfit)}* (${nMargin})\n`;
  text += `📦 Orders: *${a.totalOrders}*\n`;
  text += `\n🔵 Wholesale: ${fmtW(a.wProfit)}\n`;
  text += `🟢 Retail: ${fmtW(a.rProfit)}\n`;
  if (a.bossMap && Object.keys(a.bossMap).length) {
    text += '\n*By Boss:*\n';
    Object.entries(a.bossMap).sort((x, y) => y[1].profit - x[1].profit).slice(0, 5).forEach(([b, bm]) => {
      text += `  • ${b}: ${fmtW(bm.profit)} (${bm.orders} orders)\n`;
    });
  }
  text += `\n_${new Date().toLocaleString('en-GB')}_`;
  await waSend(cfg, to, text);
  res.json({ ok: true });
}));

// ── Health Check ──────────────────────────────────────────────────
app.get('/api/health', (req, res) => { res.json({ ok: true, version: 'VPS-1.0', ts: new Date().toISOString() }); });

// ── Serve UI ──────────────────────────────────────────────────────
app.get('*', (req, res) => { res.sendFile(path.join(__dirname, 'public', 'index.html')); });

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => { console.log(`MYV Profit Tracker VPS running on port ${PORT}`); });
