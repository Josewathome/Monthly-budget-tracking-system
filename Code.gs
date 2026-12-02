/**
 * Budget Control — Google Apps Script backend.
 * Paste into Extensions > Apps Script of the Budget spreadsheet.
 * All data lives in three tabs: Settings, Categories, Transactions.
 */

const TAB = { settings: 'Settings', categories: 'Categories', transactions: 'Transactions', budgets: 'Budgets', monthSettings: 'MonthSettings', status: 'CategoryStatus', summary: 'Summary' };
const HEAD = {
  Settings: ['Key', 'Value'],
  Categories: ['Name', 'Group', 'Budget', 'Active'],
  Transactions: ['ID', 'Date', 'Type', 'Amount', 'Category', 'Covers', 'Note', 'CreatedAt'],
  // Budget changes. Scope 'From' = applies from Month onward (until a later From row).
  // Scope 'Only' = overrides that single Month (e.g. 0 = budget removed for that month only).
  Budgets: ['Month', 'Category', 'Amount', 'Scope'],
  // Money settings that apply from Month onward (until a later row for the same Key)
  MonthSettings: ['Month', 'Key', 'Value'],
  // Switching a budget on/off. Status 'Yes' (on), 'No' (off) or 'Deleted' applies from Month onward
  // until a later row for the same category. No row at all = on. Earlier months are never touched.
  CategoryStatus: ['Month', 'Category', 'Status'],
  // Read-only month-by-month result, rewritten by the page every time. Owed amounts are negative. Do not edit.
  Summary: ['Month', 'Status', 'Income', 'Spent', 'Saved (net)', 'Money not in any budget (month end)', 'Shortfall brought in', 'Paid by hand', 'Paid at month end', 'Shortfall carried to next month']
};
const STATUSES = ['Yes', 'No', 'Deleted'];
/** Rent and Income categories can be switched off and on, but never deleted. */
function isProtected_(name, group) { return group === 'Income' || String(name || '').trim().toLowerCase() === 'rent'; }
function nextMonth_(ym) { const y = +ym.slice(0, 4), m = +ym.slice(5, 7); return m === 12 ? (y + 1) + '-01' : y + '-' + ('0' + (m + 1)).slice(-2); }
const MONTH_KEYS = ['ExpectedIncome', 'Model', 'CustomNeeds', 'CustomWants', 'CustomSavings', 'Rollover', 'AutoCover'];
const MODELS = ['50/30/20', '60/20/20', '70/20/10', '40/30/30', 'Custom'];
const TYPES = ['Expense', 'Income', 'Save', 'Withdraw', 'Move'];
const POOL = 'Extra cash'; // reserved name for the money-not-in-any-budget pool
const SHORTFALL = 'Shortfall'; // reserved name for the automatic shortfall line
function isReserved_(name) { const n = String(name || '').trim().toLowerCase(); return n === POOL.toLowerCase() || n === SHORTFALL.toLowerCase(); }
const GROUPS = ['Core', 'Flexible', 'Savings', 'Income'];

const DEFAULT_SETTINGS = {
  Currency: 'KSh',
  Model: '50/30/20',
  CustomNeeds: 50, CustomWants: 30, CustomSavings: 20,
  ExpectedIncome: 0,
  WarnAt: 80,
  Rollover: 'Yes',
  AutoCover: 'Yes',      // overspending is covered from extra cash when there is some
  Theme: 'Light',
  StartMonth: '',        // carry-over starts from this month (set by setup)
  Notify: 'Yes',
  NotifyEmail: '',       // set by setup to the account that runs it
  NtfyTopic: '',         // optional: ntfy.sh topic for push notifications
  AppUrl: 'https://script.google.com/macros/s/AKfycbysMXArcT95sCd5qRAW8JBYTPiUFMMBnBZwpmFXLjxdt_kaoXc--amQ_nRN0UcMesmeKg/exec', // link put in every alert; refreshed automatically whenever the web app is opened
  DailyReminder: 'No',
  ReminderHour: 20,
  MonthlySummary: 'Yes'
};
const TRIGGER_KEYS = ['Notify', 'DailyReminder', 'ReminderHour', 'MonthlySummary'];

/** Spreadsheet's own time zone (File > Settings), so dates match where you live. */
function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone() || Session.getScriptTimeZone(); }

/** Tolerant number parse: handles 1,500 / "KSh 300" / blanks typed straight into the sheet. */
function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  const n = Number(String(v == null ? '' : v).replace(/[^0-9.\-]/g, ''));
  return isFinite(n) ? n : 0;
}

const DEFAULT_CATEGORIES = [
  ['Rent', 'Core'], ['Utilities', 'Core'], ['Groceries', 'Core'], ['Transport', 'Core'],
  ['Insurance', 'Core'], ['Loan Repayment', 'Core'],
  ['Eating Out', 'Flexible'], ['Entertainment', 'Flexible'], ['Shopping', 'Flexible'],
  ['Subscriptions', 'Flexible'], ['Personal Care', 'Flexible'], ['Other', 'Flexible'],
  ['Emergency Fund', 'Savings'], ['Investments', 'Savings'],
  ['Salary', 'Income'], ['Side Income', 'Income']
];

function doGet() {
  rememberUrl_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Budget Control')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Saves the live /exec link whenever the page is opened, so emails always carry the current one. */
function rememberUrl_() {
  try {
    const u = ScriptApp.getService().getUrl() || '';
    if (/\/exec$/.test(u) && u !== String(settings_().AppUrl || '')) {
      const sh = sheet_(TAB.settings), r = rows_(TAB.settings);
      const i = r.findIndex(x => x[0] === 'AppUrl');
      if (i >= 0) sh.getRange(i + 2, 2).setValue(u); else sh.appendRow(['AppUrl', u]);
    }
  } catch (e) { /* never block the page */ }
}

/** Link for emails: the saved one, else the live one. */
function appUrl_() {
  let u = String(settings_().AppUrl || '').trim();
  if (!u) { try { u = ScriptApp.getService().getUrl() || ''; } catch (e) {} }
  return u;
}

/** Run once from the editor (or automatically on first load). Safe to re-run. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const statusIsNew = !ss.getSheetByName(TAB.status);
  Object.keys(HEAD).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    // (re)write headers every time so older installs pick up new columns
    sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const tx = ss.getSheetByName(TAB.transactions);
  tx.getRange('B:B').setNumberFormat('@'); // keep dates as plain yyyy-mm-dd text
  ss.getSheetByName(TAB.budgets).getRange('A:A').setNumberFormat('@'); // yyyy-mm text
  ss.getSheetByName(TAB.monthSettings).getRange('A:C').setNumberFormat('@');
  ss.getSheetByName(TAB.status).getRange('A:C').setNumberFormat('@');
  ss.getSheetByName(TAB.summary).getRange('A:A').setNumberFormat('@');

  // add any missing settings (older installs get new keys without losing their values)
  const st = ss.getSheetByName(TAB.settings);
  st.getRange('B:B').setNumberFormat('@'); // before writing, so "2026-11" isn't turned into a date
  const have = {};
  if (st.getLastRow() > 1) st.getRange(2, 1, st.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0] !== '') have[r[0]] = r[1]; });
  const add = [];
  Object.keys(DEFAULT_SETTINGS).forEach(k => {
    if (k in have && !(k === 'StartMonth' && !have[k]) && !(k === 'NotifyEmail' && !have[k])) return;
    let v = DEFAULT_SETTINGS[k];
    if (k === 'StartMonth') {
      const txs = tx.getLastRow() > 1 ? tx.getRange(2, 2, tx.getLastRow() - 1, 1).getValues().map(r => toDateText_(r[0]).slice(0, 7)).filter(m => /^\d{4}-\d{2}$/.test(m)).sort() : [];
      v = txs[0] || Utilities.formatDate(new Date(), tz_(), 'yyyy-MM');
    }
    if (k === 'NotifyEmail') { try { v = Session.getEffectiveUser().getEmail() || ''; } catch (e) { v = ''; } }
    if (k in have) { // blank existing row: fill in place
      const rows = st.getRange(2, 1, st.getLastRow() - 1, 1).getValues();
      const i = rows.findIndex(r => r[0] === k);
      st.getRange(i + 2, 2).setValue(v);
    } else add.push([k, v]);
  });
  if (add.length) st.getRange(st.getLastRow() + 1, 1, add.length, 2).setValues(add);
  const cat = ss.getSheetByName(TAB.categories);
  if (cat.getLastRow() < 2) {
    cat.getRange(2, 1, DEFAULT_CATEGORIES.length, 4)
      .setValues(DEFAULT_CATEGORIES.map(c => [c[0], c[1], 0, true]));
  }
  if (statusIsNew) migrateActive_();
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
}

/**
 * One-time move from the old global Active checkbox to per-month status.
 * Each category that was switched off becomes 'No' from the month after its last transaction,
 * so past months keep their budgets exactly as they were.
 */
function migrateActive_() {
  const cats = rows_(TAB.categories).filter(r => r[0] !== '');
  const txs = rows_(TAB.transactions).filter(r => r[0] !== '');
  const months = txs.map(t => toDateText_(t[1]).slice(0, 7)).filter(m => /^\d{4}-\d{2}$/.test(m)).sort();
  const first = months[0] || Utilities.formatDate(new Date(), tz_(), 'yyyy-MM');
  const out = [];
  cats.forEach(r => {
    if (!(r[3] === false || r[3] === 'FALSE')) return;
    const name = String(r[0]);
    let last = '';
    txs.forEach(t => {
      if (String(t[4]) === name || String(t[5]) === name) { const m = toDateText_(t[1]).slice(0, 7); if (m > last) last = m; }
    });
    out.push([last ? nextMonth_(last) : first, name, 'No']);
  });
  if (out.length) writeStatus_(statusRows_().concat(out));
}

function statusRows_() {
  return rows_(TAB.status).filter(r => r[0] !== '' && r[1] !== '')
    .map(r => [toMonthText_(r[0]), String(r[1]), STATUSES.indexOf(String(r[2])) >= 0 ? String(r[2]) : 'Yes']);
}
function writeStatus_(data) {
  const sh = sheet_(TAB.status);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
  sh.getRange('A:C').setNumberFormat('@');
  if (data.length) sh.getRange(2, 1, data.length, 3).setValues(data);
}
/** items: [{category, status}] — one row per month+category; applies from `month` onward. */
function upsertStatus_(month, items) {
  if (!/^\d{4}-\d{2}$/.test(month || '')) throw new Error('Month must be yyyy-mm');
  const data = statusRows_();
  (items || []).forEach(it => {
    const cat = String(it.category || '').trim();
    if (!cat) throw new Error('Status needs a category');
    if (STATUSES.indexOf(it.status) < 0) throw new Error('Bad status: ' + it.status);
    const i = data.findIndex(r => r[0] === month && r[1] === cat);
    if (i >= 0) data[i][2] = it.status; else data.push([month, cat, it.status]);
  });
  writeStatus_(data);
}

/**
 * Month-by-month result for the spreadsheet (read-only tab). The page works it out and sends it here.
 * The shortfall is never stored as a transaction, so it shows once, in the month it is owed.
 */
function writeSummary(rows) {
  return withLock_(() => {
    const head = HEAD.Summary, sh = sheet_(TAB.summary);
    const data = (rows || []).map(r => head.map((_, i) => i < 2 ? String(r[i] == null ? '' : r[i]) : (r[i] === '' || r[i] == null ? '' : num_(r[i]))));
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, head.length).clearContent();
    sh.getRange('A:A').setNumberFormat('@');
    if (data.length) sh.getRange(2, 1, data.length, head.length).setValues(data);
    return true;
  });
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) { setup(); return SpreadsheetApp.getActive().getSheetByName(name); }
  return sh;
}

function rows_(name) {
  const sh = sheet_(name);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD[name].length).getValues();
}

function toMonthText_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM');
  return String(v || '').slice(0, 7);
}

function toDateText_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return String(v || '').slice(0, 10);
}

/** Everything the web page needs, as plain JSON-safe values. */
function getData() {
  const ss = SpreadsheetApp.getActive();
  if (Object.keys(HEAD).some(n => !ss.getSheetByName(n))) setup();
  const settings = Object.assign({}, DEFAULT_SETTINGS);
  rows_(TAB.settings).forEach(r => { if (r[0] !== '') settings[r[0]] = settingValue_(r[0], r[1]); });

  const categories = rows_(TAB.categories)
    .filter(r => r[0] !== '')
    .map(r => ({ name: String(r[0]), group: GROUPS.indexOf(r[1]) >= 0 ? r[1] : 'Flexible',
                 budget: num_(r[2]), active: r[3] !== false && r[3] !== 'FALSE' }));

  const transactions = rows_(TAB.transactions)
    .filter(r => r[0] !== '')
    .map(r => ({ id: String(r[0]), date: toDateText_(r[1]), type: String(r[2]),
                 amount: num_(r[3]), category: String(r[4]), covers: String(r[5] || ''),
                 note: String(r[6] || '') }));

  const budgets = rows_(TAB.budgets)
    .filter(r => r[0] !== '' && r[1] !== '')
    .map(r => ({ month: toMonthText_(r[0]), category: String(r[1]), amount: num_(r[2]),
                 scope: r[3] === 'Only' ? 'Only' : 'From' }));

  const monthSettings = rows_(TAB.monthSettings)
    .filter(r => r[0] !== '' && r[1] !== '')
    .map(r => ({ month: toMonthText_(r[0]), key: String(r[1]), value: String(r[2]) }));

  const categoryStatus = statusRows_().map(r => ({ month: r[0], category: r[1], status: r[2] }));

  return { settings, categories, transactions, budgets, monthSettings, categoryStatus };
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Validate a transaction from the page and return its sheet columns B..G. */
function prepTx_(t) {
  if (t.newCategory) {
    const name = String(t.newCategory.name || '').trim();
    const group = t.newCategory.group;
    if (!name) throw new Error('Type a name for the new category');
    if (isReserved_(name)) throw new Error('"' + name + '" is reserved — pick another name');
    if (['Core', 'Flexible'].indexOf(group) < 0) throw new Error('New category must be Core or Flexible');
    const existing = rows_(TAB.categories).find(r => String(r[0]).toLowerCase() === name.toLowerCase());
    if (existing) t.category = String(existing[0]);
    else { sheet_(TAB.categories).appendRow([name, group, 0, true]); t.category = name; }
  }
  if (TYPES.indexOf(t.type) < 0) throw new Error('Unknown type: ' + t.type);
  const amount = Math.round(Number(t.amount) * 100) / 100;
  if (!(amount > 0)) throw new Error('Amount must be greater than 0');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(t.date || '')) throw new Error('Date must be yyyy-mm-dd');
  const d = new Date(t.date + 'T12:00:00');
  if (isNaN(d.getTime()) || +t.date.slice(0, 4) < 2000 || d.getTime() - Date.now() > 400 * 864e5)
    throw new Error('That date looks wrong: ' + t.date);
  if (!t.category) throw new Error('Pick a category');
  if (t.type === 'Move') {
    if (!t.covers) throw new Error('Pick where the money goes');
    if (t.covers === t.category) throw new Error('Pick two different places to move money between');
  }
  return [t.date, t.type, amount, t.category, (t.type === 'Withdraw' || t.type === 'Move') ? (t.covers || '') : '', String(t.note || '').slice(0, 200)];
}

/** Savings pots may never go below zero. rows: full transaction rows (A..H) as they would be after the change. */
function checkPots_(rows) {
  const bal = {};
  rows.forEach(r => {
    if (r[2] === 'Save') bal[r[4]] = (bal[r[4]] || 0) + num_(r[3]);
    if (r[2] === 'Withdraw') bal[r[4]] = (bal[r[4]] || 0) - num_(r[3]);
  });
  Object.keys(bal).forEach(k => {
    const v = Math.round(bal[k] * 100) / 100;
    if (v < 0) throw new Error('Not enough in ' + k + ': this would leave it at ' + v.toLocaleString());
  });
}

/** Several transactions at once (e.g. move every leftover to extra cash). */
function addTransactions(list) {
  return withLock_(() => {
    const rows = (list || []).map(t => [Utilities.getUuid()].concat(prepTx_(t), [new Date()]));
    if (!rows.length) return getData();
    checkPots_(rows_(TAB.transactions).concat(rows));
    const sh = sheet_(TAB.transactions);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    return getData();
  });
}

function addTransaction(t) {
  return withLock_(() => {
    const p = prepTx_(t);
    const row = [Utilities.getUuid()].concat(p, [new Date()]);
    checkPots_(rows_(TAB.transactions).concat([row]));
    sheet_(TAB.transactions).appendRow(row);
    const out = getData(); out.lastId = row[0];
    return out;
  });
}

/** Fix a logged transaction (amount, category, date, type, note). Keeps its ID and created time. */
function updateTransaction(id, t) {
  return withLock_(() => {
    const rows = rows_(TAB.transactions);
    const i = rows.findIndex(r => String(r[0]) === String(id));
    if (i < 0) throw new Error('That transaction no longer exists — it may have been deleted');
    const p = prepTx_(t);
    const next = rows.slice(); next[i] = [rows[i][0]].concat(p, [rows[i][7]]);
    checkPots_(next);
    sheet_(TAB.transactions).getRange(i + 2, 2, 1, 6).setValues([p]);
    return getData();
  });
}

function deleteTransaction(id) {
  return withLock_(() => {
    const rows = rows_(TAB.transactions);
    const i = rows.findIndex(r => String(r[0]) === String(id));
    if (i >= 0) {
      checkPots_(rows.filter((_, j) => j !== i));
      sheet_(TAB.transactions).deleteRow(i + 2);
    }
    return getData();
  });
}

/**
 * Set budgets for categories. scope 'From' (default): from `month` onward.
 * scope 'Only': just that one month (amount 0 = budget removed for that month).
 */
function setBudgets(month, items, scope) {
  return withLock_(() => { upsertBudgets_(month, items, scope); return getData(); });
}

/** Undo a single-month override (e.g. restore a budget removed for one month). */
function clearBudgetOverride(month, category) {
  return withLock_(() => {
    writeBudgets_(budgetRows_().filter(r => !(r[0] === month && r[1] === category && r[3] === 'Only')));
    return getData();
  });
}

/** Dashboard edit: rename (applies to every month) and/or change budget (from `month` onward). */
function editCategory(month, oldName, newName, amount) {
  return withLock_(() => {
    newName = String(newName || '').trim();
    if (!newName) throw new Error('Name cannot be empty');
    if (isReserved_(newName)) throw new Error('"' + newName + '" is reserved — pick another name');
    const cats = rows_(TAB.categories);
    const i = cats.findIndex(r => String(r[0]) === oldName);
    if (i < 0) throw new Error('Category not found: ' + oldName);
    if (newName !== oldName) {
      if (cats.some((r, j) => j !== i && String(r[0]).toLowerCase() === newName.toLowerCase()))
        throw new Error('A category called "' + newName + '" already exists');
      sheet_(TAB.categories).getRange(i + 2, 1).setValues([[newName]]);
      const renames = {}; renames[oldName] = newName;
      applyRenames_(renames);
    }
    if (amount !== null && amount !== undefined && amount !== '') upsertBudgets_(month, [{ category: newName, amount: amount }], 'From');
    return getData();
  });
}

function budgetRows_() {
  return rows_(TAB.budgets).filter(r => r[0] !== '' && r[1] !== '')
    .map(r => [toMonthText_(r[0]), String(r[1]), num_(r[2]), r[3] === 'Only' ? 'Only' : 'From']);
}

function writeBudgets_(data) {
  const sh = sheet_(TAB.budgets);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
  sh.getRange('A:A').setNumberFormat('@');
  if (data.length) sh.getRange(2, 1, data.length, 4).setValues(data);
}

function upsertBudgets_(month, items, scope) {
  scope = scope === 'Only' ? 'Only' : 'From';
  if (!/^\d{4}-\d{2}$/.test(month || '')) throw new Error('Month must be yyyy-mm');
  let data = budgetRows_();
  (items || []).forEach(it => {
    const cat = String(it.category || '').trim();
    const amount = Math.round(Number(it.amount) * 100) / 100;
    if (!cat) throw new Error('Budget needs a category');
    if (!(amount >= 0)) throw new Error('Budget must be 0 or more');
    // a normal budget change for this month replaces any one-month override
    if (scope === 'From') data = data.filter(r => !(r[0] === month && r[1] === cat && r[3] === 'Only'));
    const i = data.findIndex(r => r[0] === month && r[1] === cat && r[3] === scope);
    if (i >= 0) data[i][2] = amount; else data.push([month, cat, amount, scope]);
  });
  writeBudgets_(data);
}

/** renames: {oldName: newName} — applied to every transaction and every budget row (all months). */
function applyRenames_(renames) {
  if (!Object.keys(renames).length) return;
  const data = rows_(TAB.transactions);
  if (data.length) {
    sheet_(TAB.transactions).getRange(2, 5, data.length, 2)
      .setValues(data.map(r => [renames[r[4]] || r[4], renames[r[5]] || r[5]]));
  }
  const b = rows_(TAB.budgets);
  if (b.length) sheet_(TAB.budgets).getRange(2, 2, b.length, 1).setValues(b.map(r => [renames[r[1]] || r[1]]));
  const st = rows_(TAB.status);
  if (st.length) sheet_(TAB.status).getRange(2, 2, st.length, 1).setValues(st.map(r => [renames[r[1]] || r[1]]));
}

/**
 * list: [{name, oldName, group, budget, active}] — renames are applied to past transactions and budgets.
 * month + changes (optional): budget changes [{category, amount}] effective from that month.
 */
function saveCategories(list, month, changes, statuses) {
  return withLock_(() => {
    const seen = {};
    const clean = list.map(c => {
      const name = String(c.name || '').trim();
      if (!name) throw new Error('Category name cannot be empty');
      if (seen[name.toLowerCase()]) throw new Error('Duplicate category: ' + name);
      if (isReserved_(name)) throw new Error('"' + name + '" is reserved — pick another name');
      seen[name.toLowerCase()] = true;
      if (GROUPS.indexOf(c.group) < 0) throw new Error('Bad group for ' + name);
      if (c.oldName && String(c.oldName).trim().toLowerCase() === 'rent' && name.toLowerCase() !== 'rent') throw new Error('Rent cannot be renamed');
      return { name, oldName: c.oldName, row: [name, c.group, Number(c.budget) || 0, !!c.active] };
    });

    const renames = {};
    clean.forEach(c => { if (c.oldName && c.oldName !== c.name) renames[c.oldName] = c.name; });
    applyRenames_(renames);

    const sh = sheet_(TAB.categories);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
    if (clean.length) sh.getRange(2, 1, clean.length, 4).setValues(clean.map(c => c.row));
    if (month && changes && changes.length) upsertBudgets_(month, changes, 'From');
    if (month && statuses && statuses.length) upsertStatus_(month, statuses);
    return getData();
  });
}

/**
 * Delete a budget category. Rent and Income are protected.
 * Never used in a transaction: removed completely. Used: hidden from `month` onward (status 'Deleted'),
 * so earlier months and History stay exactly as they were.
 */
function deleteCategory(month, name) {
  return withLock_(() => {
    if (!/^\d{4}-\d{2}$/.test(month || '')) throw new Error('Month must be yyyy-mm');
    name = String(name || '');
    const cats = rows_(TAB.categories);
    const i = cats.findIndex(r => String(r[0]) === name);
    if (i < 0) throw new Error('Category not found: ' + name);
    const group = GROUPS.indexOf(cats[i][1]) >= 0 ? cats[i][1] : 'Flexible';
    if (isProtected_(name, group)) throw new Error(name + ' can be switched off, but not deleted');
    const txs = rows_(TAB.transactions).filter(r => r[0] !== '');
    const used = txs.some(r => String(r[4]) === name || String(r[5]) === name);
    if (group === 'Savings') {
      let bal = 0;
      txs.forEach(r => { if (String(r[4]) === name) bal += (r[2] === 'Save' ? num_(r[3]) : r[2] === 'Withdraw' ? -num_(r[3]) : 0); });
      if (Math.round(bal * 100) > 0) throw new Error('There is still ' + bal.toLocaleString() + ' in ' + name + '. Withdraw it first.');
    }
    if (used) {
      upsertStatus_(month, [{ category: name, status: 'Deleted' }]);
    } else {
      sheet_(TAB.categories).deleteRow(i + 2);
      writeBudgets_(budgetRows_().filter(r => r[1] !== name));
      writeStatus_(statusRows_().filter(r => r[1] !== name));
    }
    return getData();
  });
}

function saveSettings(obj) {
  return withLock_(() => {
    if (obj.NotifyEmail && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(obj.NotifyEmail))) throw new Error('That email address looks wrong');
    if (obj.NtfyTopic && !/^[A-Za-z0-9_-]{6,64}$/.test(String(obj.NtfyTopic))) throw new Error('ntfy topic: 6-64 letters, numbers, - or _');
    if (obj.StartMonth && !/^\d{4}-\d{2}$/.test(String(obj.StartMonth))) throw new Error('Start month must be yyyy-mm');
    const merged = Object.assign({}, getData().settings, obj);
    const keys = Object.keys(merged);
    const sh = sheet_(TAB.settings);
    sh.getRange('B:B').setNumberFormat('@');
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
    sh.getRange(2, 1, keys.length, 2).setValues(keys.map(k => [k, String(merged[k])]));
    if (TRIGGER_KEYS.some(k => k in obj)) syncTriggers_(merged);
    return getData();
  });
}

/** Money settings (income plan, rule, carry-over, auto-cover) from `month` onward. Earlier months keep theirs. */
function saveMonthSettings(month, obj) {
  return withLock_(() => {
    if (!/^\d{4}-\d{2}$/.test(month || '')) throw new Error('Month must be yyyy-mm');
    const clean = {};
    Object.keys(obj || {}).forEach(k => {
      if (MONTH_KEYS.indexOf(k) < 0) throw new Error('Not a monthly setting: ' + k);
      let v = obj[k];
      if (k === 'ExpectedIncome') { v = num_(v); if (v < 0) throw new Error('Expected income must be 0 or more'); }
      if (k === 'Model' && MODELS.indexOf(v) < 0) throw new Error('Unknown budget rule: ' + v);
      if (/^Custom/.test(k)) { v = Math.round(num_(v)); if (v < 0 || v > 100) throw new Error('Percentages must be 0-100'); }
      if ((k === 'Rollover' || k === 'AutoCover') && v !== 'Yes' && v !== 'No') throw new Error(k + ' must be Yes or No');
      clean[k] = String(v);
    });
    if (clean.Model === 'Custom' && Math.round(num_(clean.CustomNeeds) + num_(clean.CustomWants) + num_(clean.CustomSavings)) !== 100)
      throw new Error('Custom percentages must add up to 100');
    const sh = sheet_(TAB.monthSettings);
    const data = rows_(TAB.monthSettings).filter(r => r[0] !== '').map(r => [toMonthText_(r[0]), String(r[1]), String(r[2])]);
    Object.keys(clean).forEach(k => {
      const i = data.findIndex(r => r[0] === month && r[1] === k);
      if (i >= 0) data[i][2] = clean[k]; else data.push([month, k, clean[k]]);
    });
    sh.getRange('A:C').setNumberFormat('@');
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
    if (data.length) sh.getRange(2, 1, data.length, 3).setValues(data);
    return getData();
  });
}

// ------------------------------------------------------------------ notifications

function settings_() {
  const s = Object.assign({}, DEFAULT_SETTINGS);
  rows_(TAB.settings).forEach(r => { if (r[0] !== '') s[r[0]] = settingValue_(r[0], r[1]); });
  return s;
}

/** Sheets may have auto-converted a setting (e.g. "2026-11" -> Date); turn it back into plain text. */
function settingValue_(key, v) {
  if (v instanceof Date) return key === 'StartMonth' ? toMonthText_(v) : toDateText_(v);
  return v;
}

/** Send an alert by email and/or ntfy push. Called by the page and by the scheduled jobs. */
function notify(subject, body) {
  const s = settings_();
  if (s.Notify === 'No') return 'Alerts are switched off';
  subject = String(subject || 'Budget').slice(0, 120);
  body = String(body || '').slice(0, 3000);
  const url = appUrl_();
  const sent = [];
  if (s.NotifyEmail) {
    MailApp.sendEmail(String(s.NotifyEmail), subject, body + (url ? '\n\nOpen your budget: ' + url : ''));
    sent.push('email to ' + s.NotifyEmail);
  }
  if (s.NtfyTopic) {
    const headers = { Title: subject.replace(/[^\x20-\x7E]/g, ''), Tags: 'moneybag', Priority: 'high' };
    if (url) headers.Click = url;
    const res = UrlFetchApp.fetch('https://ntfy.sh/' + encodeURIComponent(String(s.NtfyTopic)),
      { method: 'post', payload: body, headers: headers, muteHttpExceptions: true });
    sent.push(res.getResponseCode() < 300 ? 'phone push' : 'phone push FAILED (' + res.getResponseCode() + ')');
  }
  return sent.length ? 'Sent: ' + sent.join(' + ') : 'No email or ntfy topic set';
}

function syncTriggers_(s) {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['dailyReminder', 'monthlySummary'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  if (s.Notify === 'No') return;
  if (s.DailyReminder === 'Yes') {
    const h = Math.min(23, Math.max(0, Math.round(num_(s.ReminderHour)) || 20));
    ScriptApp.newTrigger('dailyReminder').timeBased().everyDays(1).atHour(h).inTimezone(tz_()).create();
  }
  if (s.MonthlySummary === 'Yes') {
    ScriptApp.newTrigger('monthlySummary').timeBased().onMonthDay(1).atHour(8).inTimezone(tz_()).create();
  }
}

/** Scheduled: evening nudge if nothing was logged today. */
function dailyReminder() {
  const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  const any = rows_(TAB.transactions).some(r => toDateText_(r[1]) === today);
  if (!any) notify('Budget: nothing logged today', "You haven't recorded any transactions today. If you spent or received money, add it now so your budget stays accurate.");
}

/** Scheduled (1st of the month): summary of last month. */
function monthlySummary() {
  const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1);
  const ym = Utilities.formatDate(d, tz_(), 'yyyy-MM');
  const s = settings_();
  const cur = s.Currency ? s.Currency + ' ' : '';
  const fmt = n => cur + Math.round(n).toLocaleString();
  let income = 0, spent = 0, saved = 0, out = 0; const byCat = {};
  rows_(TAB.transactions).forEach(r => {
    if (toDateText_(r[1]).slice(0, 7) !== ym) return;
    const a = num_(r[3]);
    if (r[2] === 'Income') income += a;
    if (r[2] === 'Expense') { spent += a; byCat[r[4]] = (byCat[r[4]] || 0) + a; }
    if (r[2] === 'Save') saved += a;
    if (r[2] === 'Withdraw') out += a;
  });
  const top = Object.keys(byCat).sort((a, b) => byCat[b] - byCat[a]).slice(0, 5).map(k => '  - ' + k + ': ' + fmt(byCat[k])).join('\n');
  const rate = income > 0 ? Math.round((saved - out) / income * 100) + '%' : '-';
  notify('Budget summary for ' + ym,
    'Income: ' + fmt(income) + '\nSpent: ' + fmt(spent) + '\nNet saved: ' + fmt(saved - out) + ' (savings rate ' + rate + ')' +
    (top ? '\n\nBiggest spending:\n' + top : '') + '\n\nOpen the dashboard for budget vs actual and carry-over.');
}