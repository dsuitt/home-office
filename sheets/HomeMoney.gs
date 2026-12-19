/** @OnlyCurrentDoc */

/**
 * Home Money menu for the Home Money Dashboard, in Google Sheets.
 *
 * One-time setup: Extensions → Apps Script, delete what is there, paste this whole file, Save,
 * then reload the spreadsheet. A "Home Money" menu appears next to Help. The first time you
 * use it Google asks you to allow the script to edit this spreadsheet.
 *
 * The cell addresses in CONFIG match sheets/build_sheet.py (verify_sheet.py checks that they do).
 */
var CONFIG = {
  start: 'Start Here', year: 'C4', month: 'C5', style: 'C6', yearList: 'E5:E16',
  categories: 'Categories + Goals', notCounted: 'Q7:Q14',
  netWorth: 'Net Worth', nwFirstRow: 5, nwPriorCol: 2, nwMonthCols: [3, 5, 7, 9, 11, 13, 15, 17, 19, 21, 23, 25],
  loan: 'Loan Payoff', loanMonthly: 'C12', loanYearly: 'C14', loanLump: 'C16', loanPayment: 'C9', loanBalance: 'C5',
  loanSentence: 'B2', loanSaved: 'E6', loanSooner: 'G6', loanPayoff: 'I6',
  recurring: 'Recurring Charges', recurringNames: 'B7:B46',
  importTab: 'Import',
  inputColour: '#fff6d1',
  roundedTabs: ['Financial Snapshot', 'Savings + Investments', 'Debt Payoff Log', 'Dashboard Summary', 'Simple View', 'Insights', 'Recurring Charges', 'Wishlist',
    'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  exactStyle: 'Exact (with cents)'
};
var YEAR_HEADERS = ['Date', 'Merchant', 'Category', 'Account', 'Original Statement', 'Notes', 'Amount', 'Tags'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Home Money')
    .addItem('Import transactions', 'importTransactions')
    .addItem('Add a new year', 'addYear')
    .addSeparator()
    .addItem('Sort transactions, newest first', 'sortYearTabs')
    .addItem('Find recurring charges', 'findRecurring')
    .addItem('Loan payoff sliders', 'showLoanSliders')
    .addSeparator()
    .addItem('Show cents or whole dollars (apply the Start Here choice)', 'applyNumberStyle')
    .addToUi();
}

/** Changing "Show numbers as" on Start Here switches the summary tabs between cents and whole dollars. */
function onEdit(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  if (sh.getName() === CONFIG.start && e.range.getA1Notation() === CONFIG.style) applyNumberStyle();
}

// ----------------------------------------------------------------------------- pure helpers (also run by the tests)

/** Which program wrote this export, judged by its column names. */
function detectSource(headers) {
  var h = headers.map(function (x) { return String(x || '').trim().toLowerCase(); });
  var has = function () { return Array.prototype.every.call(arguments, function (k) { return h.indexOf(k) >= 0; }); };
  if (has('merchant', 'original statement', 'amount', 'category')) return 'Monarch';
  if (has('payee', 'outflow', 'inflow')) return 'YNAB';
  if (has('original date', 'institution name', 'custom name')) return 'Rocket Money';
  if (has('parent category', 'account mask')) return 'Copilot';
  if (has('postedon', 'payee', 'amount')) return 'Quicken Simplifi';
  if (has('full description', 'amount', 'account')) return 'Tiller';
  return 'Other';
}

/** A date from a cell that may hold a Date, 2026-03-01, or 3/1/2026. Null when it is not a date. */
function toDate(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : new Date(v.getFullYear(), v.getMonth(), v.getDate());
  var s = String(v || '').trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (m) return new Date(+m[3] < 100 ? 2000 + +m[3] : +m[3], +m[1] - 1, +m[2]);
  return null;
}

/** A number from a cell that may hold 12.5, "$1,234.50", "(45.00)" or "-45". Null when it is not a number. */
function toAmount(v) {
  if (typeof v === 'number') return v;
  var s = String(v == null ? '' : v).trim();
  if (!s) return null;
  var negative = /^\(.*\)$/.test(s) || /^-/.test(s) || /-$/.test(s);
  var n = parseFloat(s.replace(/[^0-9.]/g, ''));
  if (isNaN(n)) return null;
  return negative ? -n : n;
}

/**
 * Turns an export into year-tab rows: [Date, Merchant, Category, Account, Original Statement, Notes, Amount, Tags].
 * Money out comes back negative. Returns {source, rows, skipped, flipped}.
 */
function convertRows(headers, rows, flipOverride) {
  var source = detectSource(headers);
  var h = headers.map(function (x) { return String(x || '').trim().toLowerCase(); });
  var col = function () {
    for (var i = 0; i < arguments.length; i++) { var k = h.indexOf(arguments[i]); if (k >= 0) return k; }
    return -1;
  };
  var find = function (re) { for (var i = 0; i < h.length; i++) if (re.test(h[i])) return i; return -1; };
  var map = {
    'Monarch': { date: col('date'), merchant: col('merchant'), category: col('category'), account: col('account'), raw: col('original statement'), notes: col('notes'), amount: col('amount'), tags: col('tags') },
    'YNAB': { date: col('date'), merchant: col('payee'), category: col('category', 'category group/category'), account: col('account'), raw: col('payee'), notes: col('memo'), out: col('outflow'), inn: col('inflow'), tags: col('flag') },
    'Rocket Money': { date: col('date'), merchant: col('custom name'), merchantAlt: col('name'), category: col('category'), account: col('account name'), raw: col('description', 'name'), notes: col('note'), amount: col('amount'), tags: -1, flip: true },
    'Copilot': { date: col('date'), merchant: col('name'), category: col('category'), account: col('account'), raw: col('name'), notes: col('note'), amount: col('amount'), tags: col('tags'), flip: true },
    'Quicken Simplifi': { date: col('postedon'), merchant: col('payee'), category: col('category'), account: col('account'), raw: col('description', 'payee'), notes: col('notes'), amount: col('amount'), tags: col('tags') },
    'Tiller': { date: col('date'), merchant: col('description'), category: col('category'), account: col('account'), raw: col('full description'), notes: col('note', 'notes'), amount: col('amount'), tags: col('tags') },
    'Other': { date: find(/date|posted/), merchant: find(/merchant|payee|description|name|memo/), category: find(/category/), account: find(/account/), raw: find(/description|memo|statement/), notes: find(/note/), amount: find(/^amount/), out: find(/debit|withdrawal|outflow/), inn: find(/credit|deposit|inflow/), tags: find(/tag/) }
  }[source];
  var flip = flipOverride === undefined ? !!map.flip : flipOverride;
  var out = [], skipped = 0;
  var cell = function (r, i) { return i >= 0 && r[i] != null ? r[i] : ''; };
  rows.forEach(function (r) {
    var d = toDate(cell(r, map.date));
    var amount = map.amount >= 0 ? toAmount(cell(r, map.amount)) : null;
    if (amount === null && (map.out >= 0 || map.inn >= 0)) {
      var o = toAmount(cell(r, map.out)), i = toAmount(cell(r, map.inn));
      if (o !== null || i !== null) amount = Math.abs(i || 0) - Math.abs(o || 0);
    } else if (amount !== null && flip) amount = -amount;
    if (!d || amount === null) { skipped++; return; }
    var merchant = String(cell(r, map.merchant)).trim() || String(cell(r, map.merchantAlt === undefined ? -1 : map.merchantAlt)).trim();
    out.push([d, merchant, String(cell(r, map.category)).trim(), String(cell(r, map.account)).trim(),
      String(cell(r, map.raw)).trim(), String(cell(r, map.notes)).trim(), Math.round(amount * 100) / 100, String(cell(r, map.tags)).trim()]);
  });
  return { source: source, rows: out, skipped: skipped, flipped: flip };
}

/** One string per transaction, used to skip rows that are already on a year tab. */
function rowKey(r) {
  var d = toDate(r[0]);
  return (d ? d.getFullYear() + '-' + (d.getMonth() + 1) + '-' + d.getDate() : '') + '|' + String(r[1]).trim() + '|' + (Math.round((toAmount(r[6]) || 0) * 100) / 100) + '|' + String(r[3]).trim();
}

/**
 * Merchants that look like a bill or subscription: charged in at least minMonths different months, no more than about
 * twice a month, for roughly the same amount each month. Largest yearly total first. rows are year-tab rows.
 */
function recurringFrom(rows, notCounted, minMonths) {
  var by = {};
  rows.forEach(function (r) {
    var d = toDate(r[0]), amount = toAmount(r[6]), name = String(r[1] || '').trim();
    if (!d || amount === null || amount >= 0 || !name || notCounted.indexOf(String(r[2]).trim()) >= 0) return;
    var m = by[name] || (by[name] = { months: {}, total: 0, charges: 0 });
    m.months[d.getMonth()] = (m.months[d.getMonth()] || 0) - amount;
    m.total -= amount;
    m.charges++;
  });
  var steady = function (m) {
    var totals = Object.keys(m.months).map(function (k) { return m.months[k]; });
    var mean = m.total / totals.length;
    var spread = Math.sqrt(totals.reduce(function (s, t) { return s + (t - mean) * (t - mean); }, 0) / totals.length);
    return m.charges <= 2 * totals.length && spread <= 0.5 * mean;
  };
  return Object.keys(by).filter(function (n) { return Object.keys(by[n].months).length >= minMonths && steady(by[n]); })
    .sort(function (a, b) { return by[b].total - by[a].total; });
}

/** A dollar number format with or without cents. Formats that are not dollar amounts come back unchanged. */
function dollarFormat(fmt, cents) {
  if (!fmt || fmt.indexOf('$') < 0 || fmt.indexOf('▲') >= 0) return fmt;
  var whole = fmt.replace(/#,##0\.00/g, '#,##0');
  return cents ? whole.replace(/#,##0/g, '#,##0.00') : whole;
}

// ----------------------------------------------------------------------------- menu actions

function yearTabs_(ss) {
  return ss.getSheets().filter(function (s) { return /^\d{4}$/.test(s.getName()); })
    .sort(function (a, b) { return +b.getName() - +a.getName(); });
}

/** Makes the tab for a year (copying the newest year tab's layout) and lists it on Start Here. */
function makeYearTab_(ss, year) {
  var name = String(year);
  var existing = ss.getSheetByName(name);
  if (!existing) {
    var tabs = yearTabs_(ss);
    if (!tabs.length) throw new Error('There is no year tab to copy. Keep at least one tab named like 2026.');
    existing = tabs[0].copyTo(ss).setName(name);
    var last = Math.max(existing.getLastRow(), 2);
    existing.getRange(2, 1, last - 1, YEAR_HEADERS.length).clearContent();
    ss.setActiveSheet(existing);
    ss.moveActiveSheet(tabs[0].getIndex());
  }
  var list = ss.getSheetByName(CONFIG.start).getRange(CONFIG.yearList);
  var values = list.getValues().map(function (r) { return r[0]; });
  if (values.map(String).indexOf(name) < 0) {
    var years = values.filter(function (v) { return v !== ''; }).map(Number).concat([+year]).sort(function (a, b) { return b - a; });
    if (years.length > values.length) throw new Error('The year list on Start Here is full. Clear a year you no longer need, then try again.');
    list.setValues(values.map(function (_, i) { return [i < years.length ? years[i] : '']; }));
  }
  return existing;
}

function addYear() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  var start = ss.getSheetByName(CONFIG.start);
  var tabs = yearTabs_(ss);
  var next = (tabs.length ? +tabs[0].getName() : new Date().getFullYear()) + 1;
  var answer = ui.prompt('Add a new year', 'Which year? (For example ' + next + ')', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  var year = parseInt(answer.getResponseText() || next, 10);
  if (!(year > 1990 && year < 2200)) { ui.alert('That does not look like a year.'); return; }
  if (ss.getSheetByName(String(year))) { ui.alert('There is already a tab for ' + year + '.'); return; }
  makeYearTab_(ss, year);
  var current = +start.getRange(CONFIG.year).getValue();
  var roll = year === current + 1 && ui.alert('Start ' + year + ' now?',
    'Yes: the workbook switches to ' + year + '. This year\'s Net Worth balances are kept on a new tab called "Net Worth ' + current +
    '", December\'s balances become the starting point, and the months are cleared for you to fill in.\n\n' +
    'No: the ' + year + ' tab is ready, and everything else stays on ' + current + ' until you change the year on Start Here.', ui.ButtonSet.YES_NO) === ui.Button.YES;
  if (roll) {
    rollNetWorth_(ss, current);
    start.getRange(CONFIG.year).setValue(year);
    start.getRange(CONFIG.month).setValue('January');
  }
  ss.setActiveSheet(start);
  ui.alert(year + ' is ready.', roll ? 'The workbook is now on ' + year + '. Your review answers on the month tabs are still last year\'s: clear them as you reach each month.'
    : 'Paste or import ' + year + '\'s transactions when you have them.', ui.ButtonSet.OK);
}

/** Keeps the finished year's balances as their own tab, then carries December forward and clears the months. */
function rollNetWorth_(ss, finishedYear) {
  var nw = ss.getSheetByName(CONFIG.netWorth);
  var keep = nw.copyTo(ss).setName(CONFIG.netWorth + ' ' + finishedYear);
  var all = keep.getDataRange();
  all.setValues(all.getValues());                                  // freeze the kept copy as plain numbers
  var lastRow = nw.getLastRow();
  var colours = nw.getRange(1, 1, lastRow, 1).getBackgrounds();
  var december = CONFIG.nwMonthCols[11];
  for (var r = CONFIG.nwFirstRow; r <= lastRow; r++) {
    if (colours[r - 1][0].toLowerCase() !== CONFIG.inputColour) continue;      // only the rows you type in
    nw.getRange(r, CONFIG.nwPriorCol).setValue(nw.getRange(r, december).getValue());
    CONFIG.nwMonthCols.forEach(function (c) { nw.getRange(r, c).clearContent(); });
  }
}

function importTransactions() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  var sheet = ss.getSheetByName(CONFIG.importTab);
  if (!sheet || sheet.getLastRow() < 2) {
    if (!sheet) sheet = ss.insertSheet(CONFIG.importTab);
    sheet.clear();
    sheet.getRange('A1').setValue('Paste your export here, starting in this cell and including its row of column names. Then choose Home Money → Import transactions again.');
    ss.setActiveSheet(sheet);
    ui.alert('Paste your export', 'I opened a tab called Import.\n\n1. Open the file you downloaded from Monarch, YNAB, Rocket Money, Copilot, Simplifi, Tiller or your bank.\n' +
      '2. Select everything, copy, and paste into cell A1 of the Import tab.\n3. Choose Home Money → Import transactions again.', ui.ButtonSet.OK);
    return;
  }
  var values = sheet.getDataRange().getValues();
  var result = convertRows(values[0], values.slice(1));
  if (!result.rows.length) { ui.alert('I could not find a date and an amount in those columns. Row 1 needs the column names from the export.'); return; }
  var outCount = result.rows.filter(function (r) { return r[6] < 0; }).length;
  var message = 'This looks like a ' + (result.source === 'Other' ? 'bank or other' : result.source) + ' export with ' + result.rows.length + ' transactions' +
    (result.skipped ? ' (' + result.skipped + ' rows without a date or amount will be left out)' : '') + '.\n\n' +
    outCount + ' are money going out and ' + (result.rows.length - outCount) + ' are money coming in.\n\nDoes that sound right? Choose No if in and out look swapped.';
  var answer = ui.alert('Import transactions', message, ui.ButtonSet.YES_NO_CANCEL);
  if (answer === ui.Button.CANCEL || answer === ui.Button.CLOSE) return;
  if (answer === ui.Button.NO) result = convertRows(values[0], values.slice(1), !result.flipped);

  var byYear = {};
  result.rows.forEach(function (r) { (byYear[r[0].getFullYear()] = byYear[r[0].getFullYear()] || []).push(r); });
  var added = 0, already = 0, summary = [];
  Object.keys(byYear).sort().forEach(function (year) {
    var tab = makeYearTab_(ss, year);
    var lastRow = tab.getLastRow();
    var existing = lastRow > 1 ? tab.getRange(2, 1, lastRow - 1, YEAR_HEADERS.length).getValues().filter(function (r) { return r[0] !== ''; }) : [];
    var seen = {};
    existing.forEach(function (r) { seen[rowKey(r)] = (seen[rowKey(r)] || 0) + 1; });
    var fresh = byYear[year].filter(function (r) {            // a row already on the tab is not added twice
      var k = rowKey(r);
      if (seen[k] > 0) { seen[k]--; already++; return false; }
      return true;
    });
    if (fresh.length) {
      tab.getRange(existing.length + 2, 1, fresh.length, YEAR_HEADERS.length).setValues(fresh);
      sortTab_(tab);
    }
    added += fresh.length;
    summary.push(year + ': ' + fresh.length + ' added');
  });
  sheet.clear();
  ss.setActiveSheet(ss.getSheetByName(CONFIG.start));
  ui.alert('Import finished', added + ' transactions added' + (already ? ', ' + already + ' were already there and were left alone' : '') + '.\n' + summary.join('\n') +
    '\n\nLook at "Need a category" on Start Here. Anything red there is a category to add on Categories + Goals.', ui.ButtonSet.OK);
}

function sortTab_(tab) {
  var last = tab.getLastRow();
  if (last > 2) tab.getRange(2, 1, last - 1, YEAR_HEADERS.length).sort({ column: 1, ascending: false });
}

function sortYearTabs() {
  var ss = SpreadsheetApp.getActive();
  yearTabs_(ss).forEach(sortTab_);
  ss.toast('Every year tab is sorted, newest first.', 'Home Money');
}

function findRecurring() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  var year = String(ss.getSheetByName(CONFIG.start).getRange(CONFIG.year).getValue());
  var tab = ss.getSheetByName(year);
  if (!tab || tab.getLastRow() < 2) { ui.alert('There are no transactions on the ' + year + ' tab yet.'); return; }
  var rows = tab.getRange(2, 1, tab.getLastRow() - 1, YEAR_HEADERS.length).getValues();
  var months = {};
  rows.forEach(function (r) { var d = toDate(r[0]); if (d) months[d.getMonth()] = true; });
  var skip = ss.getSheetByName(CONFIG.categories).getRange(CONFIG.notCounted).getValues().map(function (r) { return String(r[0]).trim(); }).filter(String);
  var found = recurringFrom(rows, skip, Math.max(3, Math.ceil(Object.keys(months).length * 0.6)));
  var range = ss.getSheetByName(CONFIG.recurring).getRange(CONFIG.recurringNames);
  var names = range.getValues().map(function (r) { return String(r[0]).trim(); });
  var added = 0;
  found.forEach(function (n) {
    if (names.indexOf(n) >= 0) return;
    var free = names.indexOf('');
    if (free < 0) return;
    names[free] = n;
    added++;
  });
  range.setValues(names.map(function (n) { return [n]; }));
  ss.setActiveSheet(ss.getSheetByName(CONFIG.recurring));
  ui.alert(added ? added + ' merchants added to Recurring Charges.' : 'Nothing new to add. The list already has every merchant that charges you most months.');
}

function applyNumberStyle() {
  var ss = SpreadsheetApp.getActive();
  var cents = ss.getSheetByName(CONFIG.start).getRange(CONFIG.style).getValue() === CONFIG.exactStyle;
  CONFIG.roundedTabs.forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var range = sh.getDataRange();
    range.setNumberFormats(range.getNumberFormats().map(function (row) { return row.map(function (f) { return dollarFormat(f, cents); }); }));
  });
}

// ----------------------------------------------------------------------------- loan sliders

function loanState_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.loan);
  SpreadsheetApp.flush();
  var show = function (a1) { return sh.getRange(a1).getDisplayValue(); };
  var num = function (a1) { return Number(sh.getRange(a1).getValue()) || 0; };
  return { monthly: num(CONFIG.loanMonthly), yearly: num(CONFIG.loanYearly), lump: num(CONFIG.loanLump), payment: num(CONFIG.loanPayment), balance: num(CONFIG.loanBalance),
    saved: show(CONFIG.loanSaved), sooner: show(CONFIG.loanSooner), payoff: show(CONFIG.loanPayoff), sentence: show(CONFIG.loanSentence) };
}

function setLoanExtras(monthly, yearly, lump) {
  var sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.loan);
  sh.getRange(CONFIG.loanMonthly).setValue(Number(monthly) || 0);
  sh.getRange(CONFIG.loanYearly).setValue(Number(yearly) || 0);
  sh.getRange(CONFIG.loanLump).setValue(Number(lump) || 0);
  return loanState_();
}

function showLoanSliders() {
  var ss = SpreadsheetApp.getActive();
  ss.setActiveSheet(ss.getSheetByName(CONFIG.loan));
  var s = loanState_();
  var top = function (v, floor, step) { return Math.max(floor, Math.ceil(v / step) * step); };
  var html = '<style>body{font-family:Lexend,Arial,sans-serif;color:#1e2a2e;padding:14px;font-size:13px}h3{color:#1f4b4f;margin:18px 0 2px}' +
    'input[type=range]{width:100%;accent-color:#3f8a86}.v{font-size:20px;font-weight:700;color:#1f4b4f}.box{background:#e1edeb;border-radius:8px;padding:10px;margin-top:16px}' +
    '.k{color:#5b6b6e;font-size:11px;margin-top:8px}.big{font-size:17px;font-weight:700}</style>' +
    '<p>Drag a slider. The Loan Payoff tab updates when you let go.</p>' +
    slider_('monthly', 'Extra every month', s.monthly, top(s.payment, 500, 100), 25) +
    slider_('yearly', 'Extra once a year', s.yearly, top(s.payment * 6, 5000, 500), 100) +
    slider_('lump', 'One lump sum', s.lump, top(s.balance / 4, 10000, 1000), 500) +
    '<div class="box"><div class="k">Interest saved</div><div class="big" id="saved"></div><div class="k">Finished sooner by</div><div class="big" id="sooner"></div>' +
    '<div class="k">New payoff date</div><div class="big" id="payoff"></div></div><p id="sentence" class="k"></p>' +
    '<script>var ids=["monthly","yearly","lump"];function money(v){return "$"+Number(v).toLocaleString()}' +
    'function show(s){["saved","sooner","payoff","sentence"].forEach(function(k){document.getElementById(k).textContent=s[k]||"–"})}' +
    'function send(){google.script.run.withSuccessHandler(show).setLoanExtras.apply(null,ids.map(function(i){return document.getElementById(i).value}))}' +
    'ids.forEach(function(i){var el=document.getElementById(i);el.addEventListener("input",function(){document.getElementById(i+"v").textContent=money(el.value)});' +
    'el.addEventListener("change",send)});show(' + JSON.stringify(s) + ');</script>';
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutput(html).setTitle('Loan payoff sliders'));
}

function slider_(id, label, value, max, step) {
  max = Math.max(max, value);
  return '<h3>' + label + '</h3><div class="v" id="' + id + 'v">$' + Number(value).toLocaleString() + '</div>' +
    '<input type="range" id="' + id + '" min="0" max="' + max + '" step="' + step + '" value="' + value + '">';
}

if (typeof module !== 'undefined') {
  module.exports = { CONFIG: CONFIG, detectSource: detectSource, toDate: toDate, toAmount: toAmount, convertRows: convertRows, rowKey: rowKey, recurringFrom: recurringFrom, dollarFormat: dollarFormat };
}
