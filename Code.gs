/**
 * 50/30/20 budget tracker — Google Apps Script
 *
 * Standalone Apps Script project tied to the sheet via SHEET_ID.
 * 1. Run `setup` once (it builds this month's tab).
 * 2. Deploy → New deployment → Web app → Execute as: Me, Access: Anyone.
 * 3. Put the web app URL (and SECRET below) at the top of the <script> in index.html.
 *
 * The leftmost tab is always the "current month". Use the
 * "Budget → Start new month" menu to add a fresh tab for the next month.
 */

// Optional password so strangers who find your URL can't add rows.
// Put the same value in SECRET in index.html. Leave '' to disable.
const SECRET = '';

// The Google Sheet this script writes to
const SHEET_ID = '1wQ2eySwSZ--77U7EsHsgfLE-uo4hLtI-b7P81pQ4IwU';
function book_() { return SpreadsheetApp.openById(SHEET_ID); }

// Budget split (must add up to 1)
const SPLIT = { needs: 0.5, wants: 0.2, savings: 0.3 };

const FIRST_ROW = 5;    // first entry row
const LAST_ROW = 37;    // last entry row
const INVEST_FIRST_ROW = 12;

// Which columns each entry type writes to: [name column, amount column, first row]
const COLUMNS = {
  Income: ['A', 'B', FIRST_ROW],
  Needs:  ['C', 'D', FIRST_ROW],
  Wants:  ['E', 'F', FIRST_ROW],
  Invest: ['G', 'H', INVEST_FIRST_ROW],
};

/* ------------------------------------------------------------------ */
/* Menu                                                               */
/* ------------------------------------------------------------------ */

function onOpen(e) {
  if (!e) return;
  try {
    SpreadsheetApp.getUi()
      .createMenu('Budget')
      .addItem('Start new month', 'newMonth')
      .addToUi();
  } catch (err) {}
}

/** Run once after pasting the script. */
function setup() {
  // Installable trigger so the "Budget" menu shows up in the sheet
  const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'onOpen'; });
  if (!has) ScriptApp.newTrigger('onOpen').forSpreadsheet(SHEET_ID).onOpen().create();
  newMonth();
}

/** Rebuilds the layout of the current (leftmost) tab. Only use on an empty month — it clears the tab. */
function rebuildCurrent() {
  const sh = book_().getSheets()[0];
  buildLayout_(sh, sh.getName());
}

/** Adds a fresh month tab as the leftmost (current) sheet. */
function newMonth() {
  const ss = book_();
  const tz = ss.getSpreadsheetTimeZone();
  const now = new Date();
  const next = new Date(now.getFullYear(), now.getMonth() + 1, now.getDate());
  let name = Utilities.formatDate(now, tz, 'MMMyy').toLowerCase() + ' - ' +
             Utilities.formatDate(next, tz, 'MMMyy').toLowerCase();
  // avoid duplicate tab names
  let n = 2;
  const base = name;
  while (ss.getSheetByName(name)) name = base + ' (' + n++ + ')';

  const sh = ss.insertSheet(name, 0);
  buildLayout_(sh, name);

  // Remove the default empty "Sheet1" if it's untouched
  const blank = ss.getSheetByName('Sheet1') || ss.getSheetByName('Лист1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  ss.setActiveSheet(sh);
}

/** Sets a formula; if the sheet's locale wants ';' as argument separator (e.g. Russian), retries with ';'. */
function formula_(cell, f) {
  cell.setFormula(f);
  if (f.indexOf(',') === -1) return;
  SpreadsheetApp.flush();
  if (cell.getDisplayValue() === '#ERROR!') cell.setFormula(f.replace(/,/g, ';'));
}

/** Writes a 2D block; strings starting with '=' are written as formulas. */
function put_(sh, a1, rows) {
  const r0 = sh.getRange(a1);
  rows.forEach(function (row, i) {
    row.forEach(function (v, j) {
      const cell = r0.getCell(i + 1, j + 1);
      if (typeof v === 'string' && v.charAt(0) === '=') formula_(cell, v); else cell.setValue(v);
    });
  });
}

function buildLayout_(sh, title) {
  sh.clear();
  sh.setHiddenGridlines(false);

  sh.getRange('A1').setValue(title + '  budget worksheet').setFontSize(14).setFontWeight('bold');
  sh.getRange('I1').setValue('1 доллар в тг');
  sh.getRange('J1').setFormula('=GOOGLEFINANCE("CURRENCY:USDKZT")').setNumberFormat('#,##0.00');

  sh.getRange('C2').setValue(Math.round(SPLIT.needs * 100) + '% needs');
  sh.getRange('E2').setValue(Math.round(SPLIT.wants * 100) + '% wants');
  sh.getRange('G2').setValue(Math.round(SPLIT.savings * 100) + '% savings');

  // Header row with budgets
  put_(sh, 'A4:H4', [[
    'Income', '=SUM(B5:B37)',
    // whole-number percents so formulas work in any locale (e.g. Russian uses 0,5 not 0.5)
    'Needs', '=B4*' + Math.round(SPLIT.needs * 100) + '/100',
    'Wants', '=B4*' + Math.round(SPLIT.wants * 100) + '/100',
    'Savings', '=B4*' + Math.round(SPLIT.savings * 100) + '/100',
  ]]);

  // Savings column helpers
  put_(sh, 'G5:H6', [
    ['Needs left over', '=MAX(0,D39)'],
    ['Wants left over', '=MAX(0,F39)'],
  ]);
  put_(sh, 'G11:H11', [['Invest', '=SUM(H12:H37)']]);

  // Totals
  put_(sh, 'A38:H38', [[
    'Left in Total', '=D39+F39',
    '=IF(D38>D4,"TOO MUCH","IN RANGE")', '=SUM(D5:D37)',
    '=IF(F38>F4,"TOO MUCH","IN RANGE")', '=SUM(F5:F37)',
    'Total saving', '=H4+H5+H6',
  ]]);
  put_(sh, 'C39:H39', [[
    'Left for Needs', '=D4-D38',
    'Left for Wants', '=F4-F38',
    'Left after Invest', '=H38-H11',
  ]]);

  // Styling
  const colors = { A: '#d9ead3', C: '#cfe2f3', E: '#fce5cd', G: '#ead1dc' };
  Object.keys(colors).forEach(function (col) {
    const amt = String.fromCharCode(col.charCodeAt(0) + 1);
    sh.getRange(col + '4:' + amt + '4').setBackground(colors[col]).setFontWeight('bold');
    sh.getRange(col + '38:' + amt + '39').setBackground(colors[col]).setFontWeight('bold');
  });
  sh.getRange('C2:H2').setFontWeight('bold');
  sh.getRange('B4:B39').setNumberFormat('#,##0');
  sh.getRange('D4:D39').setNumberFormat('#,##0');
  sh.getRange('F4:F39').setNumberFormat('#,##0');
  sh.getRange('H4:H39').setNumberFormat('#,##0');
  sh.getRange('A4:H39').setBorder(null, null, null, null, false, true, '#e0e0e0', SpreadsheetApp.BorderStyle.SOLID);
  [180, 90, 200, 90, 200, 90, 160, 90].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.setFrozenRows(4);

  // Red "TOO MUCH"
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('TOO MUCH').setFontColor('#c5221f')
    .setRanges([sh.getRange('C38'), sh.getRange('E38')]).build();
  sh.setConditionalFormatRules([rule]);
}

/* ------------------------------------------------------------------ */
/* Web app                                                            */
/* ------------------------------------------------------------------ */

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (SECRET && p.key !== SECRET) throw new Error('Wrong key');
    const sh = book_().getSheets()[0]; // leftmost tab = current month
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    let label;
    try {
      label = addEntry_(sh, p.type, p.name, p.amount);
    } finally {
      lock.releaseLock();
    }
    return json_({ success: true, row: label });
  } catch (err) {
    return json_({ success: false, message: err.message });
  }
}

/** Writes one entry into the next empty row of the right column pair. Returns the label written. */
function addEntry_(sh, type, name, amount) {
  const cols = COLUMNS[type];
  if (!cols) throw new Error('Unknown type: ' + type);
  name = String(name || '').trim();
  if (!name) throw new Error('Name is empty');
  const value = Number(String(amount).replace(',', '.'));
  if (!isFinite(value) || value <= 0) throw new Error('Amount must be a positive number');

  const [nameCol, amtCol, start] = cols;
  const names = sh.getRange(nameCol + start + ':' + nameCol + LAST_ROW).getValues();
  const offset = names.findIndex(function (r) { return r[0] === ''; });
  if (offset === -1) throw new Error(type + ' column is full — start a new month');

  const row = start + offset;
  const tz = book_().getSpreadsheetTimeZone();
  const label = type === 'Income' ? name : name + '_' + Utilities.formatDate(new Date(), tz, 'MM/dd');
  sh.getRange(nameCol + row + ':' + amtCol + row).setValues([[label, value]]);
  return label;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
