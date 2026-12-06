/**
 * Expense tracker — Google Apps Script
 *
 * Standalone Apps Script project tied to the sheet via SHEET_ID.
 * The website sends expenses here; they're written into the leftmost
 * (current month) tab. Income is typed into the sheet by hand.
 * Use the "Budget → Start new month" menu to add a fresh tab each month.
 */

// Optional password so strangers who find your URL can't add rows.
// Put the same value in SECRET in index.html. Leave '' to disable.
const SECRET = '';

// The Google Sheet this script writes to
const SHEET_ID = '1wQ2eySwSZ--77U7EsHsgfLE-uo4hLtI-b7P81pQ4IwU';
function book_() { return SpreadsheetApp.openById(SHEET_ID); }

const FIRST_ROW = 5;    // first entry row
const LAST_ROW = 300;   // last entry row

// Which columns each entry type writes to: [name column, amount column]
const COLUMNS = {
  Income:  ['A', 'B'],
  Expense: ['C', 'D'],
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

function buildLayout_(sh, title) {
  sh.clear();
  sh.clearConditionalFormatRules();

  sh.getRange('A1').setValue(title + '  expenses').setFontSize(14).setFontWeight('bold');
  sh.getRange('E1').setValue('1 доллар в тг');
  sh.getRange('F1').setFormula('=GOOGLEFINANCE("CURRENCY:USDKZT")').setNumberFormat('#,##0.00');

  // Totals row
  sh.getRange('A4').setValue('Income');
  sh.getRange('B4').setFormula('=SUM(B5:B' + LAST_ROW + ')');
  sh.getRange('C4').setValue('Expenses');
  sh.getRange('D4').setFormula('=SUM(D5:D' + LAST_ROW + ')');
  sh.getRange('E4').setValue('Left');
  sh.getRange('F4').setFormula('=B4-D4');

  // Styling
  sh.getRange('A4:B4').setBackground('#d9ead3');
  sh.getRange('C4:D4').setBackground('#f4cccc');
  sh.getRange('E4:F4').setBackground('#cfe2f3');
  sh.getRange('A4:F4').setFontWeight('bold');
  sh.getRange('B4:B' + LAST_ROW).setNumberFormat('#,##0');
  sh.getRange('D4:D' + LAST_ROW).setNumberFormat('#,##0');
  sh.getRange('F4').setNumberFormat('#,##0');
  [180, 100, 240, 100, 120, 110].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.setFrozenRows(4);

  // Red "Left" when negative
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0).setFontColor('#c5221f')
    .setRanges([sh.getRange('F4')]).build();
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
      label = addEntry_(sh, p.type || 'Expense', p.name, p.amount);
    } finally {
      lock.releaseLock();
    }
    return json_({ success: true, row: label });
  } catch (err) {
    return json_({ success: false, message: err.message });
  }
}

/** POST (used by the iPhone Apple Pay automation): form fields or a JSON body with name, amount. */
function doPost(e) {
  const p = Object.assign({}, (e && e.parameter) || {});
  try {
    if (e && e.postData && /json/.test(e.postData.type || '')) Object.assign(p, JSON.parse(e.postData.contents));
  } catch (err) {}
  return doGet({ parameter: p });
}

/** Writes one entry into the next empty row of the right column pair. Returns the label written. */
function addEntry_(sh, type, name, amount) {
  const cols = COLUMNS[type];
  if (!cols) throw new Error('Unknown type: ' + type);
  name = String(name || '').trim();
  if (!name) throw new Error('Name is empty');
  const value = parseAmount_(amount);
  if (!isFinite(value) || value <= 0) throw new Error('Amount must be a positive number');

  const [nameCol, amtCol] = cols;
  const names = sh.getRange(nameCol + FIRST_ROW + ':' + nameCol + LAST_ROW).getValues();
  const offset = names.findIndex(function (r) { return r[0] === ''; });
  if (offset === -1) throw new Error('Sheet is full — start a new month');

  const row = FIRST_ROW + offset;
  const tz = book_().getSpreadsheetTimeZone();
  const label = type === 'Income' ? name : name + '_' + Utilities.formatDate(new Date(), tz, 'MM/dd');
  sh.getRange(nameCol + row + ':' + amtCol + row).setValues([[label, value]]);
  return label;
}

/** Turns "1 500,00 ₸", "₸1,500.00", "1500" etc. (e.g. from Apple Wallet) into a number. */
function parseAmount_(s) {
  s = String(s || '').replace(/[^\d.,]/g, '');
  if (s.indexOf(',') !== -1 && s.indexOf('.') !== -1) s = s.replace(/,/g, '');
  else if (/,\d{1,2}$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
  else s = s.replace(/,/g, '');
  return parseFloat(s);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
