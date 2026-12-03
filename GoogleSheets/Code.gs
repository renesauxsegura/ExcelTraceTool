/**
 * Trace Tool for Google Sheets - menu, shortcuts, tracing and formatting.
 * Port of the Excel Trace Tool. Parsing lives in Parser.gs; the pop-up is TraceDialog.html.
 *
 * Shortcuts (Google only lets scripts use Ctrl+Alt+Shift + a digit; on Mac: Cmd+Option+Shift):
 *   Ctrl+Alt+Shift+9  Trace precedents        Ctrl+Alt+Shift+0  Trace dependents
 *   Ctrl+Alt+Shift+1  Number format            Ctrl+Alt+Shift+5  Percent format
 *   Ctrl+Alt+Shift+8  Multiple format (0.0x)   Ctrl+Alt+Shift+2  Colour coding
 *   Ctrl+Alt+Shift+3  Add a decimal            Ctrl+Alt+Shift+4  Remove a decimal
 * They are declared in appsscript.json ("macros").
 */

var FMT_NUM = '#,##0_);(#,##0);"-"_)';
var FMT_PCT = '0.0%;(0.0%);"-"';
var FMT_MULT = '0.0"x";(0.0"x");"-"';
var COLOURS = { blue: '#0000ff', black: '#000000', green: '#008000', red: '#ff0000' };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Trace Tool')
    .addItem('Trace precedents   (Ctrl+Alt+Shift+9)', 'tracePrecedents')
    .addItem('Trace dependents   (Ctrl+Alt+Shift+0)', 'traceDependents')
    .addSeparator()
    .addItem('Colour code        (Ctrl+Alt+Shift+2)', 'colourCode')
    .addItem('Number format      (Ctrl+Alt+Shift+1)', 'formatNumber')
    .addItem('Percent format     (Ctrl+Alt+Shift+5)', 'formatPercent')
    .addItem('Multiple format    (Ctrl+Alt+Shift+8)', 'formatMultiple')
    .addItem('Add a decimal      (Ctrl+Alt+Shift+3)', 'increaseDecimal')
    .addItem('Remove a decimal   (Ctrl+Alt+Shift+4)', 'decreaseDecimal')
    .addSeparator()
    .addItem('Shortcuts & help', 'showHelp')
    .addToUi();
}

// ---------------------------------------------------------------------------------------
// Tracing
// ---------------------------------------------------------------------------------------

function tracePrecedents() { openTrace_('Precedents'); }
function traceDependents() { openTrace_('Dependents'); }

function openTrace_(mode) {
  // (getCurrentCell() would be nicer, but it isn't allowed with the "this spreadsheet only" permission)
  var range = SpreadsheetApp.getActiveRange();
  if (!range) return;
  var cell = range.getCell(1, 1);
  var host = cell.getSheet().getName();
  var ss = SpreadsheetApp.getActive();
  var names = namedRanges_(ss);
  // Precedents: read just the sheets this formula points at, so the pop-up opens quickly.
  // The pop-up then fetches the rest in the background (fullSnapshot) before you drill further.
  var only = null;
  if (mode === 'Precedents') {
    only = {};
    only[host.toUpperCase()] = true;
    tokenizeFormula(cell.getFormula()).forEach(function (t) {
      if (t.kind === 'CELL' && t.sheet) only[t.sheet.toUpperCase()] = true;
      var n = t.kind === 'NAME' && names[t.name.toUpperCase()];
      if (n) only[n.sheet.toUpperCase()] = true;
    });
  }
  var boot = {
    mode: mode,
    origin: { sheet: host, a1: cell.getA1Notation() },
    partial: !!only,
    snap: { sheets: readSheets_(ss, only), names: names }
  };
  var t = HtmlService.createTemplateFromFile('TraceDialog');
  t.bootJson = JSON.stringify(boot).replace(/</g, '\\u003c');   // so text like "</script>" in a cell cannot break the page
  t.parserJs = parserSource();
  var html = t.evaluate().setWidth(560).setHeight(320);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Trace');
}

/** Called from the pop-up right after it opens: the whole spreadsheet, for drilling further. */
function fullSnapshot() {
  var ss = SpreadsheetApp.getActive();
  return JSON.stringify({ sheets: readSheets_(ss, null), names: namedRanges_(ss) });
}

/** Formulas + displayed values of each sheet (2 calls per sheet), or only the sheets in `only`. */
function readSheets_(ss, only) {
  var out = [];
  ss.getSheets().forEach(function (sh) {
    var name = sh.getName();
    if (only && !only[name.toUpperCase()]) return;
    var data = sh.getDataRange();
    out.push({ name: name, hidden: sh.isSheetHidden(), f: data.getFormulas(), d: data.getDisplayValues() });
  });
  return out;
}

function namedRanges_(ss) {
  var names = {};
  ss.getNamedRanges().forEach(function (nr) {
    var r = nr.getRange();
    names[nr.getName().toUpperCase()] = { name: nr.getName(), sheet: r.getSheet().getName(), a1: r.getA1Notation() };
  });
  return names;
}

/** Called from the pop-up as you move through the list: jump to that range. */
function goTo(sheetName, a1) {
  var sheet = SpreadsheetApp.getActive().getSheetByName(sheetName);
  if (!sheet) return;
  var rng;
  try { rng = sheet.getRange(a1); }
  catch (e) { rng = boundsToRange_(sheet, parseBounds(a1)); }
  if (rng) rng.activate();
}

/** Turns bounds (possibly open-ended) into a concrete range on that sheet. */
function boundsToRange_(sheet, b) {
  if (!b) return null;
  var r2 = Math.min(b.r2, sheet.getMaxRows()), c2 = Math.min(b.c2, sheet.getMaxColumns());
  if (b.r1 > r2 || b.c1 > c2) return null;
  return sheet.getRange(b.r1, b.c1, r2 - b.r1 + 1, c2 - b.c1 + 1);
}

// ---------------------------------------------------------------------------------------
// Formatting
// ---------------------------------------------------------------------------------------

function formatNumber() { applyFormat_(FMT_NUM); }
function formatPercent() { applyFormat_(FMT_PCT); }
function formatMultiple() { applyFormat_(FMT_MULT); }
function increaseDecimal() { stepDecimals_(1); }
function decreaseDecimal() { stepDecimals_(-1); }

function activeRanges_() {
  var list = SpreadsheetApp.getActiveRangeList();
  return list ? list.getRanges() : [];
}

function applyFormat_(fmt) {
  activeRanges_().forEach(function (r) { r.setNumberFormat(fmt); });
}

function stepDecimals_(delta) {
  var cur = SpreadsheetApp.getActiveRange();
  var fmt = cur ? cur.getCell(1, 1).getNumberFormat() : '';
  if (!fmt || fmt === 'General' || fmt === '0.###############') fmt = FMT_NUM;
  var next = shiftDecimals(fmt, delta);
  activeRanges_().forEach(function (r) { r.setNumberFormat(next); });
}

/** Ctrl+Alt+Shift+2: blue inputs, black same-sheet formulas, green other sheets, red other files. */
function colourCode() {
  activeRanges_().forEach(function (rng) {
    var sheet = rng.getSheet();
    var last = sheet.getDataRange();
    var rows = Math.min(rng.getNumRows(), last.getLastRow() - rng.getRow() + 1);
    var cols = Math.min(rng.getNumColumns(), last.getLastColumn() - rng.getColumn() + 1);
    if (rows < 1 || cols < 1) return;
    var area = sheet.getRange(rng.getRow(), rng.getColumn(), rows, cols);
    var formulas = area.getFormulas(), values = area.getValues();
    var groups = { blue: [], black: [], green: [], red: [] };
    for (var r = 0; r < rows; r++) {
      for (var c = 0; c < cols; c++) {
        var kind = classifyCell(formulas[r][c], values[r][c], sheet.getName());
        if (kind) groups[kind].push(colNumToLetters(area.getColumn() + c) + (area.getRow() + r));
      }
    }
    Object.keys(groups).forEach(function (k) {
      if (groups[k].length) sheet.getRangeList(groups[k]).setFontColor(COLOURS[k]);
    });
  });
}

function showHelp() {
  var msg = [
    'TRACE (Mac: Cmd+Option+Shift instead of Ctrl+Alt+Shift)',
    '  Ctrl+Alt+Shift+9   Trace precedents',
    '  Ctrl+Alt+Shift+0   Trace dependents',
    '',
    'In the trace pop-up:',
    '  Up / Down   move (the sheet jumps there)',
    '  Right       drill into that row        Left   go back',
    '  Enter       close and stay             Esc    close and return to the start',
    '',
    'FORMATTING',
    '  Ctrl+Alt+Shift+2   Colour code (blue inputs, black formulas, green other sheets, red other files)',
    '  Ctrl+Alt+Shift+1 / 5 / 8   Number / percent / multiple format',
    '  Ctrl+Alt+Shift+3 / 4   Add / remove a decimal',
    '',
    'If a shortcut does nothing the first time, run that item once from the Trace Tool menu',
    'and allow the permissions Google asks for. After that the shortcuts work.'
  ].join('\n');
  SpreadsheetApp.getUi().alert('Trace Tool', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}
