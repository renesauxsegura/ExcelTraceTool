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
  var range = SpreadsheetApp.getActiveRange();
  if (!range) return;
  var cell = range.getCell(1, 1);
  var data = buildTrace_(mode, cell);
  data.origin = { sheet: cell.getSheet().getName(), a1: cell.getA1Notation() };
  var t = HtmlService.createTemplateFromFile('TraceDialog');
  t.dataJson = JSON.stringify(data);
  var html = t.evaluate().setWidth(560).setHeight(320);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Trace');
}

/** Called from the pop-up when you drill in (Right arrow) or back (Left arrow). */
function trace(mode, sheetName, a1) {
  var sheet = SpreadsheetApp.getActive().getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet not found: ' + sheetName);
  return buildTrace_(mode, sheet.getRange(a1).getCell(1, 1));
}

/** Called from the pop-up as you move through the list: jump to that range. */
function goTo(sheetName, a1) {
  var sheet = SpreadsheetApp.getActive().getSheetByName(sheetName);
  if (!sheet) return;
  sheet.getRange(a1).activate();
}

function buildTrace_(mode, cell) {
  var sheet = cell.getSheet();
  var self = {
    addr: sheet.getName() + '!' + cell.getA1Notation(),
    sheet: sheet.getName(), a1: cell.getA1Notation(),
    value: cell.getDisplayValue(), formula: cell.getFormula() || String(cell.getValue()),
    hiStart: -1, hiText: ''
  };
  var rows = mode === 'Precedents' ? precedentRows_(cell) : dependentRows_(cell);
  rows.unshift(self);
  return { mode: mode, title: mode + ' of ' + self.addr, rows: rows };
}

function namedRangeMap_(ss) {
  var map = {};
  ss.getNamedRanges().forEach(function (nr) { map[nr.getName().toUpperCase()] = nr.getRange(); });
  return map;
}

/** Turns bounds (possibly open-ended) into a concrete range on that sheet. */
function boundsToRange_(sheet, b) {
  var r2 = Math.min(b.r2, sheet.getMaxRows()), c2 = Math.min(b.c2, sheet.getMaxColumns());
  if (b.r1 > r2 || b.c1 > c2) return null;
  return sheet.getRange(b.r1, b.c1, r2 - b.r1 + 1, c2 - b.c1 + 1);
}

function precedentRows_(cell) {
  var formula = cell.getFormula();
  if (!formula) return [];
  var ss = SpreadsheetApp.getActive();
  var host = cell.getSheet();
  var names = null;
  var rows = [];

  tokenizeFormula(formula).forEach(function (t) {
    var row = { addr: t.text, sheet: null, a1: null, value: '', formula: '', hiStart: t.start, hiText: t.text };
    var rng = null;

    if (t.kind === 'EXTERNAL') {
      row.value = '(another file)';
      row.formula = t.text;
    } else if (t.kind === 'DYNAMIC') {
      row.value = '(dynamic reference)';
      row.formula = t.text;
    } else if (t.kind === 'NAME') {
      names = names || namedRangeMap_(ss);
      rng = names[t.name.toUpperCase()];
      if (!rng) return;                       // not a named range (e.g. a LET variable) - skip it
      row.addr = t.name + '  (' + rangeLabel_(rng, host) + ')';
    } else {
      var sh = t.sheet ? ss.getSheetByName(t.sheet) : host;
      if (!sh) {
        row.value = '(sheet not found)';
      } else {
        rng = boundsToRange_(sh, parseBounds(t.address));
        if (!rng) row.value = '(outside the sheet)';
        else row.addr = rangeLabel_(rng, host);
      }
    }

    if (rng) {
      var first = rng.getCell(1, 1);
      row.sheet = rng.getSheet().getName();
      row.a1 = rng.getA1Notation();
      row.value = first.getDisplayValue() + (rng.getNumRows() * rng.getNumColumns() > 1 ? '  …' : '');
      row.formula = first.getFormula() || String(first.getValue());
    }
    rows.push(row);
  });
  return rows;
}

function rangeLabel_(rng, hostSheet) {
  var name = rng.getSheet().getName();
  var prefix = name === hostSheet.getName() ? '' : (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : "'" + name + "'") + '!';
  return prefix + rng.getA1Notation();
}

function dependentRows_(cell) {
  var ss = SpreadsheetApp.getActive();
  var target = cell.getSheet();
  var tName = target.getName().toUpperCase();
  var tRow = cell.getRow(), tCol = cell.getColumn();

  var names = {};
  ss.getNamedRanges().forEach(function (nr) {
    var r = nr.getRange();
    names[nr.getName().toUpperCase()] = {
      sheet: r.getSheet().getName().toUpperCase(),
      b: { r1: r.getRow(), r2: r.getLastRow(), c1: r.getColumn(), c2: r.getLastColumn() }
    };
  });

  var sheets = [target].concat(ss.getSheets().filter(function (s) { return s.getSheetId() !== target.getSheetId(); }));
  var rows = [];

  sheets.forEach(function (sh) {
    var shName = sh.getName();
    var data = sh.getDataRange();
    var formulas = data.getFormulas();
    var display = null;
    for (var r = 0; r < formulas.length; r++) {
      for (var c = 0; c < formulas[r].length; c++) {
        var f = formulas[r][c];
        if (!f) continue;
        if (sh === target && r + 1 === tRow && c + 1 === tCol) continue;   // the cell itself
        var hit = findHit_(tokenizeFormula(f), shName, tName, tRow, tCol, names);
        if (!hit) continue;
        display = display || data.getDisplayValues();
        var a1 = colNumToLetters(c + 1) + (r + 1);
        rows.push({
          addr: shName + '!' + a1 + (sh.isSheetHidden() ? '  [hidden]' : ''),
          sheet: shName, a1: a1, value: display[r][c], formula: f,
          hiStart: hit.start, hiText: hit.text
        });
      }
    }
  });
  return rows;
}

function findHit_(tokens, formulaSheet, tName, tRow, tCol, names) {
  for (var i = 0; i < tokens.length; i++) {
    var t = tokens[i];
    if (t.kind === 'CELL') {
      var sheetName = (t.sheet || formulaSheet).toUpperCase();
      if (sheetName === tName && boundsContain(parseBounds(t.address), tRow, tCol)) return t;
    } else if (t.kind === 'NAME') {
      var n = names[t.name.toUpperCase()];
      if (n && n.sheet === tName && boundsContain(n.b, tRow, tCol)) return t;
    }
  }
  return null;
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
  var cur = SpreadsheetApp.getCurrentCell();
  var fmt = cur ? cur.getNumberFormat() : '';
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
