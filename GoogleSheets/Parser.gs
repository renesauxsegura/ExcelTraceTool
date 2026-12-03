/**
 * Parser.gs - pure text logic for Trace Tool (no SpreadsheetApp calls), so it can be
 * unit-tested outside Google (see test/parser.test.js). Port of modTrace.bas / Module1.bas.
 *
 *   tokenizeFormula(f)     -> the references inside one formula, left to right
 *   parseBounds(addr)      -> numeric row/column bounds of an A1 address (open ends = Infinity)
 *   boundsContain(b, r, c) -> does that address cover row r, column c?
 *   classifyCell(f, v, sheetName)  -> colour-coding category for one cell
 *   shiftDecimals(fmt, delta)      -> number format with one decimal added / removed
 */

var TT_CELL = '\\$?[A-Za-z]{1,3}\\$?[0-9]{1,7}';
var TT_REF_RE = new RegExp(
  // 1: boundary (start, or a character that cannot be part of a reference)
  '(^|[^A-Za-z0-9_.$])' +
  // 2: quoted sheet name   3: plain sheet name   (optional)
  "(?:(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_]*))!)?" +
  // 4: the address or name. Longest forms first so A1:B2 wins over A1.
  '(' + TT_CELL + ':' + TT_CELL +                       // A1:B2
  '|' + TT_CELL + ':\\$?[A-Za-z]{1,3}(?![0-9])' +       // A2:A   (open-ended column)
  '|' + TT_CELL + ':\\$?[0-9]{1,7}' +                    // A2:2   (open-ended row)
  '|' + TT_CELL +                                        // A1
  '|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}' +               // A:C
  '|\\$?[0-9]{1,7}:\\$?[0-9]{1,7}' +                     // 1:3
  '|[A-Za-z_][A-Za-z0-9_.]*)' +                          // named range (or LET name, keyword...)
  // the reference must end here: not followed by more name characters, "(" (a function) or "!"/":"
  '(?=[^A-Za-z0-9_.(!:]|$)', 'g');

var TT_DYN_RE = /(^|[^A-Za-z0-9_.])(INDIRECT|OFFSET|INDEX|IMPORTRANGE)\s*\(/gi;
var TT_ADDR_RE = new RegExp('^(?:' + TT_CELL + '(?::(?:' + TT_CELL + '|\\$?[A-Za-z]{1,3}|\\$?[0-9]{1,7}))?' +
  '|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?[0-9]{1,7}:\\$?[0-9]{1,7})$');
var TT_KEYWORDS = { TRUE: 1, FALSE: 1 };

/** Blanks out the inside of "string literals" so text in quotes is never read as a reference. */
function maskStrings(f) {
  var out = '', inQ = false;
  for (var i = 0; i < f.length; i++) {
    var ch = f.charAt(i);
    if (ch === '"') { inQ = !inQ; out += ch; }
    else out += inQ ? ' ' : ch;
  }
  return out;
}

/**
 * Returns [{kind, sheet, address, name, start, text}] in formula order.
 *   kind: 'CELL' (address), 'NAME' (named range or other word), 'DYNAMIC' (INDIRECT/OFFSET/INDEX call),
 *         'EXTERNAL' (IMPORTRANGE call)
 *   start/text: 0-based position and literal text in the formula, used for highlighting.
 */
function tokenizeFormula(formula) {
  var result = [];
  if (!formula || formula.charAt(0) !== '=') return result;
  var masked = maskStrings(formula);
  var seen = {};
  var m;

  TT_REF_RE.lastIndex = 0;
  while ((m = TT_REF_RE.exec(masked)) !== null) {
    var start = m.index + m[1].length;
    var text = formula.substr(start, m[0].length - m[1].length);
    var sheet = m[2] !== undefined ? m[2].replace(/''/g, "'") : (m[3] || '');
    var target = m[4];
    var tok = { sheet: sheet, start: start, text: text, address: '', name: '' };
    if (TT_ADDR_RE.test(target)) {
      tok.kind = 'CELL';
      tok.address = target.replace(/\$/g, '').toUpperCase();
    } else {
      if (TT_KEYWORDS[target.toUpperCase()]) continue;
      tok.kind = 'NAME';
      tok.name = target;
    }
    var key = tok.kind + '|' + sheet.toUpperCase() + '|' + (tok.address || tok.name.toUpperCase());
    if (seen[key]) continue;
    seen[key] = true;
    result.push(tok);
  }

  TT_DYN_RE.lastIndex = 0;
  while ((m = TT_DYN_RE.exec(masked)) !== null) {
    var nameStart = m.index + m[1].length;
    var depth = 1, i = TT_DYN_RE.lastIndex, close = -1;
    for (; i < masked.length; i++) {
      var ch = masked.charAt(i);
      if (ch === '(') depth++;
      else if (ch === ')' && --depth === 0) { close = i; break; }
    }
    if (close < 0) continue;
    var raw = formula.substring(nameStart, close + 1);
    result.push({
      kind: m[2].toUpperCase() === 'IMPORTRANGE' ? 'EXTERNAL' : 'DYNAMIC',
      sheet: '', address: '', name: '', start: nameStart, text: raw
    });
  }

  result.sort(function (a, b) { return a.start - b.start; });
  return result;
}

function colLettersToNum(s) {
  var v = 0;
  s = s.toUpperCase();
  for (var i = 0; i < s.length; i++) v = v * 26 + (s.charCodeAt(i) - 64);
  return v;
}

function colNumToLetters(n) {
  var s = '';
  while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/** 'B2:D9' -> {r1:2, r2:9, c1:2, c2:4}. Whole columns/rows and open ends use Infinity. Null if not an address. */
function parseBounds(addr) {
  var parts = addr.replace(/\$/g, '').toUpperCase().split(':');
  function one(p) {
    var m = /^([A-Z]{1,3})([0-9]{1,7})$/.exec(p);
    if (m) return { r: +m[2], c: colLettersToNum(m[1]), t: 'cell' };
    if (/^[A-Z]{1,3}$/.test(p)) return { c: colLettersToNum(p), t: 'col' };
    if (/^[0-9]{1,7}$/.test(p)) return { r: +p, t: 'row' };
    return null;
  }
  var a = one(parts[0]);
  var b = parts.length > 1 ? one(parts[1]) : a;
  if (!a || !b) return null;
  // A2:A -> rows 2..end of column A;  A2:2 -> columns A..end of row 2;  A:C / 1:3 -> whole columns/rows
  var r1 = a.t === 'col' ? 1 : a.r;
  var c1 = a.t === 'row' ? 1 : a.c;
  var r2 = b.t === 'col' ? Infinity : b.r;
  var c2 = b.t === 'row' ? Infinity : b.c;
  if (a.t === 'cell' && b.t === 'col') { c2 = b.c; }
  if (a.t === 'cell' && b.t === 'row') { r2 = b.r; c2 = Infinity; }
  return { r1: Math.min(r1, r2), r2: Math.max(r1, r2), c1: Math.min(c1, c2), c2: Math.max(c1, c2) };
}

function boundsContain(b, row, col) {
  return !!b && row >= b.r1 && row <= b.r2 && col >= b.c1 && col <= b.c2;
}

/**
 * Wall-Street colour category for one cell:
 *   'blue'  hard-coded number/date, or a formula with no references (=1000*1.05)
 *   'black' formula that only uses this sheet
 *   'green' formula that pulls from another sheet
 *   'red'   formula that pulls from another file (IMPORTRANGE)
 *   null    text, blank or anything else (left alone)
 */
function classifyCell(formula, value, sheetName) {
  if (formula) {
    var toks = tokenizeFormula(formula);
    var hasRef = false, other = false;
    for (var i = 0; i < toks.length; i++) {
      var t = toks[i];
      if (t.kind === 'EXTERNAL') return 'red';
      if (t.kind === 'CELL' || t.kind === 'NAME') {
        hasRef = true;
        if (t.sheet && t.sheet.toUpperCase() !== String(sheetName).toUpperCase()) other = true;
      }
    }
    if (other) return 'green';
    return hasRef ? 'black' : 'blue';
  }
  if (typeof value === 'number' || value instanceof Date) return 'blue';
  return null;
}

/** Adds (delta=1) or removes (delta=-1) one decimal place in every section of a number format. */
function shiftDecimals(fmt, delta) {
  return fmt.split(';').map(function (s) { return adjustSection_(s, delta); }).join(';');
}

function adjustSection_(s, delta) {
  var inQ = false, lastPos = -1, dotPos = -1;
  for (var i = 0; i < s.length; i++) {
    var ch = s.charAt(i);
    if (inQ) { if (ch === '"') inQ = false; }
    else if (ch === '"') inQ = true;
    else if (ch === '_' || ch === '\\' || ch === '*') i++;
    else if (ch === '[') { i = s.indexOf(']', i); if (i < 0) break; }
    else if (ch === '0' || ch === '#' || ch === '?') lastPos = i;
    else if (ch === '.') dotPos = i;
  }
  if (lastPos < 0) return s;
  var hasDec = dotPos >= 0 && dotPos < lastPos;
  if (delta > 0) return s.slice(0, lastPos + 1) + (hasDec ? '0' : '.0') + s.slice(lastPos + 1);
  if (!hasDec) return s;
  if (lastPos - dotPos === 1) return s.slice(0, dotPos) + s.slice(lastPos + 1);
  return s.slice(0, lastPos) + s.slice(lastPos + 1);
}

/**
 * Trace engine that works on a snapshot of the whole spreadsheet, so the pop-up can trace,
 * drill in and go back without asking the server again (each server call costs ~1 second).
 *   snap = { sheets: [{ name, hidden, f: formulas[][], d: displayValues[][] }],
 *            names:  { UPPERCASE_NAME: { name, sheet, a1 } } }
 *   makeTracer(snap).trace('Precedents' | 'Dependents', sheetName, a1)
 *     -> { mode, title, rows: [{ addr, sheet, a1, value, formula, hiStart, hiText }] }
 *   Row 0 is the cell itself. Rows without a1 can't be jumped to (dynamic / external / missing).
 */
function makeTracer(snap) {
  var byName = {};
  snap.sheets.forEach(function (s) { byName[s.name.toUpperCase()] = s; });
  var names = {};
  Object.keys(snap.names || {}).forEach(function (k) {
    var n = snap.names[k];
    names[k] = { name: n.name, sheet: n.sheet, a1: n.a1, b: parseBounds(n.a1) };
  });
  var tokCache = {};
  function tokens(f) {
    var t = tokCache[f];
    if (!t) {
      t = tokCache[f] = tokenizeFormula(f);
      t.forEach(function (k) { if (k.kind === 'CELL') k.b = parseBounds(k.address); });
    }
    return t;
  }
  function cellAt(sh, r, c) {
    var dr = sh.d[r - 1], fr = sh.f[r - 1];
    var d = dr && dr[c - 1] != null ? String(dr[c - 1]) : '';
    var f = fr && fr[c - 1] ? fr[c - 1] : '';
    return { value: d, formula: f || d };
  }
  function quoteSheet(n) { return /^[A-Za-z_][A-Za-z0-9_]*$/.test(n) ? n : "'" + n.replace(/'/g, "''") + "'"; }
  function label(sheetName, a1, host) { return (sheetName.toUpperCase() === host.toUpperCase() ? '' : quoteSheet(sheetName) + '!') + a1; }
  function isMulti(b) { return b.r1 !== b.r2 || b.c1 !== b.c2; }

  function precedents(sh, formula) {
    var rows = [];
    tokens(formula).forEach(function (t) {
      var row = { addr: t.text, sheet: null, a1: null, value: '', formula: '', hiStart: t.start, hiText: t.text };
      var target = null, a1 = null, b = null;
      if (t.kind === 'EXTERNAL') { row.value = '(another file)'; row.formula = t.text; }
      else if (t.kind === 'DYNAMIC') { row.value = '(dynamic reference)'; row.formula = t.text; }
      else if (t.kind === 'NAME') {
        var n = names[t.name.toUpperCase()];
        if (!n || !n.b) return;                    // not a named range (e.g. a LET variable) - skip it
        target = byName[n.sheet.toUpperCase()]; a1 = n.a1; b = n.b;
        row.addr = t.name + '  (' + label(n.sheet, a1, sh.name) + ')';
        if (!target) row.value = '(sheet not found)';
      } else {
        target = t.sheet ? byName[t.sheet.toUpperCase()] : sh;
        a1 = t.address; b = t.b;
        if (!target) row.value = '(sheet not found)';
        else row.addr = label(target.name, a1, sh.name);
      }
      if (target && b) {
        var first = cellAt(target, b.r1, b.c1);
        row.sheet = target.name; row.a1 = a1;
        row.value = first.value + (isMulti(b) ? '  …' : '');
        row.formula = first.formula;
      }
      rows.push(row);
    });
    return rows;
  }

  function dependents(sh, row, col) {
    var tName = sh.name.toUpperCase();
    var order = [sh].concat(snap.sheets.filter(function (s) { return s !== sh; }));
    var rows = [];
    order.forEach(function (s) {
      var fName = s.name.toUpperCase();
      for (var r = 0; r < s.f.length; r++) {
        var fr = s.f[r];
        for (var c = 0; c < fr.length; c++) {
          var f = fr[c];
          if (!f) continue;
          if (s === sh && r + 1 === row && c + 1 === col) continue;   // the cell itself
          var hit = null, toks = tokens(f);
          for (var i = 0; i < toks.length && !hit; i++) {
            var t = toks[i];
            if (t.kind === 'CELL') {
              if ((t.sheet ? t.sheet.toUpperCase() : fName) === tName && boundsContain(t.b, row, col)) hit = t;
            } else if (t.kind === 'NAME') {
              var n = names[t.name.toUpperCase()];
              if (n && n.sheet.toUpperCase() === tName && boundsContain(n.b, row, col)) hit = t;
            }
          }
          if (!hit) continue;
          var a1 = colNumToLetters(c + 1) + (r + 1);
          rows.push({
            addr: s.name + '!' + a1 + (s.hidden ? '  [hidden]' : ''),
            sheet: s.name, a1: a1, value: s.d[r] ? String(s.d[r][c]) : '', formula: f,
            hiStart: hit.start, hiText: hit.text
          });
        }
      }
    });
    return rows;
  }

  function trace(mode, sheetName, a1) {
    var sh = byName[String(sheetName).toUpperCase()];
    if (!sh) throw new Error('Sheet not found: ' + sheetName);
    var b = parseBounds(String(a1).split(':')[0]);
    var at = cellAt(sh, b.r1, b.c1);
    var cellA1 = colNumToLetters(b.c1) + b.r1;
    var self = { addr: sh.name + '!' + cellA1, sheet: sh.name, a1: cellA1, value: at.value,
                 formula: at.formula, hiStart: -1, hiText: '' };
    var f = (sh.f[b.r1 - 1] || [])[b.c1 - 1] || '';
    var rows = mode === 'Precedents' ? (f ? precedents(sh, f) : []) : dependents(sh, b.r1, b.c1);
    rows.unshift(self);
    return { mode: mode, title: mode + ' of ' + self.addr, rows: rows };
  }

  return { trace: trace };
}

/** The parser + trace engine as JavaScript source, so the pop-up can run it in the browser. */
function parserSource() {
  var vars = 'var TT_CELL = ' + JSON.stringify(TT_CELL) + ';\n' +
    'var TT_REF_RE = ' + TT_REF_RE.toString() + ';\n' +
    'var TT_DYN_RE = ' + TT_DYN_RE.toString() + ';\n' +
    'var TT_ADDR_RE = ' + TT_ADDR_RE.toString() + ';\n' +
    'var TT_KEYWORDS = ' + JSON.stringify(TT_KEYWORDS) + ';\n';
  return vars + [maskStrings, tokenizeFormula, colLettersToNum, colNumToLetters, parseBounds,
    boundsContain, makeTracer].map(function (fn) { return fn.toString(); }).join('\n');
}

// Lets Node load this file for the tests; Apps Script ignores it.
if (typeof module !== 'undefined') {
  module.exports = {
    tokenizeFormula: tokenizeFormula, parseBounds: parseBounds, boundsContain: boundsContain,
    classifyCell: classifyCell, shiftDecimals: shiftDecimals, colNumToLetters: colNumToLetters,
    maskStrings: maskStrings, makeTracer: makeTracer, parserSource: parserSource
  };
}
