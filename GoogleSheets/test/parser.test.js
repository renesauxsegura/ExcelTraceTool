// Run: node GoogleSheets/test/parser.test.js
// Loads Parser.gs as plain JavaScript and checks it against formulas a financial model uses.
const path = require('path');
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');

const src = fs.readFileSync(path.join(__dirname, '..', 'Parser.gs'), 'utf8');
const ctx = { module: { exports: {} } };
vm.createContext(ctx);
vm.runInContext(src, ctx);
const P = ctx.module.exports;

let passed = 0, failed = 0;
function test(name, fn) {
  try { fn(); passed++; } catch (e) { failed++; console.log('FAIL ' + name + '\n   ' + e.message); }
}
const toks = f => P.tokenizeFormula(f).map(t => ({ kind: t.kind, sheet: t.sheet, ref: t.address || t.name || t.text, text: t.text }));
const refs = f => toks(f).map(t => (t.sheet ? t.sheet + '!' : '') + t.ref);
const eq = (a, b) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), b);

// --- tokenizer ---
test('simple cells', () => eq(refs('=A1+A2*2'), ['A1', 'A2']));
test('absolute refs', () => eq(refs('=$A$1*B$2+$C3'), ['A1', 'B2', 'C3']));
test('range in SUM', () => eq(refs('=SUM(B4:B20)'), ['B4:B20']));
test('plain sheet', () => eq(refs('=Inputs!B5*2'), ['Inputs!B5']));
test('quoted sheet', () => eq(refs("='Calc Sheet'!C3+'Calc Sheet'!D4:D9"), ['Calc Sheet!C3', 'Calc Sheet!D4:D9']));
test("sheet with apostrophe", () => eq(refs("='Bob''s Model'!A1"), ["Bob's Model!A1"]));
test('whole column / row', () => eq(refs('=SUM(A:A)+SUM(3:3)+SUM(B:D)'), ['A:A', '3:3', 'B:D']));
test('open-ended column A2:A', () => eq(refs('=SUM(A2:A)'), ['A2:A']));
test('open-ended row B3:3', () => eq(refs('=SUM(B3:3)'), ['B3:3']));
test('functions are not refs', () => eq(refs('=ROUND(SUM(A1:A3),2)+IFERROR(B1,0)'), ['A1:A3', 'B1']));
test('strings ignored', () => eq(refs('=IF(A1>0,"See B2 on Sheet1!C3","")'), ['A1']));
test('TRUE/FALSE dropped', () => eq(refs('=VLOOKUP(A1,Data!A:C,3,FALSE)'), ['A1', 'Data!A:C']));
test('named range', () => eq(toks('=Revenue*TaxRate').map(t => t.kind + ':' + t.ref), ['NAME:Revenue', 'NAME:TaxRate']));
test('name like Q1_Sales is a name, not Q1', () => eq(refs('=Q1_Sales+Q1'), ['Q1_Sales', 'Q1']));
test('duplicates removed', () => eq(refs('=A1+A1+$A$1'), ['A1']));
test('scientific number is not a ref', () => eq(refs('=1E5*A1'), ['A1']));
test('decimal numbers ignored', () => eq(refs('=A1*1.05'), ['A1']));
test('INDIRECT is dynamic', () => {
  const t = toks('=INDIRECT("A"&B1)+C1');
  eq(t.map(x => x.kind + ':' + x.text), ['DYNAMIC:INDIRECT("A"&B1)', 'CELL:B1', 'CELL:C1']);
});
test('OFFSET nested parens', () => {
  const t = toks('=OFFSET(A1,MATCH(X1,B:B,0),0)');
  eq(t[0], { kind: 'DYNAMIC', sheet: '', ref: 'OFFSET(A1,MATCH(X1,B:B,0),0)', text: 'OFFSET(A1,MATCH(X1,B:B,0),0)' });
});
test('IMPORTRANGE is external', () => {
  const t = toks('=SUM(IMPORTRANGE("https://docs.google.com/x","Sheet1!A1:A9"))');
  eq(t.map(x => x.kind), ['EXTERNAL']);
});
test('positions for highlighting', () => {
  const f = "=A1+'Calc Sheet'!B2*Rate";
  P.tokenizeFormula(f).forEach(t => assert.strictEqual(f.substr(t.start, t.text.length), t.text));
  eq(P.tokenizeFormula(f).map(t => t.text), ['A1', "'Calc Sheet'!B2", 'Rate']);
});
test('lowercase refs', () => eq(refs('=a1+sheet2!b3'), ['A1', 'sheet2!B3']));
test('not a formula', () => eq(refs('A1+B1'), []));
test('LET variable names come out as NAME (Code.gs skips unknown names)',
  () => eq(toks('=LET(x,A1*2,x+1)').map(t => t.kind + ':' + t.ref), ['NAME:x', 'CELL:A1']));

// --- bounds ---
const b = a => { const r = P.parseBounds(a); return r && [r.r1, r.r2, r.c1, r.c2].map(v => v === Infinity ? 'inf' : v); };
test('bounds cell', () => eq(b('C5'), [5, 5, 3, 3]));
test('bounds range reversed', () => eq(b('D9:B2'), [2, 9, 2, 4]));
test('bounds column', () => eq(b('B:D'), [1, 'inf', 2, 4]));
test('bounds row', () => eq(b('3:5'), [3, 5, 1, 'inf']));
test('bounds open column', () => eq(b('A2:A'), [2, 'inf', 1, 1]));
test('bounds open row', () => eq(b('B3:3'), [3, 3, 2, 'inf']));
test('contains', () => {
  assert(P.boundsContain(P.parseBounds('A2:A'), 500, 1));
  assert(!P.boundsContain(P.parseBounds('A2:A'), 1, 1));
  assert(P.boundsContain(P.parseBounds('B4:B20'), 10, 2));
  assert(!P.boundsContain(P.parseBounds('B4:B20'), 10, 3));
});
test('column letters', () => eq([1, 26, 27, 52, 703].map(P.colNumToLetters), ['A', 'Z', 'AA', 'AZ', 'AAA']));

// --- colour coding ---
test('colour: input number', () => assert.strictEqual(P.classifyCell('', 100, 'S'), 'blue'));
test('colour: text left alone', () => assert.strictEqual(P.classifyCell('', 'Revenue', 'S'), null));
test('colour: blank left alone', () => assert.strictEqual(P.classifyCell('', '', 'S'), null));
test('colour: hard-coded formula', () => assert.strictEqual(P.classifyCell('=1000*1.05', 1050, 'S'), 'blue'));
test('colour: same sheet', () => assert.strictEqual(P.classifyCell('=A1*2', 0, 'S'), 'black'));
test('colour: own sheet named', () => assert.strictEqual(P.classifyCell('=S!A1*2', 0, 'S'), 'black'));
test('colour: other sheet', () => assert.strictEqual(P.classifyCell('=Inputs!A1*2', 0, 'S'), 'green'));
test('colour: other file', () => assert.strictEqual(P.classifyCell('=IMPORTRANGE("u","A1")', 0, 'S'), 'red'));
test('colour: TRUE only', () => assert.strictEqual(P.classifyCell('=TRUE', true, 'S'), 'blue'));

// --- decimals ---
test('add decimal', () => assert.strictEqual(P.shiftDecimals('#,##0_);(#,##0);"-"_)', 1), '#,##0.0_);(#,##0.0);"-"_)'));
test('add second decimal', () => assert.strictEqual(P.shiftDecimals('0.0%', 1), '0.00%'));
test('remove decimal', () => assert.strictEqual(P.shiftDecimals('0.0"x";(0.0"x")', -1), '0"x";(0"x")'));
test('remove from none', () => assert.strictEqual(P.shiftDecimals('#,##0', -1), '#,##0'));

// --- trace engine (runs in the pop-up) ---
const snap = {
  sheets: [
    { name: 'Model', hidden: false,
      f: [['', '', ''], ['', '', '=Inputs!B2*TaxRate'], ['', '=SUM(C2:C3)', "='Calc Sheet'!A1+C2"], ['', '=INDIRECT("A1")+IMPORTRANGE("x","A1")', '']],
      d: [['Label', '', ''], ['', '', '25'], ['', '50', '35'], ['', '#REF!', '']] },
    { name: 'Inputs', hidden: false, f: [['', ''], ['', '']], d: [['', ''], ['', '100']] },
    { name: 'Calc Sheet', hidden: true, f: [['=Model!C2*0.4']], d: [['10']] },
    { name: 'Tax', hidden: false, f: [['']], d: [['0.25']] }
  ],
  names: { TAXRATE: { name: 'TaxRate', sheet: 'Tax', a1: 'A1' } }
};
const T = P.makeTracer(snap);
const rowsOf = d => d.rows.map(r => [r.addr, r.value, r.a1]);
test('tracer: self row', () => eq(T.trace('Precedents', 'Model', 'C2').rows[0], { addr: 'Model!C2', sheet: 'Model', a1: 'C2', value: '25', formula: '=Inputs!B2*TaxRate', hiStart: -1, hiText: '' }));
test('tracer: precedents other sheet + name', () => eq(rowsOf(T.trace('Precedents', 'Model', 'C2')).slice(1),
  [['Inputs!B2', '100', 'B2'], ['TaxRate  (Tax!A1)', '0.25', 'A1']]));
test('tracer: precedents range + quoted sheet', () => eq(rowsOf(T.trace('Precedents', 'model', 'C3')).slice(1),
  [["'Calc Sheet'!A1", '10', 'A1'], ['C2', '25', 'C2']]));
test('tracer: range shows …', () => eq(rowsOf(T.trace('Precedents', 'Model', 'B3'))[1], ['C2:C3', '25  …', 'C2:C3']));
test('tracer: highlight position', () => { const r = T.trace('Precedents', 'Model', 'C2').rows[2]; eq([r.hiStart, r.hiText], [11, 'TaxRate']); });
test('tracer: dynamic + external rows', () => eq(rowsOf(T.trace('Precedents', 'Model', 'B4')).slice(1).map(r => r[1]), ['(dynamic reference)', '(another file)']));
test('tracer: constant has no precedents', () => eq(T.trace('Precedents', 'Inputs', 'B2').rows.length, 1));
test('tracer: dependents across sheets, hidden marked', () => eq(rowsOf(T.trace('Dependents', 'Model', 'C2')).slice(1),
  [['Model!B3', '50', 'B3'], ['Model!C3', '35', 'C3'], ['Calc Sheet!A1  [hidden]', '10', 'A1']]));
test('tracer: dependents via named range', () => eq(rowsOf(T.trace('Dependents', 'Tax', 'A1')).slice(1), [['Model!C2', '25', 'C2']]));
test('tracer: drill uses first cell of a range', () => eq(T.trace('Precedents', 'Model', 'C2:C3').rows[0].a1, 'C2'));
test('tracer: outside data range is blank', () => eq(T.trace('Dependents', 'Model', 'Z99').rows[0].value, ''));
test('parserSource runs on its own', () => {
  const src2 = P.parserSource();
  assert.ok(!/<\//.test(src2), 'contains </');
  const c2 = {}; vm.createContext(c2); vm.runInContext(src2 + '\nvar out = makeTracer(SNAP).trace("Dependents","Model","C2").rows.length;', Object.assign(c2, { SNAP: JSON.parse(JSON.stringify(snap)) }));
  eq(c2.out, 4);
});

console.log(`${passed} passed, ${failed} failed`);
process.exit(failed ? 1 : 0);
