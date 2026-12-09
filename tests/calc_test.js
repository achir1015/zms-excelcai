// node tests/calc_test.js：公式引擎的快速檢查
require('../js/excel/calc.js');
const X = globalThis.XLCalc;
const data = { 'S!A1': '姓名', 'S!B1': '分數', 'S!A2': '王', 'S!B2': 80, 'S!A3': '李', 'S!B3': 55, 'S!A4': '陳', 'S!B4': 92, 'S!C1': 0 };
const ctx = { sheet: 'S', names: { 分數: 'S!$B$2:$B$4' }, get: (s, r, c) => { const v = data[s + '!' + X.addr(r, c)]; return v === undefined ? null : v; }, hasSheet: () => true };
let bad = 0;
const T = (f, want) => {
  let r;
  try { r = X.evaluate(X.parse(f), ctx); } catch (e) { r = 'SYNTAX:' + e.message; }
  const got = r && r.code ? r.code : r;
  const ok = want === undefined || (typeof want === 'number' ? Math.abs(got - want) < 1e-6 : got === want);
  if (!ok) bad++;
  console.log((ok ? 'ok  ' : 'BAD ') + f + ' => ' + got + (ok ? '' : '  (要 ' + want + ')'));
};
T('SUM(B2:B4)', 227); T('AVERAGE(B2:B4)', 227 / 3); T('MAX(分數)', 92); T('IF(B3>=60,"及格","不及格")', '不及格');
T('COUNTIF(B2:B4,">=60")', 2); T('VLOOKUP("李",A2:B4,2,FALSE)', 55); T('RANK(B2,$B$2:$B$4)', 2); T('B2/C1', '#DIV/0!');
T('SUMM(B2:B4)', '#NAME?'); T('ROUND(10/3,2)', 3.33); T('SUM(B2:B4'); T('DATEDIF(DATE(2000,5,1),DATE(2024,4,30),"Y")', 23);
T('TEXT(1234.5,"#,##0.0")', '1,234.5'); T('"a"&B2', 'a80'); T('-B2^2', 6400); T('B2*10%', 8); T('LEFT("A123456789",1)', 'A');
T('PMT(2%/12,36,-300000)', 8592.7736197); T('SUMIF(A2:A4,"王",B2:B4)', 80); T('AND(B2>60,B4>60)', true); T('EOMONTH(DATE(2024,1,15),0)', X.dateSerial(2024, 1, 31));
T('COUNTA(A1:B4)', 8); T('AVERAGEIF(B2:B4,">60")', 86); T('IFERROR(B2/C1,0)', 0); T('INDEX(A2:B4,3,1)', '陳'); T('MATCH(92,B2:B4,0)', 3);
console.log(X.shiftFormula('SUM(B2:B5)*$C$1+D$3', 1, 1), X.cycleAbs('=A1+B2'), X.adjustFormula('SUM(B2:B5)+C9', 'row', 3, 1, () => true));
console.log(X.format(1234.5, { nf: 'currency' }), X.format(0.256, { nf: 'percent', dec: 1 }), X.format(45000, { nf: 'date' }), JSON.stringify([X.parseInput('2024/3/5'), X.parseInput('1,200'), X.parseInput('15%')]));
console.log(bad ? '有 ' + bad + ' 個錯誤' : '全部通過');
