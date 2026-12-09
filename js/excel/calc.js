/* 虛擬 Excel 的公式引擎：解析公式（=SUM(B2:B5)*2）、計算、錯誤值（#DIV/0! #NAME? …）、日期序號、數值格式。
 * 純 JavaScript，不需要網路；電腦版、線上版、手機版、課程自動檢查（node）共用。
 * 儲存格位址：A1、$A$1、工作表!A1、'一月 業績'!A1:B5；定義的名稱（單價）；函數名稱可含點（RANK.EQ）。 */
(function (global) {
  'use strict';

  // ================================================================ 位址
  function colNum(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
  function colName(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function addr(r, c) { return colName(c) + r; }
  function parseAddr(a) {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(a).trim());
    return m ? { r: +m[2], c: colNum(m[1]) } : null;
  }
  /** 'A1:C5' → {r1,c1,r2,c2}（正規化，左上到右下）；'A:A' 整欄、'3:3' 整列 */
  function parseRange(s) {
    s = String(s || '').replace(/\$/g, '').trim();
    const i = s.lastIndexOf('!');
    if (i >= 0) s = s.slice(i + 1);
    let m = /^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/.exec(s);
    if (m) {
      const r1 = +m[2], c1 = colNum(m[1]), r2 = m[4] ? +m[4] : r1, c2 = m[3] ? colNum(m[3]) : c1;
      return { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
    }
    m = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(s);
    if (m) { const a = colNum(m[1]), b = colNum(m[2]); return { r1: 1, c1: Math.min(a, b), r2: 1000, c2: Math.max(a, b) }; }
    m = /^(\d+):(\d+)$/.exec(s);
    if (m) return { r1: Math.min(+m[1], +m[2]), c1: 1, r2: Math.max(+m[1], +m[2]), c2: 60 };
    return null;
  }
  function rangeStr(g) { return g.r1 === g.r2 && g.c1 === g.c2 ? addr(g.r1, g.c1) : addr(g.r1, g.c1) + ':' + addr(g.r2, g.c2); }

  // ================================================================ 錯誤值
  class XErr { constructor(code) { this.code = code; } toString() { return this.code; } }
  const E = {
    DIV0: new XErr('#DIV/0!'), NAME: new XErr('#NAME?'), VALUE: new XErr('#VALUE!'), REF: new XErr('#REF!'),
    NA: new XErr('#N/A'), NUM: new XErr('#NUM!'), CIRC: new XErr('#循環參照'), NULL: new XErr('#NULL!'),
  };
  const isErr = (v) => v instanceof XErr;

  // ================================================================ 日期（1900 系統序號；只支援 1900/3/1 之後）
  const EPOCH = Date.UTC(1899, 11, 30);
  const DAY = 86400000;
  function dateSerial(y, m, d) { return Math.round((Date.UTC(y, m - 1, d) - EPOCH) / DAY); }
  function serialDate(n) { const t = new Date(EPOCH + Math.floor(n) * DAY); return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate(), w: t.getUTCDay() }; }
  function todaySerial() { const t = new Date(); return dateSerial(t.getFullYear(), t.getMonth() + 1, t.getDate()); }
  function nowSerial() { const t = new Date(); return todaySerial() + (t.getHours() * 3600 + t.getMinutes() * 60 + t.getSeconds()) / 86400; }

  // ================================================================ 輸入文字 → 值（和 Excel 輸入時的判斷相同）
  /** 回傳 { v, nf?, dec? }；公式不在這裡處理 */
  function parseInput(raw) {
    const s = String(raw);
    const t = s.trim();
    if (t === '') return { v: null };
    if (s.startsWith("'")) return { v: s.slice(1), nf: 'text' };
    if (/^(TRUE|FALSE)$/i.test(t)) return { v: /^TRUE$/i.test(t) };
    let m = /^([+-]?)(?:NT)?\$?\s?([\d,]*\.?\d+)\s*(%?)$/i.exec(t);
    if (m && (!m[2].includes(',') || /^\d{1,3}(,\d{3})*(\.\d+)?$/.test(m[2]))) {
      let v = parseFloat(m[2].replace(/,/g, '')) * (m[1] === '-' ? -1 : 1);
      const dec = (m[2].split('.')[1] || '').length;
      if (m[3]) return { v: v / 100, nf: 'percent', dec };
      if (/\$/.test(t)) return { v, nf: 'currency', dec };
      if (m[2].includes(',')) return { v, nf: 'comma', dec };
      return { v };
    }
    m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(t);
    if (m && +m[2] >= 1 && +m[2] <= 12 && +m[3] >= 1 && +m[3] <= 31) return { v: dateSerial(+m[1], +m[2], +m[3]), nf: 'date' };
    m = /^(\d{1,2})\/(\d{1,2})$/.exec(t);
    if (m && +m[1] >= 1 && +m[1] <= 12 && +m[2] >= 1 && +m[2] <= 31) return { v: dateSerial(new Date().getFullYear(), +m[1], +m[2]), nf: 'date' };
    m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(t);
    if (m && +m[1] < 24 && +m[2] < 60) return { v: (+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400, nf: 'time' };
    return { v: s };
  }

  // ================================================================ 數值格式（顯示文字）
  function groupDigits(s) { return s.replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
  function fixed(v, dec, comma) {
    const neg = v < 0;
    let s = Math.abs(v).toFixed(Math.max(0, Math.min(10, dec | 0)));
    if (comma) { const [a, b] = s.split('.'); s = groupDigits(a) + (b ? '.' + b : ''); }
    return (neg ? '-' : '') + s;
  }
  function general(v) {
    if (Number.isInteger(v)) return Math.abs(v) >= 1e11 ? v.toExponential(5).replace('e+', 'E+') : String(v);
    let s = String(parseFloat(v.toPrecision(10)));
    if (/e/.test(s)) s = v.toExponential(4).replace('e', 'E');
    return s;
  }
  const WEEK = ['日', '一', '二', '三', '四', '五', '六'];
  const pad = (n) => String(n).padStart(2, '0');
  /** nf：general number comma currency acct percent date longdate time text；dec 小數位數 */
  function format(v, st) {
    st = st || {};
    if (v == null || v === '') return '';
    if (isErr(v)) return v.code;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v !== 'number') return String(v);
    const nf = st.nf || 'general';
    const dec = st.dec != null ? st.dec : ({ number: 2, currency: 0, acct: 0, comma: 0, percent: 0 }[nf] || 0);
    switch (nf) {
      case 'number': return fixed(v, dec, false);
      case 'comma': return fixed(v, dec, true);
      case 'currency': return (v < 0 ? '-' : '') + '$' + fixed(Math.abs(v), dec, true);
      case 'acct': return '$ ' + fixed(v, dec, true);
      case 'percent': return fixed(v * 100, dec, false) + '%';
      case 'date': { const d = serialDate(v); return d.y + '/' + d.m + '/' + d.d; }
      case 'longdate': { const d = serialDate(v); return d.y + '年' + d.m + '月' + d.d + '日'; }
      case 'weekday': { const d = serialDate(v); return '星期' + WEEK[d.w]; }
      case 'time': { const s = Math.round((v % 1) * 86400); return Math.floor(s / 3600) + ':' + pad(Math.floor(s / 60) % 60); }
      case 'text': return general(v);
      default: return general(v);
    }
  }
  /** TEXT() 函數用的簡單格式字串 */
  function textFormat(v, f) {
    if (typeof v !== 'number') return String(v == null ? '' : v);
    f = String(f);
    if (/[ymd]/i.test(f) && !/0/.test(f)) {
      const d = serialDate(v);
      return f.replace(/yyyy/gi, d.y).replace(/yy/gi, String(d.y).slice(2)).replace(/mm/gi, pad(d.m)).replace(/m/gi, d.m).replace(/dd/gi, pad(d.d)).replace(/d/gi, d.d).replace(/aaa/g, WEEK[d.w]);
    }
    const pct = f.includes('%');
    const val = pct ? v * 100 : v;
    const dec = (f.split('.')[1] || '').replace(/[^0#]/g, '').length;
    let s = fixed(val, dec, f.includes(','));
    const pre = (/^[^#0]*/.exec(f) || [''])[0].replace(/[,%]/g, '');
    return pre + s + (pct ? '%' : '');
  }

  // ================================================================ 解析公式
  function tokenize(src) {
    const out = [];
    let i = 0;
    const s = String(src);
    while (i < s.length) {
      const ch = s[i];
      if (/\s/.test(ch)) { i++; continue; }
      if (ch === '"') {
        let j = i + 1, str = '';
        for (;;) {
          if (j >= s.length) throw E.VALUE;
          if (s[j] === '"') { if (s[j + 1] === '"') { str += '"'; j += 2; continue; } break; }
          str += s[j++];
        }
        out.push({ k: 'str', v: str }); i = j + 1; continue;
      }
      if (ch === "'") {          // '工作表 名稱'!A1
        const j = s.indexOf("'!", i + 1);
        if (j < 0) throw E.REF;
        out.push({ k: 'sheet', v: s.slice(i + 1, j) }); i = j + 2; continue;
      }
      let m = /^(\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+)/.exec(s.slice(i));
      if (m && !/^[A-Za-z]/.test(s.slice(i + m[0].length)) && !(/^\d+:\d+/.test(s.slice(i)))) { out.push({ k: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
      m = /^([^\s!"'(),:;=<>+\-*/^&%{}]+)!/.exec(s.slice(i));
      if (m) { out.push({ k: 'sheet', v: m[1] }); i += m[0].length; continue; }
      m = /^\$?[A-Za-z]{1,3}\$?\d+/.exec(s.slice(i));
      if (m && !/^[A-Za-z0-9_.(\u4e00-\u9fff]/.test(s.slice(i + m[0].length))) { out.push({ k: 'ref', v: m[0] }); i += m[0].length; continue; }
      m = /^\d+:\d+/.exec(s.slice(i));
      if (m) { out.push({ k: 'rowrange', v: m[0] }); i += m[0].length; continue; }
      m = /^[A-Za-z_\u3400-\u9fff\uf900-\ufaff][A-Za-z0-9_.\u3400-\u9fff\uf900-\ufaff]*/.exec(s.slice(i));
      if (m) {
        const after = s.slice(i + m[0].length).trimStart();
        if (after[0] === '(') out.push({ k: 'fn', v: m[0].toUpperCase() });
        else if (/^[A-Za-z]{1,3}$/.test(m[0]) && after[0] === ':') out.push({ k: 'colref', v: m[0] });
        else out.push({ k: 'name', v: m[0] });
        i += m[0].length; continue;
      }
      const two = s.slice(i, i + 2);
      if (two === '<=' || two === '>=' || two === '<>') { out.push({ k: 'op', v: two }); i += 2; continue; }
      if ('+-*/^&=<>%:(),;'.includes(ch)) { out.push({ k: ch === ',' || ch === ';' ? ',' : ch === '(' || ch === ')' ? ch : 'op', v: ch === ';' ? ',' : ch }); i++; continue; }
      throw E.NAME;
    }
    return out;
  }

  /** 回傳語法樹；語法錯誤丟出 Error（訊息是給學員看的中文） */
  function parse(src) {
    let toks;
    try { toks = tokenize(src); } catch (e) { throw new SyntaxError(isErr(e) ? '公式裡有無法辨識的符號或沒有關閉的引號' : String(e.message || e)); }
    let p = 0;
    const peek = () => toks[p];
    const next = () => toks[p++];
    const isOp = (v) => peek() && peek().k === 'op' && peek().v === v;
    function primary() {
      const t = next();
      if (!t) throw new SyntaxError('公式沒有寫完');
      if (t.k === 'num') return { t: 'num', v: t.v };
      if (t.k === 'str') return { t: 'str', v: t.v };
      if (t.k === 'op' && (t.v === '-' || t.v === '+')) { const x = unary(); return t.v === '-' ? { t: 'neg', x } : x; }
      if (t.k === '(') { const x = expr(0); if (!peek() || next().k !== ')') throw new SyntaxError('括號沒有成對：少了右括號 )'); return { t: 'paren', x }; }
      if (t.k === 'sheet') {
        const r = next();
        if (!r || (r.k !== 'ref' && r.k !== 'colref' && r.k !== 'rowrange')) throw new SyntaxError('工作表名稱後面要接儲存格位址');
        return refNode(r, t.v);
      }
      if (t.k === 'ref' || t.k === 'colref' || t.k === 'rowrange') return refNode(t, null);
      if (t.k === 'fn') {
        next(); // (
        const args = [];
        if (peek() && peek().k === ')') { next(); return { t: 'fn', name: t.v, args }; }
        for (;;) {
          if (peek() && (peek().k === ',' || peek().k === ')')) args.push({ t: 'missing' });
          else args.push(expr(0));
          const s = next();
          if (!s) throw new SyntaxError('函數 ' + t.v + ' 的括號沒有關閉：少了右括號 )');
          if (s.k === ')') break;
          if (s.k !== ',') throw new SyntaxError('函數的引數之間要用逗號 , 分開');
        }
        return { t: 'fn', name: t.v, args };
      }
      if (t.k === 'name') {
        if (/^TRUE$/i.test(t.v)) return { t: 'bool', v: true };
        if (/^FALSE$/i.test(t.v)) return { t: 'bool', v: false };
        return { t: 'name', v: t.v };
      }
      if (t.k === ')') throw new SyntaxError('多了一個右括號 )');
      throw new SyntaxError('「' + t.v + '」的位置不對');
    }
    function refNode(t, sheet) {
      let a = t.v;
      if (t.k === 'colref') { if (!isOp(':')) throw new SyntaxError('欄位範圍要寫成 A:A'); next(); const b = next(); a = t.v + ':' + (b ? b.v : ''); return { t: 'range', sheet, a, b: null, whole: true }; }
      if (t.k === 'rowrange') return { t: 'range', sheet, a, whole: true };
      if (isOp(':')) {
        next();
        const b = next();
        if (!b || b.k !== 'ref') throw new SyntaxError('範圍要寫成 A1:B5 的樣子');
        return { t: 'range', sheet, a, b: b.v };
      }
      return { t: 'ref', sheet, a };
    }
    function postfix() { let x = primary(); while (isOp('%')) { next(); x = { t: 'pct', x }; } return x; }
    function unary() { if (isOp('-')) { next(); return { t: 'neg', x: unary() }; } if (isOp('+')) { next(); return unary(); } return postfix(); }
    const BIN = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
    function expr(minP) {
      let left = unary();
      for (;;) {
        const t = peek();
        if (!t || t.k !== 'op' || !BIN[t.v] || BIN[t.v] < minP) break;
        next();
        const pr = BIN[t.v];
        const right = expr(t.v === '^' ? pr : pr + 1);
        left = { t: 'bin', op: t.v, a: left, b: right };
      }
      return left;
    }
    const tree = expr(0);
    if (p < toks.length) {
      const t = toks[p];
      if (t.k === ')') throw new SyntaxError('多了一個右括號 )');
      if (t.k === ',') throw new SyntaxError('逗號只能用在函數的括號裡');
      throw new SyntaxError('公式在「' + t.v + '」附近有問題，可能少了運算符號（+ - * /）');
    }
    return tree;
  }

  // ================================================================ 計算
  /** ctx：{ get(sheet, r, c) → 值, sheet: 目前工作表名稱, names: {名稱: '工作表!$A$1:$B$5'}, hasSheet(n) } */
  function evaluate(tree, ctx) {
    try { return scalar(ev(tree, ctx), ctx); } catch (e) { if (isErr(e)) return e; throw e; }
  }
  function ev(n, ctx) {
    switch (n.t) {
      case 'num': case 'str': case 'bool': return n.v;
      case 'missing': return null;
      case 'paren': return ev(n.x, ctx);
      case 'neg': { const v = num(scalar(ev(n.x, ctx), ctx)); return -v; }
      case 'pct': return num(scalar(ev(n.x, ctx), ctx)) / 100;
      case 'ref': case 'range': return refOf(n, ctx);
      case 'name': {
        const ref = ctx.names && (ctx.names[n.v] || ctx.names[Object.keys(ctx.names).find((k) => k.toLowerCase() === n.v.toLowerCase())]);
        if (!ref) throw E.NAME;
        const i = ref.lastIndexOf('!');
        const sh = i >= 0 ? ref.slice(0, i).replace(/^'|'$/g, '') : ctx.sheet;
        const g = parseRange(ref.slice(i + 1));
        if (!g) throw E.REF;
        return { rng: true, sheet: sh, ...g };
      }
      case 'bin': return binop(n.op, ev(n.a, ctx), ev(n.b, ctx), ctx);
      case 'fn': {
        const f = FN[n.name] || FN[n.name.replace(/^_XLFN\./, '')];
        if (!f) throw E.NAME;
        return f(n.args, ctx);
      }
      default: throw E.VALUE;
    }
  }
  function refOf(n, ctx) {
    const sheet = n.sheet || ctx.sheet;
    if (n.sheet && ctx.hasSheet && !ctx.hasSheet(n.sheet)) throw E.REF;
    const g = parseRange(n.b ? n.a + ':' + n.b : n.a);
    if (!g) throw E.REF;
    return { rng: true, sheet, ...g };
  }
  const isRng = (v) => v && typeof v === 'object' && v.rng;
  /** 範圍取一格（隱含交集：單格範圍才可以） */
  function scalar(v, ctx) {
    if (isRng(v)) {
      if (v.r1 === v.r2 && v.c1 === v.c2) return cellVal(ctx, v.sheet, v.r1, v.c1);
      throw E.VALUE;
    }
    return v;
  }
  function cellVal(ctx, sh, r, c) { const v = ctx.get(sh, r, c); if (isErr(v)) throw v; return v; }
  function num(v) {
    if (isErr(v)) throw v;
    if (v == null || v === '') return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    const p = parseInput(String(v));
    if (typeof p.v === 'number') return p.v;
    throw E.VALUE;
  }
  function str(v) {
    if (isErr(v)) throw v;
    if (v == null) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') return general(v);
    return String(v);
  }
  function bool(v) {
    if (isErr(v)) throw v;
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    if (v == null || v === '') return false;
    if (/^TRUE$/i.test(v)) return true;
    if (/^FALSE$/i.test(v)) return false;
    throw E.VALUE;
  }
  function cmpVals(a, b) {
    const ta = a == null || a === '' ? 'blank' : typeof a, tb = b == null || b === '' ? 'blank' : typeof b;
    if (ta === 'blank' && tb === 'blank') return 0;
    if (ta === 'blank') return cmpVals(tb === 'string' ? '' : tb === 'boolean' ? false : 0, b);
    if (tb === 'blank') return cmpVals(a, ta === 'string' ? '' : ta === 'boolean' ? false : 0);
    const rank = { number: 0, string: 1, boolean: 2 };
    if (ta !== tb) return rank[ta] - rank[tb];
    if (ta === 'string') { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
    return a < b ? -1 : a > b ? 1 : 0;
  }
  function binop(op, a, b, ctx) {
    a = scalar(a, ctx); b = scalar(b, ctx);
    if (isErr(a)) throw a; if (isErr(b)) throw b;
    switch (op) {
      case '+': return num(a) + num(b);
      case '-': return num(a) - num(b);
      case '*': return num(a) * num(b);
      case '/': { const d = num(b); if (d === 0) throw E.DIV0; return num(a) / d; }
      case '^': { const r = Math.pow(num(a), num(b)); if (!isFinite(r)) throw E.NUM; return r; }
      case '&': return str(a) + str(b);
      case '=': return cmpVals(a, b) === 0;
      case '<>': return cmpVals(a, b) !== 0;
      case '<': return cmpVals(a, b) < 0;
      case '>': return cmpVals(a, b) > 0;
      case '<=': return cmpVals(a, b) <= 0;
      case '>=': return cmpVals(a, b) >= 0;
      default: throw E.VALUE;
    }
  }

  // ---------------------------------------------------------------- 函數的工具
  /** 範圍裡的每一格（列優先）：[{v, r, c}] */
  function cells(rg, ctx) {
    const out = [];
    const r2 = Math.min(rg.r2, ctx.maxRow ? ctx.maxRow(rg.sheet) : rg.r2), c2 = Math.min(rg.c2, ctx.maxCol ? ctx.maxCol(rg.sheet) : rg.c2);
    for (let r = rg.r1; r <= r2; r++) for (let c = rg.c1; c <= c2; c++) out.push({ v: ctx.get(rg.sheet, r, c), r, c });
    return out;
  }
  /** SUM 類：範圍裡只算數字（文字、空白、邏輯值略過）；直接寫的引數會轉成數字 */
  function nums(args, ctx, opt) {
    opt = opt || {};
    const out = [];
    for (const a of args) {
      if (a.t === 'missing') continue;
      const v = ev(a, ctx);
      if (isRng(v)) {
        for (const x of cells(v, ctx)) {
          if (isErr(x.v)) throw x.v;
          if (opt.skipSub && ctx.isSubtotal && ctx.isSubtotal(v.sheet, x.r, x.c)) continue;
          if (typeof x.v === 'number') out.push(x.v);
          else if (opt.all && x.v != null && x.v !== '') out.push(typeof x.v === 'boolean' ? (x.v ? 1 : 0) : 0);
        }
      } else if (v != null) out.push(num(v));
    }
    return out;
  }
  function vals(args, ctx) {
    const out = [];
    for (const a of args) {
      if (a.t === 'missing') { out.push(null); continue; }
      const v = ev(a, ctx);
      if (isRng(v)) for (const x of cells(v, ctx)) out.push(x.v); else out.push(v);
    }
    return out;
  }
  const arg = (args, i, ctx, def) => (args[i] && args[i].t !== 'missing' ? scalar(ev(args[i], ctx), ctx) : def);
  const rngArg = (args, i, ctx) => { const v = args[i] ? ev(args[i], ctx) : null; if (!isRng(v)) throw E.VALUE; return v; };
  function need(args, lo, hi) { if (args.length < lo || (hi != null && args.length > hi)) throw E.VALUE; }

  /** COUNTIF 條件：">=60"、"<>男"、"台*"、60 */
  function criteria(c) {
    if (typeof c === 'number' || typeof c === 'boolean') return (v) => v === c;
    c = String(c == null ? '' : c);
    const m = /^(<=|>=|<>|<|>|=)?(.*)$/.exec(c);
    const op = m[1] || '=';
    const rest = m[2];
    const p = rest === '' ? { v: '' } : parseInput(rest);
    if (typeof p.v === 'number') {
      const n = p.v;
      return (v) => {
        if (typeof v !== 'number') return op === '<>';
        return op === '=' ? v === n : op === '<>' ? v !== n : op === '<' ? v < n : op === '>' ? v > n : op === '<=' ? v <= n : v >= n;
      };
    }
    if (rest === '') return op === '=' ? (v) => v == null || v === '' : (v) => !(v == null || v === '');
    const re = new RegExp('^' + rest.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002').replace(/\*/g, '.*').replace(/\?/g, '.').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?') + '$', 'i');
    if (op === '=') return (v) => typeof v === 'string' && re.test(v);
    if (op === '<>') return (v) => !(typeof v === 'string' && re.test(v));
    return (v) => typeof v === 'string' && (op === '<' ? v < rest : op === '>' ? v > rest : op === '<=' ? v <= rest : v >= rest);
  }
  /** SUMIFS 類：成對的（範圍, 條件） */
  function multiMatch(args, start, ctx) {
    const pairs = [];
    for (let i = start; i + 1 < args.length; i += 2) pairs.push([rngArg(args, i, ctx), criteria(arg(args, i + 1, ctx))]);
    if (!pairs.length) throw E.VALUE;
    const h = pairs[0][0].r2 - pairs[0][0].r1, w = pairs[0][0].c2 - pairs[0][0].c1;
    for (const [g] of pairs) if (g.r2 - g.r1 !== h || g.c2 - g.c1 !== w) throw E.VALUE;
    const ok = [];
    for (let dr = 0; dr <= h; dr++) for (let dc = 0; dc <= w; dc++) ok.push(pairs.every(([g, f]) => f(ctx.get(g.sheet, g.r1 + dr, g.c1 + dc))));
    return { ok, h, w };
  }
  function offsetVals(g, h, w, ctx) {
    const out = [];
    for (let dr = 0; dr <= h; dr++) for (let dc = 0; dc <= w; dc++) out.push(ctx.get(g.sheet, g.r1 + dr, g.c1 + dc));
    return out;
  }
  function roundTo(x, d, mode) {
    const f = Math.pow(10, d);
    const y = x * f;
    let r;
    if (mode === 'up') r = y < 0 ? -Math.ceil(-y - 1e-9) : Math.ceil(y - 1e-9);
    else if (mode === 'down') r = y < 0 ? -Math.floor(-y + 1e-9) : Math.floor(y + 1e-9);
    else r = Math.sign(y) * Math.round(Math.abs(y) + 1e-9);
    return r / f;
  }
  function lookupIndex(list, key, approx) {
    if (!approx) {
      const crit = typeof key === 'string' ? criteria(key) : null;
      for (let i = 0; i < list.length; i++) {
        if (crit ? crit(list[i]) : cmpVals(list[i], key) === 0 && list[i] != null) return i;
      }
      return -1;
    }
    let best = -1;
    for (let i = 0; i < list.length; i++) {
      if (list[i] == null || list[i] === '') continue;
      if (typeof list[i] !== typeof key) continue;
      if (cmpVals(list[i], key) <= 0) best = i; else break;
    }
    return best;
  }
  function fullToHalf(s) {
    return String(s).replace(/[\uff01-\uff5e]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0)).replace(/\u3000/g, ' ');
  }

  // ---------------------------------------------------------------- 函數
  const FN = {};
  const sum = (a) => a.reduce((x, y) => x + y, 0);
  FN.SUM = (args, ctx) => sum(nums(args, ctx));
  FN.PRODUCT = (args, ctx) => { const a = nums(args, ctx); return a.length ? a.reduce((x, y) => x * y, 1) : 0; };
  FN.AVERAGE = (args, ctx) => { const a = nums(args, ctx); if (!a.length) throw E.DIV0; return sum(a) / a.length; };
  FN.AVERAGEA = (args, ctx) => { const a = nums(args, ctx, { all: true }); if (!a.length) throw E.DIV0; return sum(a) / a.length; };
  FN.MAX = (args, ctx) => { const a = nums(args, ctx); return a.length ? Math.max(...a) : 0; };
  FN.MIN = (args, ctx) => { const a = nums(args, ctx); return a.length ? Math.min(...a) : 0; };
  FN.MEDIAN = (args, ctx) => { const a = nums(args, ctx).sort((x, y) => x - y); if (!a.length) throw E.NUM; const m = a.length >> 1; return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2; };
  FN.LARGE = (args, ctx) => { need(args, 2, 2); const a = nums([args[0]], ctx).sort((x, y) => y - x); const k = num(arg(args, 1, ctx)); if (k < 1 || k > a.length) throw E.NUM; return a[k - 1]; };
  FN.SMALL = (args, ctx) => { need(args, 2, 2); const a = nums([args[0]], ctx).sort((x, y) => x - y); const k = num(arg(args, 1, ctx)); if (k < 1 || k > a.length) throw E.NUM; return a[k - 1]; };
  FN.STDEV = FN['STDEV.S'] = (args, ctx) => { const a = nums(args, ctx); if (a.length < 2) throw E.DIV0; const m = sum(a) / a.length; return Math.sqrt(sum(a.map((x) => (x - m) ** 2)) / (a.length - 1)); };
  FN.COUNT = (args, ctx) => {
    let n = 0;
    for (const a of args) { if (a.t === 'missing') continue; const v = ev(a, ctx); if (isRng(v)) { for (const x of cells(v, ctx)) if (typeof x.v === 'number') n++; } else { try { num(scalar(v, ctx)); n++; } catch (e) { /* 不是數字 */ } } }
    return n;
  };
  FN.COUNTA = (args, ctx) => vals(args, ctx).filter((v) => v != null && v !== '').length;
  FN.COUNTBLANK = (args, ctx) => vals(args, ctx).filter((v) => v == null || v === '').length;
  FN.COUNTIF = (args, ctx) => { need(args, 2, 2); const g = rngArg(args, 0, ctx); const f = criteria(arg(args, 1, ctx)); return cells(g, ctx).filter((x) => f(x.v)).length; };
  FN.COUNTIFS = (args, ctx) => multiMatch(args, 0, ctx).ok.filter(Boolean).length;
  FN.SUMIF = (args, ctx) => {
    need(args, 2, 3);
    const g = rngArg(args, 0, ctx); const f = criteria(arg(args, 1, ctx));
    const s = args[2] ? rngArg(args, 2, ctx) : g;
    let t = 0;
    for (let dr = 0; dr <= g.r2 - g.r1; dr++) for (let dc = 0; dc <= g.c2 - g.c1; dc++) {
      if (f(ctx.get(g.sheet, g.r1 + dr, g.c1 + dc))) { const v = ctx.get(s.sheet, s.r1 + dr, s.c1 + dc); if (typeof v === 'number') t += v; }
    }
    return t;
  };
  FN.SUMIFS = (args, ctx) => { const s = rngArg(args, 0, ctx); const m = multiMatch(args, 1, ctx); const v = offsetVals(s, m.h, m.w, ctx); return v.reduce((t, x, i) => t + (m.ok[i] && typeof x === 'number' ? x : 0), 0); };
  FN.AVERAGEIF = (args, ctx) => {
    need(args, 2, 3);
    const g = rngArg(args, 0, ctx); const f = criteria(arg(args, 1, ctx)); const s = args[2] ? rngArg(args, 2, ctx) : g;
    const a = [];
    for (let dr = 0; dr <= g.r2 - g.r1; dr++) for (let dc = 0; dc <= g.c2 - g.c1; dc++) if (f(ctx.get(g.sheet, g.r1 + dr, g.c1 + dc))) { const v = ctx.get(s.sheet, s.r1 + dr, s.c1 + dc); if (typeof v === 'number') a.push(v); }
    if (!a.length) throw E.DIV0;
    return sum(a) / a.length;
  };
  FN.AVERAGEIFS = (args, ctx) => { const s = rngArg(args, 0, ctx); const m = multiMatch(args, 1, ctx); const a = offsetVals(s, m.h, m.w, ctx).filter((x, i) => m.ok[i] && typeof x === 'number'); if (!a.length) throw E.DIV0; return sum(a) / a.length; };
  FN.MAXIFS = (args, ctx) => { const s = rngArg(args, 0, ctx); const m = multiMatch(args, 1, ctx); const a = offsetVals(s, m.h, m.w, ctx).filter((x, i) => m.ok[i] && typeof x === 'number'); return a.length ? Math.max(...a) : 0; };
  FN.MINIFS = (args, ctx) => { const s = rngArg(args, 0, ctx); const m = multiMatch(args, 1, ctx); const a = offsetVals(s, m.h, m.w, ctx).filter((x, i) => m.ok[i] && typeof x === 'number'); return a.length ? Math.min(...a) : 0; };
  FN.SUMPRODUCT = (args, ctx) => {
    const gs = args.map((a, i) => rngArg(args, i, ctx));
    const h = gs[0].r2 - gs[0].r1, w = gs[0].c2 - gs[0].c1;
    for (const g of gs) if (g.r2 - g.r1 !== h || g.c2 - g.c1 !== w) throw E.VALUE;
    let t = 0;
    for (let dr = 0; dr <= h; dr++) for (let dc = 0; dc <= w; dc++) t += gs.reduce((p, g) => { const v = ctx.get(g.sheet, g.r1 + dr, g.c1 + dc); return p * (typeof v === 'number' ? v : 0); }, 1);
    return t;
  };
  FN.SUBTOTAL = (args, ctx) => {
    const k = num(arg(args, 0, ctx)) % 100;
    const a = nums(args.slice(1), ctx, { skipSub: true });
    switch (k) {
      case 1: if (!a.length) throw E.DIV0; return sum(a) / a.length;
      case 2: return a.length;
      case 3: return vals(args.slice(1), ctx).filter((v) => v != null && v !== '').length;
      case 4: return a.length ? Math.max(...a) : 0;
      case 5: return a.length ? Math.min(...a) : 0;
      case 9: return sum(a);
      default: throw E.VALUE;
    }
  };
  FN.ROUND = (args, ctx) => { need(args, 1, 2); return roundTo(num(arg(args, 0, ctx)), num(arg(args, 1, ctx, 0)), 'half'); };
  FN.ROUNDUP = (args, ctx) => { need(args, 1, 2); return roundTo(num(arg(args, 0, ctx)), num(arg(args, 1, ctx, 0)), 'up'); };
  FN.ROUNDDOWN = (args, ctx) => { need(args, 1, 2); return roundTo(num(arg(args, 0, ctx)), num(arg(args, 1, ctx, 0)), 'down'); };
  FN.INT = (args, ctx) => Math.floor(num(arg(args, 0, ctx)));
  FN.TRUNC = (args, ctx) => roundTo(num(arg(args, 0, ctx)), num(arg(args, 1, ctx, 0)), 'down');
  FN.ABS = (args, ctx) => Math.abs(num(arg(args, 0, ctx)));
  FN.SQRT = (args, ctx) => { const v = num(arg(args, 0, ctx)); if (v < 0) throw E.NUM; return Math.sqrt(v); };
  FN.POWER = (args, ctx) => Math.pow(num(arg(args, 0, ctx)), num(arg(args, 1, ctx)));
  FN.MOD = (args, ctx) => { const a = num(arg(args, 0, ctx)), b = num(arg(args, 1, ctx)); if (b === 0) throw E.DIV0; return a - b * Math.floor(a / b); };
  FN.PI = () => Math.PI;
  FN.RANK = FN['RANK.EQ'] = (args, ctx) => {
    need(args, 2, 3);
    const v = num(arg(args, 0, ctx));
    const list = nums([args[1]], ctx);
    const asc = num(arg(args, 2, ctx, 0)) !== 0;
    if (!list.includes(v)) throw E.NA;
    return 1 + list.filter((x) => (asc ? x < v : x > v)).length;
  };
  FN.IF = (args, ctx) => { need(args, 1, 3); const c = bool(arg(args, 0, ctx)); return c ? arg(args, 1, ctx, true) : (args.length > 2 ? arg(args, 2, ctx, false) : false); };
  FN.IFS = (args, ctx) => { for (let i = 0; i + 1 < args.length; i += 2) if (bool(arg(args, i, ctx))) return arg(args, i + 1, ctx); throw E.NA; };
  FN.AND = (args, ctx) => { const v = vals(args, ctx).filter((x) => x != null && x !== '' && typeof x !== 'string'); if (!v.length) throw E.VALUE; return v.every(bool); };
  FN.OR = (args, ctx) => { const v = vals(args, ctx).filter((x) => x != null && x !== '' && typeof x !== 'string'); if (!v.length) throw E.VALUE; return v.some(bool); };
  FN.NOT = (args, ctx) => !bool(arg(args, 0, ctx));
  FN.IFERROR = (args, ctx) => { need(args, 2, 2); try { const v = arg(args, 0, ctx); if (isErr(v)) throw v; return v; } catch (e) { if (isErr(e)) return arg(args, 1, ctx); throw e; } };
  FN.ISERROR = (args, ctx) => { try { return isErr(arg(args, 0, ctx)); } catch (e) { if (isErr(e)) return true; throw e; } };
  FN.ISBLANK = (args, ctx) => { const v = arg(args, 0, ctx); return v == null || v === ''; };
  FN.ISNUMBER = (args, ctx) => { try { return typeof arg(args, 0, ctx) === 'number'; } catch (e) { if (isErr(e)) return false; throw e; } };
  FN.ISTEXT = (args, ctx) => { try { return typeof arg(args, 0, ctx) === 'string'; } catch (e) { if (isErr(e)) return false; throw e; } };
  FN.VLOOKUP = (args, ctx) => {
    need(args, 3, 4);
    const key = arg(args, 0, ctx); const g = rngArg(args, 1, ctx); const col = num(arg(args, 2, ctx));
    const approx = args.length < 4 ? true : bool(arg(args, 3, ctx, true));
    if (col < 1) throw E.VALUE;
    if (col > g.c2 - g.c1 + 1) throw E.REF;
    const keys = [];
    for (let r = g.r1; r <= Math.min(g.r2, ctx.maxRow ? ctx.maxRow(g.sheet) : g.r2); r++) keys.push(ctx.get(g.sheet, r, g.c1));
    const i = lookupIndex(keys, key, approx);
    if (i < 0) throw E.NA;
    return ctx.get(g.sheet, g.r1 + i, g.c1 + col - 1);
  };
  FN.HLOOKUP = (args, ctx) => {
    need(args, 3, 4);
    const key = arg(args, 0, ctx); const g = rngArg(args, 1, ctx); const row = num(arg(args, 2, ctx));
    const approx = args.length < 4 ? true : bool(arg(args, 3, ctx, true));
    if (row > g.r2 - g.r1 + 1) throw E.REF;
    const keys = [];
    for (let c = g.c1; c <= g.c2; c++) keys.push(ctx.get(g.sheet, g.r1, c));
    const i = lookupIndex(keys, key, approx);
    if (i < 0) throw E.NA;
    return ctx.get(g.sheet, g.r1 + row - 1, g.c1 + i);
  };
  FN.XLOOKUP = (args, ctx) => {
    need(args, 3, 4);
    const key = arg(args, 0, ctx); const a = cells(rngArg(args, 1, ctx), ctx); const b = cells(rngArg(args, 2, ctx), ctx);
    const i = lookupIndex(a.map((x) => x.v), key, false);
    if (i < 0) { if (args.length > 3) return arg(args, 3, ctx); throw E.NA; }
    return b[i] ? b[i].v : E.NA;
  };
  FN.MATCH = (args, ctx) => {
    need(args, 2, 3);
    const key = arg(args, 0, ctx); const list = cells(rngArg(args, 1, ctx), ctx).map((x) => x.v);
    const t = num(arg(args, 2, ctx, 1));
    const i = lookupIndex(list, key, t !== 0);
    if (i < 0) throw E.NA;
    return i + 1;
  };
  FN.INDEX = (args, ctx) => {
    need(args, 2, 3);
    const g = rngArg(args, 0, ctx); let r = num(arg(args, 1, ctx)); let c = num(arg(args, 2, ctx, 1));
    if (g.r1 === g.r2 && args.length === 2) { c = r; r = 1; }
    if (r < 1 || c < 1 || r > g.r2 - g.r1 + 1 || c > g.c2 - g.c1 + 1) throw E.REF;
    return ctx.get(g.sheet, g.r1 + r - 1, g.c1 + c - 1);
  };
  FN.CHOOSE = (args, ctx) => { const i = num(arg(args, 0, ctx)); if (i < 1 || i >= args.length) throw E.VALUE; return arg(args, i, ctx); };
  // 文字
  FN.LEFT = (args, ctx) => str(arg(args, 0, ctx)).slice(0, num(arg(args, 1, ctx, 1)));
  FN.RIGHT = (args, ctx) => { const s = str(arg(args, 0, ctx)); const n = num(arg(args, 1, ctx, 1)); return n <= 0 ? '' : s.slice(-n); };
  FN.MID = (args, ctx) => { need(args, 3, 3); const s = str(arg(args, 0, ctx)); const a = num(arg(args, 1, ctx)); if (a < 1) throw E.VALUE; return s.substr(a - 1, num(arg(args, 2, ctx))); };
  FN.LEN = (args, ctx) => str(arg(args, 0, ctx)).length;
  FN.UPPER = (args, ctx) => str(arg(args, 0, ctx)).toUpperCase();
  FN.LOWER = (args, ctx) => str(arg(args, 0, ctx)).toLowerCase();
  FN.PROPER = (args, ctx) => str(arg(args, 0, ctx)).toLowerCase().replace(/(^|[^a-z])([a-z])/g, (m, a, b) => a + b.toUpperCase());
  FN.TRIM = (args, ctx) => str(arg(args, 0, ctx)).trim().replace(/ +/g, ' ');
  FN.CONCAT = FN.CONCATENATE = (args, ctx) => vals(args, ctx).map(str).join('');
  FN.TEXTJOIN = (args, ctx) => { const d = str(arg(args, 0, ctx)); const skip = bool(arg(args, 1, ctx, true)); return vals(args.slice(2), ctx).map(str).filter((s) => !skip || s !== '').join(d); };
  FN.REPT = (args, ctx) => str(arg(args, 0, ctx)).repeat(Math.max(0, num(arg(args, 1, ctx))));
  FN.SUBSTITUTE = (args, ctx) => str(arg(args, 0, ctx)).split(str(arg(args, 1, ctx))).join(str(arg(args, 2, ctx)));
  FN.REPLACE = (args, ctx) => { const s = str(arg(args, 0, ctx)); const a = num(arg(args, 1, ctx)) - 1; return s.slice(0, a) + str(arg(args, 3, ctx)) + s.slice(a + num(arg(args, 2, ctx))); };
  FN.FIND = (args, ctx) => { const i = str(arg(args, 1, ctx)).indexOf(str(arg(args, 0, ctx)), num(arg(args, 2, ctx, 1)) - 1); if (i < 0) throw E.VALUE; return i + 1; };
  FN.SEARCH = (args, ctx) => { const i = str(arg(args, 1, ctx)).toLowerCase().indexOf(str(arg(args, 0, ctx)).toLowerCase(), num(arg(args, 2, ctx, 1)) - 1); if (i < 0) throw E.VALUE; return i + 1; };
  FN.VALUE = (args, ctx) => num(str(arg(args, 0, ctx)));
  FN.TEXT = (args, ctx) => textFormat(arg(args, 0, ctx), str(arg(args, 1, ctx)));
  FN.ASC = (args, ctx) => fullToHalf(str(arg(args, 0, ctx)));
  FN.EXACT = (args, ctx) => str(arg(args, 0, ctx)) === str(arg(args, 1, ctx));
  // 日期
  FN.TODAY = () => todaySerial();
  FN.NOW = () => nowSerial();
  FN.DATE = (args, ctx) => { need(args, 3, 3); const y = num(arg(args, 0, ctx)), m = num(arg(args, 1, ctx)), d = num(arg(args, 2, ctx)); return Math.round((Date.UTC(y, m - 1, d) - EPOCH) / DAY); };
  FN.YEAR = (args, ctx) => serialDate(num(arg(args, 0, ctx))).y;
  FN.MONTH = (args, ctx) => serialDate(num(arg(args, 0, ctx))).m;
  FN.DAY = (args, ctx) => serialDate(num(arg(args, 0, ctx))).d;
  FN.WEEKDAY = (args, ctx) => { const w = serialDate(num(arg(args, 0, ctx))).w; const t = num(arg(args, 1, ctx, 1)); return t === 2 ? (w === 0 ? 7 : w) : t === 3 ? (w + 6) % 7 : w + 1; };
  FN.HOUR = (args, ctx) => Math.floor((num(arg(args, 0, ctx)) % 1) * 24 + 1e-9);
  FN.MINUTE = (args, ctx) => Math.floor(((num(arg(args, 0, ctx)) % 1) * 1440 + 1e-9)) % 60;
  FN.EOMONTH = (args, ctx) => { const d = serialDate(num(arg(args, 0, ctx))); const m = num(arg(args, 1, ctx)); return Math.round((Date.UTC(d.y, d.m + m, 0) - EPOCH) / DAY); };
  FN.EDATE = (args, ctx) => { const d = serialDate(num(arg(args, 0, ctx))); const m = num(arg(args, 1, ctx)); const last = new Date(Date.UTC(d.y, d.m + m, 0)).getUTCDate(); return Math.round((Date.UTC(d.y, d.m - 1 + m, Math.min(d.d, last)) - EPOCH) / DAY); };
  FN.DATEDIF = (args, ctx) => {
    need(args, 3, 3);
    const a = num(arg(args, 0, ctx)), b = num(arg(args, 1, ctx)); const u = str(arg(args, 2, ctx)).toUpperCase();
    if (b < a) throw E.NUM;
    const x = serialDate(a), y = serialDate(b);
    let months = (y.y - x.y) * 12 + (y.m - x.m); if (y.d < x.d) months--;
    switch (u) {
      case 'Y': return Math.floor(months / 12);
      case 'M': return months;
      case 'D': return Math.floor(b) - Math.floor(a);
      case 'YM': return months % 12;
      case 'MD': { let d = y.d - x.d; if (d < 0) d += new Date(Date.UTC(y.y, y.m - 1, 0)).getUTCDate(); return d; }
      case 'YD': { let s = dateSerial(y.y, x.m, x.d); if (s > b) s = dateSerial(y.y - 1, x.m, x.d); return Math.floor(b) - s; }
      default: throw E.NUM;
    }
  };
  // 財務
  FN.PMT = (args, ctx) => {
    need(args, 3, 5);
    const r = num(arg(args, 0, ctx)), n = num(arg(args, 1, ctx)), pv = num(arg(args, 2, ctx)), fv = num(arg(args, 3, ctx, 0)), t = num(arg(args, 4, ctx, 0));
    if (n === 0) throw E.NUM;
    if (r === 0) return -(pv + fv) / n;
    const q = Math.pow(1 + r, n);
    return -(r * (pv * q + fv)) / ((1 + r * t) * (q - 1));
  };
  FN.FV = (args, ctx) => {
    const r = num(arg(args, 0, ctx)), n = num(arg(args, 1, ctx)), p = num(arg(args, 2, ctx)), pv = num(arg(args, 3, ctx, 0)), t = num(arg(args, 4, ctx, 0));
    if (r === 0) return -(pv + p * n);
    const q = Math.pow(1 + r, n);
    return -(pv * q + p * (1 + r * t) * (q - 1) / r);
  };

  /** 公式裡用到的函數名稱（大寫） */
  function functionsIn(f) {
    const out = [];
    try { (function walk(n) { if (!n) return; if (n.t === 'fn') { out.push(n.name); n.args.forEach(walk); } else { walk(n.x); walk(n.a); walk(n.b); } })(parse(f)); } catch (e) { /* 語法錯誤 */ }
    return out;
  }
  /** 公式裡的儲存格參照（給錯誤分析用）：[{ sheet, text, abs }] */
  function refsIn(f) {
    const out = [];
    try {
      (function walk(n) {
        if (!n) return;
        if (n.t === 'ref' || n.t === 'range') out.push({ sheet: n.sheet, text: n.b ? n.a + ':' + n.b : n.a });
        if (n.t === 'fn') n.args.forEach(walk); else { walk(n.x); walk(n.a); walk(n.b); }
      })(parse(f));
    } catch (e) { /* 語法錯誤 */ }
    return out;
  }

  /** 平移公式裡的相對參照（複製公式、填滿）：dr 列、dc 欄 */
  function shiftFormula(f, dr, dc) {
    return replaceRefs(f, (col, colAbs, row, rowAbs) => {
      const c = colAbs ? colNum(col) : colNum(col) + dc;
      const r = rowAbs ? row : row + dr;
      if (c < 1 || r < 1) return '#REF!';
      return (colAbs ? '$' : '') + colName(c) + (rowAbs ? '$' : '') + r;
    });
  }
  /** 插入／刪除列欄時調整參照：kind 'row'|'col'，at 位置，n 數量（負數＝刪除） */
  function adjustFormula(f, kind, at, n, sameSheet) {
    return replaceRefs(f, (col, colAbs, row, rowAbs, sheet) => {
      if (!sameSheet(sheet)) return null;
      let c = colNum(col), r = row;
      if (kind === 'row') { if (r >= at) { if (n < 0 && r < at - n) return '#REF!'; r += n; } }
      else if (c >= at) { if (n < 0 && c < at - n) return '#REF!'; c += n; }
      return (colAbs ? '$' : '') + colName(c) + (rowAbs ? '$' : '') + r;
    });
  }
  /** 把公式文字裡每個 A1 參照交給 fn 改寫（字串內容不動）；fn 回傳 null 表示不改 */
  function replaceRefs(f, fn) {
    let out = '', i = 0, sheet = null;
    const s = String(f);
    while (i < s.length) {
      const ch = s[i];
      if (ch === '"') { const j = s.indexOf('"', i + 1); const e = j < 0 ? s.length : j + 1; out += s.slice(i, e); i = e; continue; }
      if (ch === "'") { const j = s.indexOf("'!", i + 1); if (j > 0) { sheet = s.slice(i + 1, j); out += s.slice(i, j + 2); i = j + 2; continue; } }
      const prev = s[i - 1] || '';
      const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)/.exec(s.slice(i));
      if (m && !/[A-Za-z0-9_.\u3400-\u9fff]/.test(prev) && !/^[A-Za-z0-9_(\u3400-\u9fff]/.test(s.slice(i + m[0].length))) {
        const r = fn(m[2].toUpperCase(), !!m[1], +m[4], !!m[3], sheet);
        out += r == null ? m[0] : r; i += m[0].length;
        if (s[i] !== ':') sheet = null;
        continue;
      }
      const sm = /^([^\s!"'(),:;=<>+\-*/^&%{}]+)!/.exec(s.slice(i));
      if (sm && !/[A-Za-z0-9_\u3400-\u9fff]/.test(prev)) { sheet = sm[1]; out += sm[0]; i += sm[0].length; continue; }
      if (!/[:$]/.test(ch) && !/[A-Za-z0-9]/.test(ch)) sheet = null;
      out += ch; i++;
    }
    return out;
  }
  /** F4：把游標前的參照在 A1 → $A$1 → A$1 → $A1 → A1 之間切換 */
  function cycleAbs(text) {
    const m = /(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(text);
    if (!m) return text;
    const state = (m[1] ? 2 : 0) + (m[3] ? 1 : 0);
    const nx = { 0: ['$', '$'], 3: ['', '$'], 1: ['$', ''], 2: ['', ''] }[state];
    return text.slice(0, m.index) + nx[0] + m[2].toUpperCase() + nx[1] + m[4];
  }

  global.XLCalc = {
    colNum, colName, addr, parseAddr, parseRange, rangeStr, XErr, E, isErr,
    dateSerial, serialDate, todaySerial, parseInput, format, textFormat, general,
    parse, evaluate, criteria, cmpVals, functionsIn, refsIn, shiftFormula, adjustFormula, replaceRefs, cycleAbs,
    FUNCTIONS: Object.keys(FN).sort(), fullToHalf,
  };
})(typeof window !== 'undefined' ? window : globalThis);
