/* 虛擬 Excel 的活頁簿模型：儲存格、重新計算、格式、插入刪除列欄、複製貼上、自動填滿、排序、篩選、
 * 設定格式化條件、資料驗證、樞紐分析表、小計、目標搜尋、圖表資料。和畫面無關（node 也能跑）。
 *
 * 活頁簿 wb = { sheets: [工作表], active, names: {名稱: "工作表!$A$1:$B$5"}, pivots: [], macros: {} }
 * 工作表 = { name, tab, cells: { A1: { v, f?, s? } }, cw: {A: 寬}, rh: {3: 高}, hc: {C: true}, hr: {4: true},
 *            merges: ['A1:D1'], cf: [規則], dv: [規則], notes: {B3: '文字'}, freeze: 'B2'|null,
 *            af: { range, crit: { 欄號: {vals:[…]} | {op, v1} } } | null, tables: [], charts: [], sub: null,
 *            protect: null|{pw}, print: {orient, margins, fit, header, footer}, zoom: 100 } */
(function (global) {
  'use strict';
  const X = global.XLCalc;
  const { colNum, colName, addr, parseAddr, parseRange, rangeStr } = X;
  const M = {};
  const clone = (o) => JSON.parse(JSON.stringify(o));
  M.clone = clone;

  M.newSheet = (name) => ({ name, tab: null, cells: {}, cw: {}, rh: {}, hc: {}, hr: {}, merges: [], cf: [], dv: [], notes: {}, freeze: null, af: null, tables: [], charts: [], sub: null, protect: null, print: { orient: 'portrait', margins: 'normal', fit: 'none', header: '', footer: '' }, zoom: 100, grid: true });
  M.newBook = () => ({ sheets: [M.newSheet('工作表1')], active: 0, names: {}, pivots: [], macros: {} });
  M.sheet = (wb, name) => (name == null ? wb.sheets[wb.active] : wb.sheets.find((s) => s.name === name));
  M.cur = (wb) => wb.sheets[wb.active];

  // ================================================================ 儲存格與計算
  const parseCache = new Map();
  function tree(f) {
    let t = parseCache.get(f);
    if (t === undefined) { try { t = X.parse(f); } catch (e) { t = { syntax: e.message }; } if (parseCache.size > 4000) parseCache.clear(); parseCache.set(f, t); }
    return t;
  }
  M.syntaxError = (f) => { const t = tree(f); return t && t.syntax ? t.syntax : ''; };

  /** 重新計算整本活頁簿的公式 */
  M.recalc = function (wb) {
    const state = new Map();     // key → 1 計算中、2 完成
    const sheets = {};
    for (const s of wb.sheets) sheets[s.name] = s;
    const ctx = {
      sheet: null, names: wb.names,
      hasSheet: (n) => !!sheets[n],
      get: (sh, r, c) => value(sh, r, c),
      maxRow: (sh) => M.maxRow(sheets[sh]), maxCol: (sh) => M.maxCol(sheets[sh]),
      isSubtotal: (sh, r, c) => { const x = sheets[sh] && sheets[sh].cells[addr(r, c)]; return !!(x && x.f && /^\s*SUBTOTAL\s*\(/i.test(x.f)); },
    };
    function value(shName, r, c) {
      const s = sheets[shName];
      if (!s) return X.E.REF;
      const a = addr(r, c);
      const cell = s.cells[a];
      if (!cell) return null;
      if (!cell.f) return cell.v === undefined ? null : cell.v;
      const key = shName + '!' + a;
      const st = state.get(key);
      if (st === 2) return cell.v;
      if (st === 1) return X.E.CIRC;
      state.set(key, 1);
      const t = tree(cell.f);
      let v;
      if (t.syntax) v = X.E.NAME;
      else { const prev = ctx.sheet; ctx.sheet = shName; v = X.evaluate(t, ctx); ctx.sheet = prev; }
      if (v && typeof v === 'object' && v.rng) v = X.E.VALUE;
      if (typeof v === 'number' && !isFinite(v)) v = X.E.NUM;
      if (typeof v === 'number') v = parseFloat(v.toPrecision(15));
      cell.v = v;
      state.set(key, 2);
      return v;
    }
    for (const s of wb.sheets) for (const a of Object.keys(s.cells)) { const p = parseAddr(a); if (s.cells[a].f) value(s.name, p.r, p.c); }
    for (const s of wb.sheets) M.applyFilter(s);
  };

  /** 用目前的值算一個公式（題目檢查用：期望答案＝依資料算出來的值） */
  M.evalIn = function (wb, shName, f) {
    const sheets = {};
    for (const s of wb.sheets) sheets[s.name] = s;
    const t = tree(String(f).replace(/^=/, ''));
    if (t.syntax) return X.E.NAME;
    const ctx = {
      sheet: shName, names: wb.names, hasSheet: (n) => !!sheets[n],
      get: (sh, r, c) => { const s = sheets[sh]; if (!s) return X.E.REF; const cell = s.cells[addr(r, c)]; return cell && cell.v !== undefined ? cell.v : null; },
      maxRow: (sh) => M.maxRow(sheets[sh]), maxCol: (sh) => M.maxCol(sheets[sh]), isSubtotal: () => false,
    };
    let v = X.evaluate(t, ctx);
    if (typeof v === 'number') v = parseFloat(v.toPrecision(15));
    return v;
  };
  M.cell = (s, a) => s.cells[String(a).replace(/\$/g, '').toUpperCase()] || null;
  M.val = (s, a) => { const c = M.cell(s, a); return c ? (c.v === undefined ? null : c.v) : null; };
  M.style = (s, a) => (M.cell(s, a) || {}).s || {};
  /** 儲存格在編輯列顯示的文字 */
  M.inputText = function (s, a) {
    const c = M.cell(s, a);
    if (!c) return '';
    if (c.f) return '=' + c.f;
    const v = c.v, st = c.s || {};
    if (v == null) return '';
    if (typeof v === 'number') {
      if (st.nf === 'date' || st.nf === 'longdate' || st.nf === 'weekday') { const d = X.serialDate(v); return d.y + '/' + d.m + '/' + d.d; }
      if (st.nf === 'percent') return X.general(parseFloat((v * 100).toPrecision(12))) + '%';
      if (st.nf === 'time') return X.format(v, st);
      return X.general(v);
    }
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (X.isErr(v)) return v.code;
    return String(v);
  };
  M.display = (s, a) => { const c = M.cell(s, a); return c ? X.format(c.v, c.s) : ''; };

  /** 在儲存格輸入（和打字＋Enter 一樣）。回傳 { ok, error? } */
  M.setInput = function (wb, s, a, raw) {
    a = a.toUpperCase();
    const old = s.cells[a] || {};
    const st = Object.assign({}, old.s || {});
    raw = String(raw == null ? '' : raw);
    if (raw === '') { if (Object.keys(st).length) s.cells[a] = { v: null, s: st }; else delete s.cells[a]; return { ok: true }; }
    if (raw[0] === '=' && raw.length > 1 && st.nf !== 'text') {
      let f = raw.slice(1);
      const err = M.syntaxError(f);
      if (err) return { ok: false, error: err };
      f = normalizeFormula(f);
      s.cells[a] = { f, v: null, s: st };
      return { ok: true };
    }
    if (st.nf === 'text') { s.cells[a] = { v: raw, s: st }; return { ok: true }; }
    const p = X.parseInput(raw);
    if (p.nf && (!st.nf || st.nf === 'general')) { st.nf = p.nf; if (p.dec) st.dec = p.dec; }
    s.cells[a] = { v: p.v, s: st };
    if (!Object.keys(st).length) delete s.cells[a].s;
    return { ok: true };
  };
  /** 函數名稱轉大寫、參照轉大寫（和 Excel 一樣） */
  function normalizeFormula(f) {
    let out = '', i = 0;
    while (i < f.length) {
      if (f[i] === '"') { const j = f.indexOf('"', i + 1); const e = j < 0 ? f.length : j + 1; out += f.slice(i, e); i = e; continue; }
      const m = /^[A-Za-z_][A-Za-z0-9_.]*/.exec(f.slice(i));
      if (m && !/[A-Za-z0-9_㐀-鿿]/.test(f[i - 1] || '')) {
        const after = f.slice(i + m[0].length).trimStart();
        if (after[0] === '(' || /^\$?[A-Za-z]{1,3}\$?\d+$/.test(m[0]) || /^[A-Za-z]{1,3}$/.test(m[0]) && after[0] === ':' || /^(true|false)$/i.test(m[0])) out += m[0].toUpperCase();
        else out += m[0];
        i += m[0].length; continue;
      }
      if (f[i] === '$') { out += '$'; i++; continue; }
      const r = /^\$?[a-z]{1,3}\$?\d+/i.exec(f.slice(i));
      if (r) { out += r[0].toUpperCase(); i += r[0].length; continue; }
      out += f[i]; i++;
    }
    return out;
  }
  M.normalizeFormula = normalizeFormula;

  M.setStyle = function (s, range, patch) {
    eachCell(range, (r, c) => {
      const a = addr(r, c);
      const cell = s.cells[a] || (s.cells[a] = { v: null });
      const st = Object.assign({}, cell.s || {});
      for (const k of Object.keys(patch)) { if (patch[k] === undefined || patch[k] === null) delete st[k]; else st[k] = patch[k]; }
      cell.s = st;
    });
  };
  M.clearRange = function (s, range, what) {
    eachCell(range, (r, c) => {
      const a = addr(r, c);
      const cell = s.cells[a];
      if (!cell) return;
      if (what === 'formats') { delete cell.s; if (cell.v == null && !cell.f) delete s.cells[a]; }
      else if (what === 'all') { delete s.cells[a]; delete s.notes[a]; }
      else { delete cell.f; cell.v = null; if (!cell.s || !Object.keys(cell.s).length) delete s.cells[a]; }
    });
  };
  function eachCell(range, fn) { const g = typeof range === 'string' ? parseRange(range) : range; if (!g) return; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c); }
  M.eachCell = eachCell;

  M.maxRow = (s) => { let m = 0; if (!s) return 0; for (const a of Object.keys(s.cells)) { const p = parseAddr(a); if (p.r > m && (s.cells[a].v != null || s.cells[a].f)) m = p.r; } return m; };
  M.maxCol = (s) => { let m = 0; if (!s) return 0; for (const a of Object.keys(s.cells)) { const p = parseAddr(a); if (p.c > m && (s.cells[a].v != null || s.cells[a].f)) m = p.c; } return m; };
  const filled = (s, r, c) => { const x = s.cells[addr(r, c)]; return !!(x && (x.f || (x.v != null && x.v !== ''))); };
  /** 目前區域（Ctrl+A 第一次、排序、篩選、圖表用）：從一格往外擴到被空白列欄包圍 */
  M.region = function (s, r, c) {
    let g = { r1: r, c1: c, r2: r, c2: c };
    if (!filled(s, r, c)) {
      const near = [[r - 1, c], [r + 1, c], [r, c - 1], [r, c + 1]].find(([y, x]) => y > 0 && x > 0 && filled(s, y, x));
      if (!near) return g;
      g = { r1: near[0], c1: near[1], r2: near[0], c2: near[1] };
    }
    for (let changed = true; changed;) {
      changed = false;
      const rowHas = (y) => { for (let x = Math.max(1, g.c1 - 1); x <= g.c2 + 1; x++) if (filled(s, y, x)) return true; return false; };
      const colHas = (x) => { for (let y = Math.max(1, g.r1 - 1); y <= g.r2 + 1; y++) if (filled(s, y, x)) return true; return false; };
      if (g.r1 > 1 && rowHas(g.r1 - 1)) { g.r1--; changed = true; }
      if (rowHas(g.r2 + 1)) { g.r2++; changed = true; }
      if (g.c1 > 1 && colHas(g.c1 - 1)) { g.c1--; changed = true; }
      if (colHas(g.c2 + 1)) { g.c2++; changed = true; }
    }
    return g;
  };
  /** 第一列是不是標題（文字，下面是數字） */
  M.hasHeader = function (s, g) {
    if (g.r2 <= g.r1) return false;
    let txt = 0, numBelow = 0;
    for (let c = g.c1; c <= g.c2; c++) { const v = M.val(s, addr(g.r1, c)); if (typeof v === 'string') txt++; const w = M.val(s, addr(g.r1 + 1, c)); if (typeof w === 'number') numBelow++; }
    return txt > 0 && (txt === g.c2 - g.c1 + 1 || numBelow > 0);
  };

  // ================================================================ 插入、刪除列欄
  function moveCells(s, kind, at, n) {
    const out = {}, notes = {};
    for (const a of Object.keys(s.cells)) {
      const p = parseAddr(a);
      const k = kind === 'row' ? p.r : p.c;
      if (n < 0 && k >= at && k < at - n) continue;
      const nk = k >= at ? k + n : k;
      out[kind === 'row' ? addr(nk, p.c) : addr(p.r, nk)] = s.cells[a];
    }
    for (const a of Object.keys(s.notes)) {
      const p = parseAddr(a); const k = kind === 'row' ? p.r : p.c;
      if (n < 0 && k >= at && k < at - n) continue;
      const nk = k >= at ? k + n : k;
      notes[kind === 'row' ? addr(nk, p.c) : addr(p.r, nk)] = s.notes[a];
    }
    s.cells = out; s.notes = notes;
    const shiftMap = (obj, key) => { const o = {}; for (const k of Object.keys(obj)) { const kk = key === 'col' ? colNum(k) : +k; if (n < 0 && kk >= at && kk < at - n) continue; const nk = kk >= at ? kk + n : kk; o[key === 'col' ? colName(nk) : nk] = obj[k]; } return o; };
    if (kind === 'row') { s.rh = shiftMap(s.rh, 'row'); s.hr = shiftMap(s.hr, 'row'); } else { s.cw = shiftMap(s.cw, 'col'); s.hc = shiftMap(s.hc, 'col'); }
    const adjR = (rs) => { const g = parseRange(rs); if (!g) return rs; const f = (x) => (x >= at ? Math.max(at, x + n) : x); if (kind === 'row') { g.r1 = f(g.r1); g.r2 = Math.max(g.r1, f(g.r2)); } else { g.c1 = f(g.c1); g.c2 = Math.max(g.c1, f(g.c2)); } return rangeStr(g); };
    s.merges = s.merges.map(adjR);
    for (const x of s.cf) x.range = adjR(x.range);
    for (const x of s.dv) x.range = adjR(x.range);
    for (const x of s.tables) x.range = adjR(x.range);
    for (const x of s.charts) x.src = adjR(x.src);
    if (s.af) s.af.range = adjR(s.af.range);
  }
  /** kind 'row'|'col'，at 第幾列／欄（1 起算），n 正數插入、負數刪除 */
  M.shift = function (wb, s, kind, at, n) {
    moveCells(s, kind, at, n);
    for (const sh of wb.sheets) {
      for (const a of Object.keys(sh.cells)) {
        const c = sh.cells[a];
        if (c.f) c.f = X.adjustFormula(c.f, kind, at, n, (name) => (name ? name === s.name : sh === s));
      }
    }
    for (const k of Object.keys(wb.names)) {
      const ref = wb.names[k]; const i = ref.lastIndexOf('!');
      if (ref.slice(0, i).replace(/^'|'$/g, '') === s.name) wb.names[k] = ref.slice(0, i + 1) + X.adjustFormula(ref.slice(i + 1), kind, at, n, () => true);
    }
  };

  // ================================================================ 複製、貼上、填滿
  M.copy = function (s, g, cut) {
    const cells = [];
    for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(clone(s.cells[addr(r, c)] || null)); cells.push(row); }
    return { sheet: s.name, g: Object.assign({}, g), cells, cut: !!cut, cw: (() => { const o = {}; for (let c = g.c1; c <= g.c2; c++) if (s.cw[colName(c)]) o[c - g.c1] = s.cw[colName(c)]; return o; })() };
  };
  /** mode：all | values | formulas | formats | transpose | colw */
  M.paste = function (wb, s, clip, r0, c0, mode) {
    mode = mode || 'all';
    const h = clip.cells.length, w = clip.cells[0].length;
    if (clip.cut) {
      const src = M.sheet(wb, clip.sheet);
      if (src) for (let r = clip.g.r1; r <= clip.g.r2; r++) for (let c = clip.g.c1; c <= clip.g.c2; c++) delete src.cells[addr(r, c)];
    }
    for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) {
      const src = clip.cells[i][j];
      const r = mode === 'transpose' ? r0 + j : r0 + i, c = mode === 'transpose' ? c0 + i : c0 + j;
      const a = addr(r, c);
      const old = s.cells[a];
      if (mode === 'colw') { if (clip.cw[j]) s.cw[colName(c)] = clip.cw[j]; continue; }
      if (!src) { if (mode === 'formats') { if (old) delete old.s; } else if (mode !== 'values' || !old) delete s.cells[a]; else { old.v = null; delete old.f; } continue; }
      const dr = r - (clip.g.r1 + i), dc = c - (clip.g.c1 + j);
      if (mode === 'formats') { s.cells[a] = Object.assign(old || { v: null }, { s: clone(src.s || {}) }); continue; }
      if (mode === 'values') { s.cells[a] = { v: src.v, s: (old && old.s) || (src.s && src.s.nf ? { nf: src.s.nf, dec: src.s.dec } : undefined) }; if (!s.cells[a].s) delete s.cells[a].s; continue; }
      const n = clone(src);
      if (n.f && !clip.cut) n.f = X.shiftFormula(n.f, dr, dc);
      if (mode === 'formulas') n.s = old && old.s ? old.s : undefined;
      s.cells[a] = n;
      if (!n.s) delete n.s;
    }
    if (clip.cut) {     // 剪下：其他公式指向原位置的參照跟著搬
      const dr = r0 - clip.g.r1, dc = c0 - clip.g.c1;
      for (const sh of wb.sheets) for (const a of Object.keys(sh.cells)) {
        const cell = sh.cells[a];
        if (!cell.f) continue;
        cell.f = X.replaceRefs(cell.f, (col, ca, row, ra, sheet) => {
          const same = sheet ? sheet === clip.sheet : sh.name === clip.sheet;
          const cc = colNum(col);
          if (!same || row < clip.g.r1 || row > clip.g.r2 || cc < clip.g.c1 || cc > clip.g.c2) return null;
          return (ca ? '$' : '') + colName(cc + dc) + (ra ? '$' : '') + (row + dr);
        });
      }
    }
    return { r1: r0, c1: c0, r2: r0 + (mode === 'transpose' ? w : h) - 1, c2: c0 + (mode === 'transpose' ? h : w) - 1 };
  };

  const SERIES = [
    ['一月', '二月', '三月', '四月', '五月', '六月', '七月', '八月', '九月', '十月', '十一月', '十二月'],
    ['1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月'],
    ['星期一', '星期二', '星期三', '星期四', '星期五', '星期六', '星期日'],
    ['週一', '週二', '週三', '週四', '週五', '週六', '週日'],
    ['第一季', '第二季', '第三季', '第四季'],
    ['甲', '乙', '丙', '丁', '戊', '己', '庚', '辛', '壬', '癸'],
    ['子', '丑', '寅', '卯', '辰', '巳', '午', '未', '申', '酉', '戌', '亥'],
    ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
    ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'],
  ];
  /** 填滿控點：把 src 範圍依規則延伸到 dst（dst 含 src） */
  M.autofill = function (s, src, dst) {
    const down = dst.r2 > src.r2 || dst.r1 < src.r1;
    const lines = down ? range(src.c1, src.c2) : range(src.r1, src.r2);
    for (const k of lines) {
      const seq = down ? range(src.r1, src.r2).map((r) => [r, k]) : range(src.c1, src.c2).map((c) => [k, c]);
      const cells = seq.map(([r, c]) => s.cells[addr(r, c)] || null);
      const vals = cells.map((x) => (x ? x.v : null));
      const targets = down
        ? range(src.r2 + 1, dst.r2).map((r) => [r, k, r - src.r2]).concat(range(dst.r1, src.r1 - 1).map((r) => [r, k, r - src.r1]))
        : range(src.c2 + 1, dst.c2).map((c) => [k, c, c - src.c2]).concat(range(dst.c1, src.c1 - 1).map((c) => [k, c, c - src.c1]));
      const n = seq.length;
      let step = null, list = null, li = -1, txt = null;
      if (!cells.some((x) => x && x.f)) {
        if (vals.every((v) => typeof v === 'number')) step = n > 1 ? (vals[n - 1] - vals[0]) / (n - 1) : ((cells[0].s || {}).nf === 'date' ? 1 : 0);
        else if (n >= 1 && vals.every((v) => typeof v === 'string')) {
          for (const L of SERIES) { const i = L.indexOf(vals[n - 1]); if (i >= 0 && vals.every((v) => L.includes(v))) { list = L; li = i; break; } }
          const m = /^(.*?)(\d+)(\D*)$/.exec(vals[n - 1]);
          if (!list && m && vals.every((v) => /\d+\D*$/.test(v))) { const first = /(\d+)\D*$/.exec(vals[0]); txt = { pre: m[1], num: +m[2], post: m[3], step: n > 1 ? (+m[2] - +first[1]) / (n - 1) : 1, w: m[2].length }; }
        }
      }
      const li0 = list ? list.indexOf(vals[0]) : -1;
      targets.forEach(([r, c, off]) => {
        const bi = off > 0 ? (off - 1) % n : n - 1 - ((-off - 1) % n);
        const a = addr(r, c);
        const nc = cells[bi] ? clone(cells[bi]) : null;
        if (!nc) { delete s.cells[a]; return; }
        if (nc.f) nc.f = X.shiftFormula(nc.f, r - seq[bi][0], c - seq[bi][1]);
        else if (step !== null) nc.v = parseFloat(((off > 0 ? vals[n - 1] : vals[0]) + step * off).toPrecision(12));
        else if (list) nc.v = list[(((off > 0 ? li : li0) + off) % list.length + list.length) % list.length];
        else if (txt) { const v = Math.round(txt.num + txt.step * (off > 0 ? off : off - (n - 1))); nc.v = txt.pre + String(Math.max(0, v)).padStart(txt.w, '0') + txt.post; }
        s.cells[a] = nc;
      });
    }
  };
  function range(a, b) { const o = []; for (let i = a; i <= b; i++) o.push(i); return o; }

  // ================================================================ 排序
  /** keys：[{ c: 欄號, dir: 'asc'|'desc' }]；header 第一列不動 */
  M.sort = function (s, g, keys, header) {
    const r1 = header ? g.r1 + 1 : g.r1;
    const rows = [];
    for (let r = r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(s.cells[addr(r, c)] || null); rows.push({ r, row }); }
    rows.sort((x, y) => {
      for (const k of keys) {
        const i = k.c - g.c1;
        const a = x.row[i] ? x.row[i].v : null, b = y.row[i] ? y.row[i].v : null;
        const ea = a == null || a === '', eb = b == null || b === '';
        if (ea && eb) continue;
        if (ea) return 1; if (eb) return -1;
        const d = X.cmpVals(a, b);
        if (d) return k.dir === 'desc' ? -d : d;
      }
      return x.r - y.r;
    });
    rows.forEach((x, i) => {
      const r = r1 + i;
      for (let c = g.c1; c <= g.c2; c++) {
        const cell = x.row[c - g.c1];
        if (cell) { const n = clone(cell); if (n.f) n.f = X.shiftFormula(n.f, r - x.r, 0); s.cells[addr(r, c)] = n; } else delete s.cells[addr(r, c)];
      }
    });
  };
  /** 檢查某範圍是否依 keys 排好（給題目檢查用） */
  M.isSorted = function (s, g, keys, header) {
    const r1 = header ? g.r1 + 1 : g.r1;
    for (let r = r1; r < g.r2; r++) {
      for (const k of keys) {
        const a = M.val(s, addr(r, k.c)), b = M.val(s, addr(r + 1, k.c));
        if (a == null || b == null) break;
        const d = X.cmpVals(a, b);
        if (d === 0) continue;
        if ((k.dir === 'desc' ? -d : d) > 0) return false;
        break;
      }
    }
    return true;
  };

  // ================================================================ 篩選
  M.applyFilter = function (s) {
    s.fr = {};
    if (!s.af) return;
    const g = parseRange(s.af.range);
    for (let r = g.r1 + 1; r <= g.r2; r++) {
      for (const k of Object.keys(s.af.crit || {})) {
        const cr = s.af.crit[k];
        const v = M.val(s, addr(r, +k));
        if (!filterMatch(cr, v, s, g, +k)) { s.fr[r] = true; break; }
      }
    }
  };
  function filterMatch(cr, v, s, g, c) {
    if (cr.vals) return cr.vals.includes(dispVal(v, s, c, g));
    if (cr.op) {
      if (cr.op === 'top') { const all = colNums(s, g, c).sort((a, b) => b - a); return typeof v === 'number' && v >= (all[Math.min(all.length, cr.v1) - 1] ?? Infinity); }
      if (cr.op === 'bottom') { const all = colNums(s, g, c).sort((a, b) => a - b); return typeof v === 'number' && v <= (all[Math.min(all.length, cr.v1) - 1] ?? -Infinity); }
      if (cr.op === 'aboveAvg') { const all = colNums(s, g, c); const m = all.reduce((x, y) => x + y, 0) / (all.length || 1); return typeof v === 'number' && v > m; }
      if (cr.op === 'contains') return String(v == null ? '' : v).includes(cr.v1);
      if (cr.op === 'begins') return String(v == null ? '' : v).startsWith(cr.v1);
      const f = X.criteria(({ gt: '>', ge: '>=', lt: '<', le: '<=', eq: '=', ne: '<>' }[cr.op] || '=') + cr.v1);
      const ok1 = f(v);
      if (cr.op2) { const f2 = X.criteria(({ gt: '>', ge: '>=', lt: '<', le: '<=', eq: '=', ne: '<>' }[cr.op2] || '=') + cr.v2); return cr.or ? ok1 || f2(v) : ok1 && f2(v); }
      return ok1;
    }
    return true;
  }
  function dispVal(v, s, c, g) { const st = {}; for (let r = g.r1 + 1; r <= g.r2; r++) { const x = M.style(s, addr(r, c)); if (x.nf) { Object.assign(st, x); break; } } return v == null || v === '' ? '(空格)' : X.format(v, st); }
  function colNums(s, g, c) { const o = []; for (let r = g.r1 + 1; r <= g.r2; r++) { const v = M.val(s, addr(r, c)); if (typeof v === 'number') o.push(v); } return o; }
  /** 某欄篩選選單要列出的值 */
  M.filterValues = function (s, c) {
    const g = parseRange(s.af.range);
    const set = new Set();
    for (let r = g.r1 + 1; r <= g.r2; r++) set.add(dispVal(M.val(s, addr(r, c)), s, c, g));
    return [...set].sort((a, b) => X.cmpVals(isNaN(+a.replace(/[$,%]/g, '')) ? a : +a.replace(/[$,%]/g, ''), isNaN(+b.replace(/[$,%]/g, '')) ? b : +b.replace(/[$,%]/g, '')));
  };
  M.rowHidden = (s, r) => !!(s.hr[r] || (s.fr && s.fr[r]) || (s.sub && s.sub.hidden && s.sub.hidden[r]));

  // ================================================================ 設定格式化條件
  const CF_FMT = {
    red: { fill: '#FFC7CE', color: '#9C0006' }, yellow: { fill: '#FFEB9C', color: '#9C5700' }, green: { fill: '#C6EFCE', color: '#006100' },
    redText: { color: '#C00000' }, redFill: { fill: '#FF9999' }, bold: { b: true },
  };
  M.CF_FMT = CF_FMT;
  /** 規則 { range, type: gt lt between eq text dup unique top bottom aboveAvg belowAvg databar scale icons formula, v1, v2, fmt } */
  M.cfFor = function (s, r, c) {
    let out = null;
    for (const rule of s.cf) {
      const g = parseRange(rule.range);
      if (!g || r < g.r1 || r > g.r2 || c < g.c1 || c > g.c2) continue;
      const v = M.val(s, addr(r, c));
      const nums = () => { const o = []; eachCell(g, (y, x) => { const w = M.val(s, addr(y, x)); if (typeof w === 'number') o.push(w); }); return o; };
      let hit = false, extra = null;
      const n = (x) => (typeof x === 'number' ? x : parseFloat(x));
      switch (rule.type) {
        case 'gt': hit = typeof v === 'number' && v > n(rule.v1); break;
        case 'lt': hit = typeof v === 'number' && v < n(rule.v1); break;
        case 'ge': hit = typeof v === 'number' && v >= n(rule.v1); break;
        case 'le': hit = typeof v === 'number' && v <= n(rule.v1); break;
        case 'between': hit = typeof v === 'number' && v >= n(rule.v1) && v <= n(rule.v2); break;
        case 'eq': hit = v != null && String(v) === String(rule.v1); break;
        case 'text': hit = v != null && String(v).includes(String(rule.v1)); break;
        case 'dup': case 'unique': {
          let cnt = 0;
          eachCell(g, (y, x) => { const w = M.val(s, addr(y, x)); if (w != null && w !== '' && String(w) === String(v)) cnt++; });
          hit = v != null && v !== '' && (rule.type === 'dup' ? cnt > 1 : cnt === 1); break;
        }
        case 'top': case 'bottom': { const a = nums().sort((x, y) => (rule.type === 'top' ? y - x : x - y)); const k = Math.min(a.length, n(rule.v1) || 10); hit = typeof v === 'number' && (rule.type === 'top' ? v >= a[k - 1] : v <= a[k - 1]); break; }
        case 'aboveAvg': case 'belowAvg': { const a = nums(); const m = a.reduce((x, y) => x + y, 0) / (a.length || 1); hit = typeof v === 'number' && (rule.type === 'aboveAvg' ? v > m : v < m); break; }
        case 'databar': { const a = nums(); const mx = Math.max(0, ...a); if (typeof v === 'number' && mx > 0) extra = { bar: Math.max(0, v / mx), barColor: rule.color || '#638EC6' }; break; }
        case 'scale': {
          const a = nums(); const lo = Math.min(...a), hi = Math.max(...a);
          if (typeof v === 'number' && hi > lo) { const t = (v - lo) / (hi - lo); extra = { fill: t < 0.5 ? mix('#F8696B', '#FFEB84', t * 2) : mix('#FFEB84', '#63BE7B', (t - 0.5) * 2) }; }
          break;
        }
        case 'icons': { const a = nums(); const lo = Math.min(...a), hi = Math.max(...a); if (typeof v === 'number') { const t = hi > lo ? (v - lo) / (hi - lo) : 1; extra = { icon: t >= 0.67 ? '🟢' : t >= 0.33 ? '🟡' : '🔴' }; } break; }
        default: break;
      }
      if (hit) out = Object.assign(out || {}, CF_FMT[rule.fmt] || CF_FMT.red);
      if (extra) out = Object.assign(out || {}, extra);
    }
    return out;
  };
  function mix(a, b, t) {
    const p = (h) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
    const x = p(a), y = p(b);
    return '#' + x.map((v, i) => Math.round(v + (y[i] - v) * t).toString(16).padStart(2, '0')).join('');
  }

  // ================================================================ 資料驗證
  /** 規則 { range, type: whole decimal list date textLength, op: between gt lt ge le eq, v1, v2, list, msg } */
  M.dvFor = (s, a) => { const p = parseAddr(a); return s.dv.find((x) => { const g = parseRange(x.range); return g && p.r >= g.r1 && p.r <= g.r2 && p.c >= g.c1 && p.c <= g.c2; }) || null; };
  M.dvList = (wb, s, rule) => {
    const src = String(rule.list || '');
    if (/^=/.test(src)) {
      const ref = src.slice(1); const i = ref.lastIndexOf('!');
      const sh = i >= 0 ? M.sheet(wb, ref.slice(0, i).replace(/^'|'$/g, '')) : s;
      const g = parseRange(ref.slice(i + 1)) || (wb.names[ref] && parseRange(wb.names[ref].split('!').pop()));
      const o = []; if (sh && g) eachCell(g, (r, c) => { const v = M.display(sh, addr(r, c)); if (v) o.push(v); });
      return o;
    }
    return src.split(/[,，]/).map((x) => x.trim()).filter(Boolean);
  };
  M.dvCheck = function (wb, s, a, raw) {
    const rule = M.dvFor(s, a);
    if (!rule || raw === '' || raw == null) return true;
    const p = String(raw)[0] === '=' ? { v: raw } : X.parseInput(raw);
    const v = p.v;
    const n1 = parseFloat(rule.v1), n2 = parseFloat(rule.v2);
    const inOp = (x) => {
      switch (rule.op || 'between') {
        case 'between': return x >= n1 && x <= n2;
        case 'notBetween': return x < n1 || x > n2;
        case 'gt': return x > n1; case 'lt': return x < n1; case 'ge': return x >= n1; case 'le': return x <= n1;
        case 'eq': return x === n1; case 'ne': return x !== n1; default: return true;
      }
    };
    switch (rule.type) {
      case 'whole': return typeof v === 'number' && Number.isInteger(v) && inOp(v);
      case 'decimal': return typeof v === 'number' && inOp(v);
      case 'list': return M.dvList(wb, s, rule).includes(String(raw).trim());
      case 'date': {
        if (typeof v !== 'number') return false;
        const d1 = X.parseInput(String(rule.v1)).v, d2 = rule.v2 != null ? X.parseInput(String(rule.v2)).v : null;
        const t = String(rule.v1).toUpperCase() === 'TODAY' || String(rule.v1) === '=TODAY()' ? X.todaySerial() : d1;
        switch (rule.op || 'between') { case 'le': return v <= t; case 'lt': return v < t; case 'ge': return v >= t; case 'gt': return v > t; default: return v >= t && v <= d2; }
      }
      case 'textLength': return inOp(String(raw).length);
      case 'unique': { const g = parseRange(rule.range); let dup = false; eachCell(g, (r, c) => { const b = addr(r, c); if (b !== a.toUpperCase() && String(M.val(s, b)) === String(v)) dup = true; }); return !dup; }
      default: return true;
    }
  };

  // ================================================================ 樞紐分析表
  /** pv = { src: '工作表1!A1:D20', sheet: '工作表2', at: 'A3', rows: [欄名], cols: [欄名], vals: [{ f: 欄名, fn: sum|count|avg|max|min }], filter: { 欄名: 值 } } */
  M.pivotFields = function (wb, pv) {
    const i = pv.src.lastIndexOf('!');
    const s = M.sheet(wb, pv.src.slice(0, i)); const g = parseRange(pv.src.slice(i + 1));
    const f = [];
    if (s && g) for (let c = g.c1; c <= g.c2; c++) f.push(String(M.val(s, addr(g.r1, c)) ?? colName(c)));
    return f;
  };
  M.pivotCompute = function (wb, pv) {
    const i = pv.src.lastIndexOf('!');
    const s = M.sheet(wb, pv.src.slice(0, i)); const g = parseRange(pv.src.slice(i + 1));
    const fields = M.pivotFields(wb, pv);
    const recs = [];
    for (let r = g.r1 + 1; r <= g.r2; r++) {
      const o = {}; let any = false;
      fields.forEach((f, k) => { o[f] = M.val(s, addr(r, g.c1 + k)); if (o[f] != null && o[f] !== '') any = true; });
      if (any) recs.push(o);
    }
    const filt = recs.filter((o) => Object.keys(pv.filter || {}).every((k) => pv.filter[k] == null || pv.filter[k] === '(全部)' || String(o[k]) === String(pv.filter[k])));
    const rk = (o) => (pv.rows || []).map((f) => fmtKey(o[f])).join(' / ');
    const ck = (o) => (pv.cols || []).map((f) => fmtKey(o[f])).join(' / ');
    const rowKeys = [...new Set(filt.map(rk))].sort(keySort);
    const colKeys = (pv.cols || []).length ? [...new Set(filt.map(ck))].sort(keySort) : [''];
    const agg = (list, v) => {
      const nums = list.map((o) => o[v.f]).filter((x) => typeof x === 'number');
      switch (v.fn) {
        case 'count': return list.filter((o) => o[v.f] != null && o[v.f] !== '').length;
        case 'avg': return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : null;
        case 'max': return nums.length ? Math.max(...nums) : null;
        case 'min': return nums.length ? Math.min(...nums) : null;
        default: return nums.reduce((a, b) => a + b, 0);
      }
    };
    return { fields, rowKeys, colKeys, recs: filt, cell: (rkey, ckey, v) => agg(filt.filter((o) => (rkey == null || rk(o) === rkey) && (ckey == null || ckey === '' || ck(o) === ckey)), v) };
  };
  function fmtKey(v) { return v == null || v === '' ? '(空白)' : typeof v === 'number' ? X.general(v) : String(v); }
  function keySort(a, b) { const x = parseFloat(a), y = parseFloat(b); if (!isNaN(x) && !isNaN(y) && String(x) === a && String(y) === b) return x - y; return a < b ? -1 : a > b ? 1 : 0; }
  const FN_NAME = { sum: '加總', count: '計數', avg: '平均值', max: '最大值', min: '最小值' };
  M.FN_NAME = FN_NAME;
  /** 把樞紐分析表寫到目標工作表 */
  M.pivotRender = function (wb, pv) {
    const t = M.sheet(wb, pv.sheet);
    if (!t) return;
    for (const a of Object.keys(t.cells)) if (t.cells[a].pv === pv.id) delete t.cells[a];
    const at = parseAddr(pv.at || 'A3');
    const put = (r, c, v, s) => { t.cells[addr(r, c)] = { v, pv: pv.id, s: s || undefined }; if (!s) delete t.cells[addr(r, c)].s; };
    const vals = pv.vals || [];
    let r = at.r;
    for (const k of Object.keys(pv.filter || {})) { put(r - 2 >= 1 ? r - 2 : r, at.c, k); put(r - 2 >= 1 ? r - 2 : r, at.c + 1, pv.filter[k] == null ? '(全部)' : pv.filter[k]); }
    if (!(pv.rows || []).length && !vals.length) { put(r, at.c, '樞紐分析表'); put(r + 1, at.c, '請從右邊的欄位清單勾選欄位', { color: '#888' }); return; }
    const P = M.pivotCompute(wb, pv);
    const head = { b: true, fill: '#DDEBF7' };
    const cols = P.colKeys;
    const vs = vals.length ? vals : [];
    put(r, at.c, (pv.rows || []).length ? '列標籤' : '', head);
    let c = at.c + 1;
    for (const ck of cols) for (const v of vs) { put(r, c++, (cols.length > 1 || ck ? ck + ' - ' : '') + FN_NAME[v.fn || 'sum'] + ' - ' + v.f, head); }
    if (cols.length > 1) for (const v of vs) put(r, c++, '總計 - ' + FN_NAME[v.fn || 'sum'] + ' - ' + v.f, head);
    r++;
    const rows = (pv.rows || []).length ? P.rowKeys : [];
    for (const rk of rows) {
      put(r, at.c, rk);
      let cc = at.c + 1;
      for (const ck of cols) for (const v of vs) put(r, cc++, P.cell(rk, ck, v), numStyle(v));
      if (cols.length > 1) for (const v of vs) put(r, cc++, P.cell(rk, null, v), numStyle(v));
      r++;
    }
    put(r, at.c, '總計', { b: true, fill: '#DDEBF7' });
    let cc = at.c + 1;
    for (const ck of cols) for (const v of vs) put(r, cc++, P.cell(null, ck, v), Object.assign({ b: true, fill: '#DDEBF7' }, numStyle(v)));
    if (cols.length > 1) for (const v of vs) put(r, cc++, P.cell(null, null, v), Object.assign({ b: true, fill: '#DDEBF7' }, numStyle(v)));
    t.cw[colName(at.c)] = Math.max(t.cw[colName(at.c)] || 0, 110);
    for (let k = at.c + 1; k < cc; k++) t.cw[colName(k)] = Math.max(t.cw[colName(k)] || 0, 130);
  };
  function numStyle(v) { return v.fn === 'avg' ? { nf: 'number', dec: 1 } : v.fn === 'count' ? undefined : { nf: 'comma', dec: 0 }; }

  // ================================================================ 小計
  /** 依 by 欄分組（資料要先排序），對 col 欄做 fn（9 加總、1 平均、2 計數…），插入小計列與總計列 */
  M.subtotal = function (wb, s, g, by, fn, cols) {
    const code = { sum: 9, avg: 1, count: 3, max: 4, min: 5 }[fn] || 9;
    const fnName = { sum: '合計', avg: '平均', count: '計數', max: '最大', min: '最小' }[fn] || '合計';
    let r = g.r1 + 1;
    let start = r;
    let cur = M.val(s, addr(r, by));
    const subRows = [];
    let end = g.r2;
    while (r <= end + 1) {
      const v = r <= end ? M.val(s, addr(r, by)) : Symbol('end');
      if (v !== cur) {
        M.shift(wb, s, 'row', r, 1);
        end++;
        s.cells[addr(r, by)] = { v: cur + ' ' + fnName, s: { b: true } };
        for (const c of cols) s.cells[addr(r, c)] = { f: 'SUBTOTAL(' + code + ',' + addr(start, c) + ':' + addr(r - 1, c) + ')', v: null, s: Object.assign({ b: true }, M.style(s, addr(r - 1, c)).nf ? { nf: M.style(s, addr(r - 1, c)).nf, dec: M.style(s, addr(r - 1, c)).dec } : {}) };
        subRows.push(r);
        r++;
        start = r;
        cur = r <= end ? M.val(s, addr(r, by)) : null;
        if (r > end) break;
        continue;
      }
      r++;
    }
    const tr = end + 1;
    s.cells[addr(tr, by)] = { v: '總' + fnName, s: { b: true } };
    for (const c of cols) s.cells[addr(tr, c)] = { f: 'SUBTOTAL(' + code + ',' + addr(g.r1 + 1, c) + ':' + addr(end, c) + ')', v: null, s: { b: true } };
    s.sub = { range: rangeStr({ r1: g.r1, c1: g.c1, r2: tr, c2: g.c2 }), rows: subRows, total: tr, level: 3, hidden: {}, by, fn, cols };
    return s.sub;
  };
  M.outline = function (s, level) {
    if (!s.sub) return;
    s.sub.level = level;
    s.sub.hidden = {};
    const g = parseRange(s.sub.range);
    for (let r = g.r1 + 1; r < s.sub.total; r++) {
      const isSub = s.sub.rows.includes(r);
      if (level === 1 || (level === 2 && !isSub)) s.sub.hidden[r] = true;
    }
  };
  M.removeSubtotal = function (wb, s) {
    if (!s.sub) return;
    const rows = s.sub.rows.concat([s.sub.total]).sort((a, b) => b - a);
    for (const r of rows) M.shift(wb, s, 'row', r, -1);
    s.sub = null;
  };

  // ================================================================ 目標搜尋
  M.goalSeek = function (wb, setSheet, setA, target, bySheet, byA) {
    const ss = M.sheet(wb, setSheet), bs = M.sheet(wb, bySheet);
    const f = (x) => { bs.cells[byA] = Object.assign(bs.cells[byA] || {}, { v: x }); delete bs.cells[byA].f; M.recalc(wb); const v = M.val(ss, setA); return typeof v === 'number' ? v - target : NaN; };
    let x0 = typeof M.val(bs, byA) === 'number' ? M.val(bs, byA) : 0;
    let x1 = x0 === 0 ? 1 : x0 * 1.1;
    let f0 = f(x0), f1 = f(x1);
    for (let i = 0; i < 100 && isFinite(f1); i++) {
      if (Math.abs(f1) < 1e-7) break;
      const d = f1 - f0;
      if (d === 0) { x1 += 1; f1 = f(x1); continue; }
      const x2 = x1 - f1 * (x1 - x0) / d;
      x0 = x1; f0 = f1; x1 = x2; f1 = f(x1);
    }
    if (!isFinite(f1) || Math.abs(f1) > 1e-4 * Math.max(1, Math.abs(target))) return { ok: false };
    const val = parseFloat(x1.toPrecision(12));
    f(val);
    return { ok: true, value: val };
  };

  // ================================================================ 圖表資料
  /** 從範圍取出圖表的類別與數列：第一欄是類別（文字），第一列是數列名稱 */
  M.chartData = function (wb, ch) {
    const i = ch.src.lastIndexOf('!');
    const s = i >= 0 ? M.sheet(wb, ch.src.slice(0, i)) : M.sheet(wb, ch.sheet);
    const g = parseRange(ch.src.slice(i + 1));
    if (!s || !g) return { cats: [], series: [] };
    const first = M.val(s, addr(g.r1, g.c1));
    const headRow = g.r2 > g.r1 && [...range(g.c1 + 1, g.c2)].some((c) => typeof M.val(s, addr(g.r1, c)) === 'string') || typeof first === 'string' && g.r2 > g.r1 && typeof M.val(s, addr(g.r1 + 1, g.c1)) !== 'string' && g.c1 === g.c2;
    const catCol = g.c2 > g.c1 && [...range(g.r1 + (headRow ? 1 : 0), g.r2)].some((r) => typeof M.val(s, addr(r, g.c1)) === 'string');
    const r0 = g.r1 + (headRow ? 1 : 0), c0 = g.c1 + (catCol ? 1 : 0);
    let cats = range(r0, g.r2).filter((r) => !M.rowHidden(s, r)).map((r) => (catCol ? M.display(s, addr(r, g.c1)) : String(r - r0 + 1)));
    let series = range(c0, g.c2).filter((c) => !s.hc[colName(c)]).map((c) => ({ name: headRow ? String(M.display(s, addr(g.r1, c))) : '數列' + (c - c0 + 1), vals: range(r0, g.r2).filter((r) => !M.rowHidden(s, r)).map((r) => { const v = M.val(s, addr(r, c)); return typeof v === 'number' ? v : 0; }) }));
    if (ch.byRow) {
      const nc = series.map((x) => x.name);
      series = cats.map((name, k) => ({ name, vals: series.map((x) => x.vals[k]) }));
      cats = nc;
    }
    return { cats, series };
  };

  global.XLModel = M;
})(typeof window !== 'undefined' ? window : globalThis);
