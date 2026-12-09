/* 虛擬 Excel：狀態檢查（題目「做到了沒」）、目標名稱、自動示範（假游標）、自動試做（AI 出題與課程檢查用）。
 *
 * 狀態條件 check（全部成立才算完成）：
 *   scene: 'off'|'desk'|'xlstart'|'excel'        open: true（Excel 開著）
 *   tab: 'insert'                                 dlg: 'fmt'（對話框開著）| null
 *   sheet: '一月'（目前工作表）                    sheets: ['一月','二月']（這些工作表都要在，依序）  sheetCount: 3
 *   sheetColor: { 一月: 'red' }                   sel: 'A1:D1'（選取範圍）   active: 'B2'
 *   cells: { B6: { v: 100, f: 'SUM', fx: true, text: '…', nf: 'currency', dec: 2, b: true, i, u, align, wrap, size, fill, color, border: 'all'|'outer'|'bottom', note: true, empty: true, has: '$B$1', lock: false, sheet: '一月' } }
 *          v 可以寫 '>=100'；f 是公式要包含的函數（可用 | 分隔多個可接受的答案）
 *   ranges: { 'A1:D1': { 同上（每一格都要符合）；calcFill: 'SUM(C2:E2)'＝第一格的期望公式，其他格自動位移後算答案 } }
 *   merge: 'A1:D1'  colW: { A: '>=14' }  rowH: { 1: '>=30' }  hiddenCols: ['C']  hiddenRows: [3]  shownCols: ['C']
 *   freeze: 'B2'|null   zoom: '>=150'   grid: false   showF: true
 *   sorted: { range: 'A1:D11', by: 'C', dir: 'desc', then: { by, dir }, header: true }
 *   filter: { on: true, col: 'B', shown: 3 }       cf: { range, type, v1, fmt }   dv: { range, type, list }
 *   chart: { type, title, titleOn, legend, labels, axis, trend, count, byRow, sheet }
 *   pivot: { rows: '地區', cols, vals: '業績', fn: 'sum' }   subtotal: true   outline: 2
 *   name: { 單價: 'B2:B6' }   table: true|{ style }   protect: true|false   macro: '名稱'|true   recording: false
 *   print: { orient, margins, fit, header, footer }   printed: true   saved: true   file: '名稱'   ext: 'xlsx'   exported: 'pdf'
 *   clip: true   painter: false   trace: true
 *   any: [ 條件, 條件 ]（其中一個成立即可）  not: 條件 */
(function (global) {
  'use strict';
  const Excel = global.Excel, X = global.XLCalc, M = global.XLModel;
  const { addr, colName, colNum, parseAddr, parseRange, rangeStr } = X;

  function cmp(a, want) {
    if (want === undefined) return true;
    if (typeof want === 'string') {
      const m = /^(>=|<=|>|<|!=|~)(.*)$/.exec(want);
      if (m) {
        if (m[1] === '~') return String(a == null ? '' : a).includes(m[2]);
        if (m[1] === '!=') return String(a) !== m[2];
        const n = parseFloat(m[2]);
        if (typeof a !== 'number') return false;
        return m[1] === '>=' ? a >= n - 1e-9 : m[1] === '<=' ? a <= n + 1e-9 : m[1] === '>' ? a > n : a < n;
      }
      if (want.includes('|') && !/^\|/.test(want)) return want.split('|').some((w) => cmp(a, w));
    }
    if (typeof want === 'number') return typeof a === 'number' && Math.abs(a - want) < 1e-6 * Math.max(1, Math.abs(want));
    if (typeof want === 'boolean') return a === want;
    if (want === null) return a == null || a === '';
    if (X.isErr(a)) return a.code === want;
    return String(a == null ? '' : a) === String(want);
  }
  Excel.cmp = cmp;
  const colorEq = (a, want) => {
    if (want === false || want === null || want === 'none') return !a;
    if (want === true) return !!a;
    return String(want).split('|').some((w) => { const h = Excel.colorHex(w); return !!a && String(a).toLowerCase() === String(h).toLowerCase(); });
  };
  /** 一格儲存格的條件 */
  function cellOk(sim, s, a, c) {
    const cell = s.cells[a] || null;
    const v = cell ? cell.v : null;
    const st = (cell && cell.s) || {};
    if (c.empty === true && !(v == null || v === '') ) return false;
    if (c.empty === false && (v == null || v === '')) return false;
    if ('v' in c && !cmp(v, c.v)) return false;
    if (c.calc !== undefined) { const want = M.evalIn(sim.st.wb, s.name, c.calc); if (X.isErr(want) ? !(X.isErr(v) && v.code === want.code) : !cmp(v, want)) return false; }
    if (c.text !== undefined && !cmp(M.display(s, a), c.text)) return false;
    if (c.fx === true && !(cell && cell.f)) return false;
    if (c.fx === false && cell && cell.f) return false;
    if (c.f !== undefined) {
      if (!cell || !cell.f) return false;
      const fns = X.functionsIn(cell.f);
      if (!String(c.f).split('|').some((w) => fns.includes(w.toUpperCase()) || (w.startsWith('=') && cell.f.replace(/\s/g, '').toUpperCase() === w.slice(1).replace(/\s/g, '').toUpperCase()))) return false;
    }
    if (c.has !== undefined && !String(c.has).split('|').some((w) => cell && cell.f && cell.f.replace(/\s/g, '').toUpperCase().includes(w.replace(/\s/g, '').toUpperCase()))) return false;
    if (c.nf !== undefined && !String(c.nf).split('|').includes(st.nf || 'general')) return false;
    if (c.dec !== undefined) { const d = st.dec != null ? st.dec : ({ number: 2, currency: 0, acct: 0, comma: 0, percent: 0 }[st.nf || ''] ?? null); if (!cmp(d, c.dec)) return false; }
    for (const k of ['b', 'i', 'u', 'wrap']) if (c[k] !== undefined && !!st[k] !== !!c[k]) return false;
    if (c.align !== undefined && (st.align || '') !== c.align) return false;
    if (c.size !== undefined && !cmp(st.size || 12, c.size)) return false;
    if (c.fill !== undefined && !colorEq(st.fill, c.fill)) return false;
    if (c.color !== undefined && !colorEq(st.color, c.color)) return false;
    if (c.lock !== undefined && (st.lock !== false) !== c.lock) return false;
    if (c.note !== undefined) { const n = s.notes[a]; if (c.note === true ? !n : c.note === false ? !!n : !cmp(n, c.note)) return false; }
    return true;
  }
  function borderOk(s, g, kind) {
    const bd = (r, c) => M.style(s, addr(r, c)).bd || {};
    let ok = true;
    M.eachCell(g, (r, c) => {
      const b = bd(r, c);
      if (kind === 'all' && !(b.t && b.b && b.l && b.r)) ok = false;
      if ((kind === 'outer' || kind === 'thick') && ((r === g.r1 && !b.t) || (r === g.r2 && !b.b) || (c === g.c1 && !b.l) || (c === g.c2 && !b.r))) ok = false;
      if (kind === 'thick' && ((r === g.r1 && b.t !== 2) || (r === g.r2 && b.b !== 2))) ok = false;
      if (kind === 'bottom' && r === g.r2 && !b.b) ok = false;
      if (kind === 'double' && r === g.r2 && b.b !== 3) ok = false;
      if (kind === 'none' && (b.t || b.b || b.l || b.r)) ok = false;
    });
    return ok;
  }
  const sameRange = (a, b) => { const g = parseRange(a), h = parseRange(b); return g && h && rangeStr(g) === rangeStr(h); };

  Excel.check = function (sim, c) {
    if (!c) return true;
    const st = sim.st, ui = st.ui, wb = st.wb;
    const s0 = M.cur(wb);
    const sh = (name) => (name ? M.sheet(wb, name) : s0);
    if (c.any) { if (!c.any.some((x) => Excel.check(sim, x))) return false; }
    if (c.not && Excel.check(sim, c.not)) return false;
    if (c.scene !== undefined && !String(c.scene).split('|').includes(st.scene)) return false;
    if (c.open !== undefined && !!st.open !== c.open) return false;
    if (c.tab !== undefined && ui.tab !== c.tab) return false;
    if (c.dlg !== undefined && (c.dlg === null ? !!ui.dlg : !(ui.dlg && String(c.dlg).split('|').includes(ui.dlg.id)))) return false;
    if (c.bs !== undefined && (c.bs === null ? !!ui.bs : !(ui.bs && ui.bs.page === c.bs))) return false;
    if (c.editing !== undefined && !!ui.edit !== c.editing) return false;
    if (c.sheet !== undefined && s0.name !== c.sheet) return false;
    if (c.sheets) { let i = -1; for (const n of c.sheets) { const j = wb.sheets.findIndex((x) => x.name === n); if (j <= i) return false; i = j; } }
    if (c.noSheets) for (const n of c.noSheets) if (wb.sheets.some((x) => x.name === n)) return false;
    if (c.sheetCount !== undefined && !cmp(wb.sheets.length, c.sheetCount)) return false;
    if (c.sheetColor) for (const n of Object.keys(c.sheetColor)) { const s = sh(n); if (!s || !colorEq(s.tab, c.sheetColor[n])) return false; }
    if (c.sel !== undefined) { const g = ui.sel; const want = parseRange(c.sel); if (!want || g.r1 !== want.r1 || g.c1 !== want.c1 || Math.min(g.r2, Excel.MAXR) !== Math.min(want.r2, Excel.MAXR) || Math.min(g.c2, Excel.MAXC) !== Math.min(want.c2, Excel.MAXC)) return false; }
    if (c.active !== undefined && addr(ui.act.r, ui.act.c) !== c.active.toUpperCase()) return false;
    if (c.cells) for (const a of Object.keys(c.cells)) { const cc = c.cells[a]; const s = sh(cc.sheet); if (!s || !cellOk(sim, s, a.toUpperCase(), cc)) return false; if (cc.border && !borderOk(s, parseRange(a), cc.border)) return false; }
    if (c.ranges) for (const r of Object.keys(c.ranges)) {
      const cc = c.ranges[r]; const s = sh(cc.sheet); const g = parseRange(r);
      if (!s || !g) return false;
      let ok = true;
      M.eachCell(g, (y, x) => {
        if (!ok) return;
        // calcFill：第一格的期望公式，其他格像「往下／往右填滿」一樣自動換列號欄號再算答案
        const c2 = cc.calcFill ? Object.assign({}, cc, { calc: XLCalc.shiftFormula('=' + String(cc.calcFill).replace(/^=/, ''), y - g.r1, x - g.c1).replace(/^=/, '') }) : cc;
        if (!cellOk(sim, s, addr(y, x), c2)) ok = false;
      });
      if (!ok) return false;
      if (cc.border && !borderOk(s, g, cc.border)) return false;
    }
    const s = sh(c.on);
    if (c.merge !== undefined) { const list = [].concat(c.merge); for (const m of list) if (!s.merges.some((x) => sameRange(x, m))) return false; }
    if (c.noMerge !== undefined && s.merges.some((x) => sameRange(x, c.noMerge))) return false;
    if (c.colW) for (const k of Object.keys(c.colW)) if (!cmp(s.cw[k] != null ? s.cw[k] : 10, c.colW[k])) return false;
    if (c.rowH) for (const k of Object.keys(c.rowH)) if (!cmp(s.rh[k] != null ? s.rh[k] : 18, c.rowH[k])) return false;
    if (c.hiddenCols) for (const k of c.hiddenCols) if (!s.hc[k]) return false;
    if (c.shownCols) for (const k of c.shownCols) if (s.hc[k]) return false;
    if (c.hiddenRows) for (const k of c.hiddenRows) if (!s.hr[k]) return false;
    if (c.shownRows) for (const k of c.shownRows) if (s.hr[k]) return false;
    if (c.freeze !== undefined && (s.freeze || null) !== c.freeze) return false;
    if (c.zoom !== undefined && !cmp(s.zoom || 100, c.zoom)) return false;
    if (c.grid !== undefined && (s.grid !== false) !== c.grid) return false;
    if (c.showF !== undefined && !!ui.showF !== c.showF) return false;
    if (c.sorted) {
      const o = c.sorted; const g = parseRange(o.range);
      const keys = [{ c: colNum(o.by), dir: o.dir || 'asc' }].concat(o.then ? [{ c: colNum(o.then.by), dir: o.then.dir || 'asc' }] : []);
      if (!M.isSorted(s, g, keys, o.header !== false)) return false;
      if (o.keep) { for (const [a, v] of Object.entries(o.keep)) if (!cmp(M.val(s, a), v)) return false; }
    }
    if (c.filter) {
      const f = c.filter;
      if (f.on === false) { if (s.af) return false; }
      else {
        if (!s.af) return false;
        if (f.col && !s.af.crit[colNum(f.col)]) return false;
        if (f.shown !== undefined) { const g = parseRange(s.af.range); let n = 0; for (let r = g.r1 + 1; r <= g.r2; r++) if (!M.rowHidden(s, r)) n++; if (!cmp(n, f.shown)) return false; }
        if (f.none === true && Object.keys(s.af.crit).length) return false;
      }
    }
    if (c.cf) {
      const w = c.cf;
      const hit = s.cf.some((r) => (!w.range || sameRange(r.range, w.range)) && (!w.type || String(w.type).split('|').includes(r.type)) && (w.v1 === undefined || String(r.v1) === String(w.v1)) && (w.v2 === undefined || String(r.v2) === String(w.v2)) && (!w.fmt || r.fmt === w.fmt));
      if (!hit) return false;
    }
    if (c.noCf !== undefined && s.cf.length) return false;
    if (c.dv) {
      const w = c.dv;
      const hit = s.dv.some((r) => (!w.range || sameRange(r.range, w.range)) && (!w.type || r.type === w.type) && (!w.list || String(r.list).replace(/\s|，/g, ',').split(',').filter(Boolean).join(',') === String(w.list).split(',').join(',')) && (w.v1 === undefined || String(r.v1) === String(w.v1)) && (w.v2 === undefined || String(r.v2) === String(w.v2)) && (!w.op || r.op === w.op));
      if (!hit) return false;
    }
    if (c.chart) {
      const w = c.chart;
      const sheets = w.sheet ? [sh(w.sheet)].filter(Boolean) : [s];
      const all = sheets.flatMap((x) => x.charts);
      if (w.count !== undefined && !cmp(all.length, w.count)) return false;
      if (w.count !== 0) {
        const hit = all.some((ch) => (!w.type || String(w.type).split('|').includes(ch.type)) && (w.title === undefined || (ch.titleOn !== false && cmp(typeof ch.title === 'string' && ch.title ? ch.title : '', w.title))) &&
          (w.titleOn === undefined || (ch.titleOn !== false) === w.titleOn) && ['legend', 'labels', 'axis', 'trend', 'grid'].every((k) => w[k] === undefined || !!ch[k] === w[k]) &&
          (w.byRow === undefined || !!ch.byRow === w.byRow) && (w.style === undefined || ch.style === w.style) && (!w.src || sameRange(ch.src.split('!').pop(), w.src)));
        if (!hit) return false;
      }
    }
    if (c.pivot) {
      const w = c.pivot;
      const hit = wb.pivots.some((p) => (!w.rows || (p.rows || []).includes(w.rows)) && (!w.cols || (p.cols || []).includes(w.cols)) && (!w.vals || (p.vals || []).some((v) => v.f === w.vals && (!w.fn || v.fn === w.fn))) && (!w.filter || Object.prototype.hasOwnProperty.call(p.filter || {}, w.filter)));
      if (!hit) return false;
    }
    if (c.subtotal !== undefined && !!s.sub !== c.subtotal) return false;
    if (c.outline !== undefined && !(s.sub && s.sub.level === c.outline)) return false;
    if (c.name) for (const n of Object.keys(c.name)) { const ref = wb.names[n]; if (!ref) return false; if (c.name[n] !== true && !sameRange(ref.split('!').pop(), c.name[n])) return false; }
    if (c.table !== undefined) { if (c.table === false ? s.tables.length : !s.tables.length) return false; if (c.table && c.table.style && !s.tables.some((t) => t.style === c.table.style)) return false; }
    if (c.protect !== undefined && !!s.protect !== c.protect) return false;
    if (c.macro !== undefined) { const ks = Object.keys(wb.macros || {}); if (c.macro === true ? !ks.length : c.macro === false ? ks.length : !ks.includes(c.macro)) return false; }
    if (c.recording !== undefined && !!ui.rec !== c.recording) return false;
    if (c.print) for (const k of Object.keys(c.print)) { if (k === 'header' || k === 'footer') { if (!cmp(s.print[k] || '', c.print[k])) return false; } else if (s.print[k] !== c.print[k]) return false; }
    if (c.printed !== undefined && (st.printed > 0) !== c.printed) return false;
    if (c.lastPrint) { if (!st.lastPrint) return false; for (const k of Object.keys(c.lastPrint)) if (String(st.lastPrint[k]) !== String(c.lastPrint[k])) return false; }
    if (c.saved !== undefined && (st.file.saved && !st.file.dirty) !== c.saved) return false;
    if (c.file !== undefined && !(st.file.saved && cmp(st.file.name, c.file))) return false;
    if (c.ext !== undefined && st.file.ext !== c.ext) return false;
    if (c.exported !== undefined && !(st.exported && st.exported.ext === c.exported)) return false;
    if (c.fileExists !== undefined && !st.files[c.fileExists]) return false;
    if (c.clip !== undefined && !!ui.clip !== c.clip) return false;
    if (c.painter !== undefined && !!ui.painter !== c.painter) return false;
    if (c.trace !== undefined && !!ui.trace !== c.trace) return false;
    if (c.chartSel !== undefined && !!ui.chart !== c.chartSel) return false;
    if (c.pane !== undefined && !!ui.pane !== c.pane) return false;
    return true;
  };

  // ================================================================ 目標的中文名稱
  Excel.label = function (sim, t) {
    if (!t) return '';
    const el = Excel.findEl(sim, t);
    if (el && el.dataset.l) return el.dataset.l;
    const [k, a, b] = t.split(':');
    switch (k) {
      case 'cell': return '儲存格 ' + a;
      case 'col': return a + ' 欄';
      case 'row': return '第 ' + a + ' 列';
      case 'tab': return '「' + ((Excel.TABS.find((x) => x[0] === a) || [])[1] || (a === 'chart' ? '圖表設計' : a)) + '」索引標籤';
      case 'rb': { for (const tab of Object.keys(Excel.RIBBON)) for (const [, items] of Excel.RIBBON[tab]) for (const it of items) if (Array.isArray(it) && it[0] === 'rb:' + a + (b && b !== 'menu' ? ':' + b : '')) return '「' + it[1] + '」' + (b === 'menu' ? '旁邊的 ▾' : '按鈕'); return '功能區按鈕'; }
      case 'menu': { const it = (Excel.MENUS[a] || []).find((x) => x[0] === b); return it ? '選單的「' + it[1] + '」' : '選單項目'; }
      case 'ctx': { for (const kind of Object.keys(Excel.CTX)) { const it = Excel.CTX[kind].find((x) => Array.isArray(x) && x[0] === t.slice(4)); if (it) return '右鍵選單的「' + it[1] + '」'; } return '右鍵選單項目'; }
      case 'dlg': { const d = Excel.DIALOGS[a]; const f = d && d[1].find((x) => x[0] === b); return f ? '「' + d[0] + '」對話框的「' + f[1] + '」' : b === 'ok' ? '「確定」按鈕' : b === 'cancel' ? '「取消」按鈕' : '對話框'; }
      case 'sheet': return a === 'add' ? '新增工作表（＋）' : '工作表索引標籤「' + t.slice(6) + '」';
      case 'color': return '「' + Excel.colorName(a) + '」';
      case 'fill': return '填滿控點';
      case 'hw': return a === 'power' ? '電源鍵' : '螢幕電源';
      case 'key': return Excel.keyLabel(t.slice(4));
      case 'chartel': return '圖表項目「' + ((Excel.MENUS.chartel.find((x) => x[0] === a) || [])[1] || a) + '」';
      case 'flt': return a === 'ok' ? '篩選選單的「確定」' : '篩選按鈕';
      case 'bs': return '「檔案」頁面的按鈕';
      default: return t;
    }
  };

  // ================================================================ 自動示範（假游標）
  const delay = (sim, ms) => new Promise((r) => setTimeout(r, sim.fast ? 0 : ms));
  async function waitFor(sim, t, ms) {
    for (let k = 0; k < (ms || 3000) / 100; k++) {
      const el = Excel.findEl(sim, t);
      if (el && el.offsetParent !== null) return el;
      if (t && t.startsWith('cell:')) { revealCell(sim, t.slice(5)); Excel.render(sim); const e2 = Excel.findEl(sim, t); if (e2) return e2; }
      await new Promise((r) => setTimeout(r, sim.fast ? 10 : 100));
    }
    return null;
  }
  function revealCell(sim, a) {
    const p = parseAddr(a); if (!p) return;
    const ui = sim.st.ui;
    const L = Excel.layout(sim);
    if (!L.rows.some((x) => x.r === p.r && x.h)) ui.top = Math.max(1, p.r - 3);
    if (!L.cols.some((x) => x.c === p.c && x.w)) ui.left = Math.max(1, p.c - 2);
  }
  function centerOf(sim, el) {
    const r = el.getBoundingClientRect(), b = sim.box.getBoundingClientRect();
    return { x: (r.left + Math.min(r.width / 2, 60) - b.left) / sim.scale, y: (r.top + Math.min(r.height / 2, 16) - b.top) / sim.scale };
  }
  async function moveTo(sim, p) {
    const c = sim.cursor;
    c.classList.add('on');
    c.style.transition = sim.fast ? 'none' : 'left .5s ease, top .5s ease';
    c.style.left = p.x + 'px'; c.style.top = p.y + 'px';
    await delay(sim, 550);
  }
  function ripple(sim, p, kind) {
    if (sim.fast) return;
    const r = document.createElement('div');
    r.className = 'xl-ripple ' + kind;
    r.style.left = p.x + 'px'; r.style.top = p.y + 'px';
    sim.box.append(r);
    setTimeout(() => r.remove(), 700);
  }
  function emitAct(sim, a, t, info) {
    Excel.act(sim, a, t, info || {});
    sim.emit(Object.assign({ a, t }, info || {}));
  }
  async function playStep(sim, s) {
    if (s.do === 'select') {   // 選取範圍：{ do: 'select', t: 'cell:B2:D5' }（單一儲存格＝按一下，範圍＝拖曳）
      const [, a1, b1] = String(s.t).split(':');
      return playStep(sim, !b1 || a1 === b1 ? { do: 'click', t: 'cell:' + a1, say: s.say } : { do: 'drag', t: 'cell:' + a1, toT: 'cell:' + b1, say: s.say });
    }
    const a = s.do;
    if (a === 'wait') {
      if (s.check) { for (let k = 0; k < 60; k++) { if (Excel.check(sim, s.check)) return true; await new Promise((r) => setTimeout(r, sim.fast ? 30 : 100)); } return false; }
      await delay(sim, s.ms || 800); return true;
    }
    if (a === 'key') {
      const k = Excel.normKeys(s.keys);
      if (!sim.fast) sim.say((s.say ? s.say + '　' : '') + '⌨ ' + Excel.keyLabel(k));
      await delay(sim, 450);
      emitAct(sim, 'key', 'key:' + k, { keys: k });
      await delay(sim, 250);
      return true;
    }
    const el = await waitFor(sim, s.t);
    if (!el) return false;
    const p = centerOf(sim, el);
    await moveTo(sim, p);
    if (a === 'click' || a === 'dblclick' || a === 'rclick') {
      ripple(sim, p, a === 'rclick' ? 'right' : a === 'dblclick' ? 'dbl' : 'left');
      if (a === 'dblclick' && !/^(desk|chart|coledge|rowedge|fill)/.test(s.t)) emitAct(sim, 'click', s.t, {});
      emitAct(sim, a, s.t, a === 'rclick' ? { x: p.x, y: p.y } : {});
      await delay(sim, 250);
      return true;
    }
    if (a === 'drag') {
      ripple(sim, p, 'drag');
      let dest = null;
      if (s.toT) { const d2 = await waitFor(sim, s.toT); if (!d2) return false; dest = centerOf(sim, d2); }
      else dest = { x: p.x + (s.dx || 0), y: p.y + (s.dy || 0) };
      if (s.t.startsWith('cell:') && s.toT && s.toT.startsWith('cell:') && !sim.st.ui.edit) { const g = Excel.unionCells(s.t.slice(5), s.toT.slice(5)); sim.st.ui.sel = g; }
      await moveTo(sim, dest);
      emitAct(sim, 'drag', s.t, s.toT ? { to: s.toT } : { dx: s.dx || 0, dy: s.dy || 0 });
      await delay(sim, 250);
      return true;
    }
    if (a === 'type') {
      ripple(sim, p, 'left');
      const t = s.t;
      if (t.startsWith('cell:')) {
        const ui = sim.st.ui;
        if (!(ui.edit && ui.edit.r === parseAddr(t.slice(5)).r && ui.edit.c === parseAddr(t.slice(5)).c)) {
          if (!(ui.sel.r1 === ui.sel.r2 && ui.sel.c1 === ui.sel.c2 && addr(ui.act.r, ui.act.c) === t.slice(5).toUpperCase())) emitAct(sim, 'click', t, {});
          if (!Excel.startEdit(sim, !!s.keep, 'cell', s.keep ? undefined : '')) return false;
          Excel.render(sim);
        }
        let txt = sim.st.ui.edit.text;
        for (const ch of String(s.text)) {
          txt += ch;
          Excel.editInput(sim, txt);
          const ed = sim.box.querySelector('.xl-editor'); if (ed) ed.value = txt;
          const fb = sim.box.querySelector('.xl-fbarin'); if (fb) fb.value = txt;
          await delay(sim, 55);
        }
        Excel.render(sim);
        if (s.enter !== false) { await delay(sim, 250); emitAct(sim, 'key', 'key:enter', { keys: 'enter' }); }
        return true;
      }
      // 一般輸入框
      let v = s.append ? el.value || '' : '';
      for (const ch of String(s.text)) {
        v += ch;
        const e2 = Excel.findEl(sim, t);
        if (e2) e2.value = v;
        await delay(sim, 60);
      }
      if (t === 'namebox') { emitAct(sim, 'commit', 'namebox', { value: v }); return true; }
      if (t === 'sheetname') { emitAct(sim, 'commit', 'sheetname', { value: v }); return true; }
      if (t === 'fbar') { if (!sim.st.ui.edit) Excel.startEdit(sim, true, 'fbar'); Excel.editInput(sim, v); Excel.render(sim); if (s.enter !== false) emitAct(sim, 'key', 'key:enter', { keys: 'enter' }); return true; }
      emitAct(sim, 'set', t, { value: v });
      return true;
    }
    if (a === 'set') {
      ripple(sim, p, 'left');
      if (el.type === 'checkbox') el.checked = !!s.value; else el.value = s.value;
      emitAct(sim, 'set', s.t, { value: s.value });
      await delay(sim, 250);
      return true;
    }
    if (a === 'hover') return true;
    return false;
  }
  Excel.play = async function (sim, steps, o) {
    o = o || {};
    sim.playing = true;
    const prevFast = sim.fast;
    if (o.speed && o.speed > 1.4 && !sim.fast) sim.fast = false;
    let ok = true;
    try {
      for (let i = 0; i < steps.length; i++) {
        if (o.stopped && o.stopped()) { ok = false; break; }
        const s = steps[i];
        if (o.onStep) await o.onStep(i, s);
        if (o.stopped && o.stopped()) { ok = false; break; }
        const r = await playStep(sim, s);
        if (!r) { ok = false; if (o.onFail) o.onFail(i, s); break; }
        if (o.gap) await new Promise((res) => setTimeout(res, sim.fast ? 0 : o.gap));
      }
    } finally {
      sim.playing = false;
      sim.fast = prevFast;
      if (sim.cursor) sim.cursor.classList.remove('on');
    }
    return ok;
  };

  /** 檢查一道題目能不能自動完成（AI 出題、課程檢查用）：在看不見的地方跑一遍 */
  Excel.verify = async function (ex) {
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-3000px;top:0;width:1280px;opacity:0;pointer-events:none';
    document.body.append(host);
    const sim = Excel.create(host, { mute: true });
    sim.fast = true;
    let prob = '', done = false, run = null;
    try {
      sim.setup(ex.setup || {});
      const T = global.XLTask;
      run = T.start(sim, ex, { quiet: true, onDone: () => { done = true; } });
      const ok = await Excel.play(sim, T.solution(ex), { quiet: true, onFail: (i, s) => { prob = '第 ' + (i + 1) + ' 個動作找不到「' + (s.t || s.keys) + '」'; } });
      for (let k = 0; k < 40 && !done; k++) { run.check(); await new Promise((r) => setTimeout(r, 25)); }
      if (!done && !prob) prob = '做完所有動作後，題目仍未完成（停在第 ' + (run.cur + 1) + ' 步：' + ((ex.steps[run.cur] || {}).say || '') + '）';
      return { ok: ok && done, problem: prob };
    } catch (e) {
      return { ok: false, problem: 'JS 錯誤：' + e.message };
    } finally {
      if (run) run.stop();
      sim.destroy(); host.remove();
    }
  };
})(window);
