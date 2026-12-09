/* 虛擬 Excel 的操作處理：滑鼠（點選、拖曳選取、填滿控點、右鍵）、鍵盤（輸入、快速鍵）、功能區指令、對話框、
 * 檔案（儲存、另存、列印、開啟）、開關機與 Windows 桌面。
 * act(sim, 動作, 目標, 資訊) 只改狀態並重畫；事件（給題目引擎）由呼叫的地方送出。 */
(function (global) {
  'use strict';
  const Excel = global.Excel, X = global.XLCalc, M = global.XLModel;
  const { addr, colName, colNum, parseAddr, parseRange, rangeStr } = X;
  const MAXR = Excel.MAXR, MAXC = Excel.MAXC;

  const S = (sim) => M.cur(sim.st.wb);
  const render = (sim) => Excel.render(sim);
  const sizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];

  // ================================================================ 共用
  function pushUndo(sim) {
    const ui = sim.st.ui;
    ui.undo.push(JSON.stringify({ wb: sim.st.wb, sel: ui.sel, act: ui.act }));
    if (ui.undo.length > 40) ui.undo.shift();
    ui.redo = [];
    sim.st.file.dirty = true;
  }
  function undo(sim, redo) {
    const ui = sim.st.ui;
    const from = redo ? ui.redo : ui.undo, to = redo ? ui.undo : ui.redo;
    if (!from.length) return false;
    to.push(JSON.stringify({ wb: sim.st.wb, sel: ui.sel, act: ui.act }));
    const o = JSON.parse(from.pop());
    sim.st.wb = o.wb; ui.sel = o.sel; ui.act = o.act;
    M.recalc(sim.st.wb);
    sim.st.file.dirty = true;
    return true;
  }
  function changed(sim) { M.recalc(sim.st.wb); }
  function closePopups(ui) { ui.menu = null; ui.ctx = null; ui.flt = null; ui.chartEl = null; ui.dvList = null; ui.start = false; ui.power = false; }
  function msg(sim, text, extra) { sim.st.ui.dlg = Object.assign({ id: 'msg', text, v: {} }, extra || {}); }
  Excel.msg = msg;
  function selStr(ui) { return rangeStr(ui.sel); }
  const fullCol = (g) => g.r1 === 1 && g.r2 >= MAXR;
  const fullRow = (g) => g.c1 === 1 && g.c2 >= MAXC;
  function select(sim, g, act) {
    const ui = sim.st.ui;
    ui.sel = { r1: Math.min(g.r1, g.r2), c1: Math.min(g.c1, g.c2), r2: Math.max(g.r1, g.r2), c2: Math.max(g.c1, g.c2) };
    ui.act = act || { r: g.r1, c: g.c1 };
    ui.trace = null;
    scrollTo(sim, ui.act.r, ui.act.c);
  }
  function scrollTo(sim, r, c) {
    const ui = sim.st.ui, s = S(sim);
    const fz = s.freeze ? parseAddr(s.freeze) : { r: 1, c: 1 };
    if (r >= fz.r && r < ui.top) ui.top = r;
    if (c >= fz.c && c < ui.left) ui.left = c;
    const L = Excel.layout(sim);
    const lastR = L.rows.length ? L.rows[L.rows.length - 2 >= 0 ? L.rows.length - 2 : 0].r : r;
    if (r > lastR && r >= fz.r) ui.top = Math.max(fz.r, ui.top + (r - lastR));
    const lastC = L.cols.length ? L.cols[Math.max(0, L.cols.length - 2)].c : c;
    if (c > lastC && c >= fz.c) ui.left = Math.max(fz.c, ui.left + (c - lastC));
  }
  /** 工作表保護：所有儲存格要「沒鎖定」才能改 */
  function guard(sim, g) {
    const s = S(sim);
    if (!s.protect) return true;
    let ok = !!g;
    if (g) M.eachCell({ r1: g.r1, c1: g.c1, r2: Math.min(g.r2, g.r1 + 200), c2: Math.min(g.c2, g.c1 + 30) }, (r, c) => { if (M.style(s, addr(r, c)).lock !== false) ok = false; });
    if (ok) return true;
    msg(sim, '您嘗試變更的儲存格或圖表在受保護的工作表中。\n若要進行變更，請先到「校閱」→「取消保護工作表」。');
    sim.emit({ a: 'protected', t: 'sheet:' + s.name });
    return false;
  }
  function posOf(sim, t, below) {
    const el = Excel.findEl(sim, t);
    if (!el) return { x: 200, y: 200 };
    const r = el.getBoundingClientRect(), b = sim.box.getBoundingClientRect();
    const x = (r.left - b.left) / sim.scale, y = (r.top - b.top) / sim.scale;
    return below === false ? { x, y } : { x: Math.min(x, Excel.W - 260), y: Math.min(y + r.height / sim.scale + 2, Excel.H - 120) };
  }

  // ================================================================ 編輯儲存格
  function startEdit(sim, keep, via, text) {
    const ui = sim.st.ui, s = S(sim);
    if (!guard(sim, { r1: ui.act.r, c1: ui.act.c, r2: ui.act.r, c2: ui.act.c })) return false;
    closePopups(ui);
    const cur = M.inputText(s, addr(ui.act.r, ui.act.c));
    ui.edit = { r: ui.act.r, c: ui.act.c, sheet: s.name, text: text != null ? text : keep ? cur : '', via: via || 'cell', f2: !!keep, orig: cur };
    refsOfEdit(sim);
    return true;
  }
  Excel.startEdit = startEdit;
  function refsOfEdit(sim) {
    const e = sim.st.ui.edit;
    if (!e) return;
    e.refs = [];
    if (e.text[0] !== '=') return;
    for (const r of X.refsIn(e.text.slice(1))) {
      if (r.sheet && r.sheet !== S(sim).name) continue;
      if (!r.sheet && e.sheet !== S(sim).name) continue;
      const g = parseRange(r.text); if (g) e.refs.push(g);
    }
  }
  function canPoint(e) { return e && e.text[0] === '=' && /[=+\-*/^(,:&<>]$/.test(e.text.replace(/\s+$/, '')); }
  function pointRef(sim, g) {
    const e = sim.st.ui.edit, s = S(sim);
    let ref = rangeStr(g);
    if (s.name !== e.sheet) ref = (/^[\w㐀-鿿]+$/.test(s.name) ? s.name : "'" + s.name + "'") + '!' + ref;
    if (e.lastPoint && e.text.endsWith(e.lastPoint)) e.text = e.text.slice(0, e.text.length - e.lastPoint.length);
    e.text += ref;
    e.lastPoint = ref;
    refsOfEdit(sim);
  }
  /** 結束編輯並寫入儲存格；回傳 true＝寫入成功 */
  function commitEdit(sim, move) {
    const st = sim.st, ui = st.ui;
    const e = ui.edit;
    if (!e) return true;
    if (e.sheet !== S(sim).name) st.wb.active = st.wb.sheets.findIndex((x) => x.name === e.sheet);
    const s = S(sim);
    const a = addr(e.r, e.c);
    let text = e.text;
    if (text[0] === '=' && text.length > 1) {   // 和 Excel 一樣：自動補上少的右括號
      const open = (text.match(/\(/g) || []).length - (text.match(/\)/g) || []).length;
      if (open > 0 && open < 4 && !/"[^"]*$/.test(text)) text += ')'.repeat(open);
    }
    if (!M.dvCheck(st.wb, s, a, text)) {
      const rule = M.dvFor(s, a);
      ui.dlg = { id: 'dvfail', text: rule.msg || '此值不符合此儲存格定義的資料驗證限制。', v: {} };
      sim.emit({ a: 'dvfail', t: 'cell:' + a, cell: a, value: text });
      return false;
    }
    pushUndo(sim);
    const r = M.setInput(st.wb, s, a, text);
    if (!r.ok) {
      ui.undo.pop();
      msg(sim, '這個公式有問題：' + r.error + '\n\n（公式要以 = 開頭；函數的括號要成對；文字要用雙引號 " " 括起來）');
      sim.emit({ a: 'formulaError', t: 'cell:' + a, cell: a, value: text, error: r.error });
      return false;
    }
    ui.edit = null;
    changed(sim);
    if (ui.rec) ui.rec.steps.push({ cmd: 'input', dr: 0, dc: 0, text });
    for (const pv of st.wb.pivots) if (pv.src.startsWith(s.name + '!')) M.pivotRender(st.wb, pv);
    changed(sim);
    sim.emit({ a: 'edit', t: 'cell:' + a, cell: a, sheet: s.name, value: text });
    const d = { down: [1, 0], up: [-1, 0], right: [0, 1], left: [0, -1] }[move];
    if (d) {
      const g = ui.sel;
      const multi = g.r1 !== g.r2 || g.c1 !== g.c2;
      if (multi && move === 'down' && e.r < g.r2) { ui.act = { r: e.r + 1, c: e.c }; return true; }
      select(sim, { r1: Math.max(1, e.r + d[0]), c1: Math.max(1, e.c + d[1]), r2: Math.max(1, e.r + d[0]), c2: Math.max(1, e.c + d[1]) });
    } else select(sim, { r1: e.r, c1: e.c, r2: e.r, c2: e.c });
    return true;
  }
  Excel.commitEdit = commitEdit;
  function cancelEdit(sim) {
    const ui = sim.st.ui;
    if (ui.edit && ui.edit.sheet !== S(sim).name) sim.st.wb.active = sim.st.wb.sheets.findIndex((x) => x.name === ui.edit.sheet);
    ui.edit = null;
  }

  // ================================================================ 格式指令（巨集也會重播）
  function applyCmd(sim, cmd, arg, quiet) {
    const st = sim.st, ui = st.ui, s = S(sim);
    const g = ui.sel;
    const lim = { r1: g.r1, c1: g.c1, r2: Math.min(g.r2, Math.max(g.r1, M.maxRow(s) + 5)), c2: Math.min(g.c2, Math.max(g.c1, M.maxCol(s) + 3)) };
    if (!guard(sim, lim)) return false;
    pushUndo(sim);
    const cs = M.style(s, addr(ui.act.r, ui.act.c));
    const set = (p) => M.setStyle(s, lim, p);
    switch (cmd) {
      case 'bold': set({ b: cs.b ? undefined : true }); break;
      case 'italic': set({ i: cs.i ? undefined : true }); break;
      case 'underline': set({ u: cs.u ? undefined : true }); break;
      case 'alignL': set({ align: cs.align === 'left' ? undefined : 'left' }); break;
      case 'alignC': set({ align: cs.align === 'center' ? undefined : 'center' }); break;
      case 'alignR': set({ align: cs.align === 'right' ? undefined : 'right' }); break;
      case 'wrap': set({ wrap: cs.wrap ? undefined : true }); break;
      case 'size': set({ size: +arg }); break;
      case 'grow': { const i = sizes.indexOf(cs.size || 12); set({ size: sizes[Math.min(sizes.length - 1, (i < 0 ? 4 : i) + 1)] }); break; }
      case 'shrink': { const i = sizes.indexOf(cs.size || 12); set({ size: sizes[Math.max(0, (i < 0 ? 4 : i) - 1)] }); break; }
      case 'fill': { const hex = Excel.colorHex(arg); set({ fill: hex || undefined }); if (hex) ui.lastFill = hex; break; }
      case 'color': set({ color: Excel.colorHex(arg) || undefined }); break;
      case 'border': Excel.applyBorder(s, lim, arg || 'bottom'); break;
      case 'nf': set({ nf: arg === 'general' ? undefined : arg, dec: undefined }); break;
      case 'currency': set({ nf: 'acct', dec: undefined }); break;      // 功能區按鈕是「會計數字格式」
      case 'percent': set({ nf: 'percent', dec: undefined }); break;
      case 'comma': set({ nf: 'comma', dec: undefined }); break;
      case 'decInc': case 'decDec': {
        M.eachCell(lim, (r, c) => {
          const a = addr(r, c); const cell = s.cells[a];
          if (!cell || typeof cell.v !== 'number') return;
          const x = Object.assign({}, cell.s || {});
          let d = x.dec != null ? x.dec : ({ number: 2, currency: 0, acct: 0, comma: 0, percent: 0 }[x.nf || ''] ?? ((String(X.general(cell.v)).split('.')[1] || '').length));
          d = Math.max(0, Math.min(10, d + (cmd === 'decInc' ? 1 : -1)));
          if (!x.nf || x.nf === 'general') x.nf = 'number';
          x.dec = d; cell.s = x;
        });
        break;
      }
      case 'merge': {
        const key = rangeStr(lim);
        const ex = s.merges.findIndex((m) => { const q = parseRange(m); return q.r1 <= lim.r2 && q.r2 >= lim.r1 && q.c1 <= lim.c2 && q.c2 >= lim.c1; });
        if (arg === 'unmerge' || (arg !== 'across' && ex >= 0 && s.merges[ex] === key && arg !== 'merge')) { s.merges = s.merges.filter((m) => { const q = parseRange(m); return !(q.r1 <= lim.r2 && q.r2 >= lim.r1 && q.c1 <= lim.c2 && q.c2 >= lim.c1); }); break; }
        if (lim.r1 === lim.r2 && lim.c1 === lim.c2) break;
        let lost = false;
        M.eachCell(lim, (r, c) => { if ((r !== lim.r1 || c !== lim.c1) && M.val(s, addr(r, c)) != null && M.val(s, addr(r, c)) !== '') lost = true; });
        s.merges = s.merges.filter((m) => { const q = parseRange(m); return !(q.r1 <= lim.r2 && q.r2 >= lim.r1 && q.c1 <= lim.c2 && q.c2 >= lim.c1); });
        if (arg === 'across') for (let r = lim.r1; r <= lim.r2; r++) s.merges.push(rangeStr({ r1: r, c1: lim.c1, r2: r, c2: lim.c2 }));
        else s.merges.push(key);
        M.eachCell(lim, (r, c) => { if (r !== lim.r1 || c !== lim.c1) { const a = addr(r, c); if (s.cells[a]) { s.cells[a].v = null; delete s.cells[a].f; } } });
        if (arg !== 'merge' && arg !== 'across') M.setStyle(s, { r1: lim.r1, c1: lim.c1, r2: lim.r1, c2: lim.c1 }, { align: 'center' });
        if (lost && !quiet) msg(sim, '合併儲存格只會保留左上角的值，並捨棄其他值。');
        break;
      }
      case 'clear': if (arg !== 'notes') M.clearRange(s, lim, arg === 'formats' ? 'formats' : arg === 'all' ? 'all' : 'contents'); if (arg === 'notes' || arg === 'all') M.eachCell(lim, (r, c) => delete s.notes[addr(r, c)]); if (arg === 'all' || arg === 'formats') s.merges = s.merges.filter((m) => { const q = parseRange(m); return !(q.r1 >= lim.r1 && q.r2 <= lim.r2 && q.c1 >= lim.c1 && q.c2 <= lim.c2); }); break;
      default: ui.undo.pop(); return false;
    }
    changed(sim);
    if (ui.rec && cmd !== 'clear') ui.rec.steps.push({ cmd, arg });
    return true;
  }
  Excel.applyCmd = applyCmd;

  // ================================================================ 選取範圍以外的常用動作
  function region(sim) { const ui = sim.st.ui; const g = ui.sel; if (g.r1 !== g.r2 || g.c1 !== g.c2) { if (fullCol(g) || fullRow(g)) return M.region(S(sim), ui.act.r, ui.act.c); return Object.assign({}, g); } return M.region(S(sim), ui.act.r, ui.act.c); }
  function autoSum(sim, fn) {
    const st = sim.st, ui = st.ui, s = S(sim);
    const name = { sum: 'SUM', avg: 'AVERAGE', count: 'COUNT', max: 'MAX', min: 'MIN' }[fn || 'sum'];
    const g = ui.sel;
    const isNum = (r, c) => typeof M.val(s, addr(r, c)) === 'number';
    if (g.r1 === g.r2 && g.c1 === g.c2) {
      const r = ui.act.r, c = ui.act.c;
      let ref = '';
      if (r > 1 && isNum(r - 1, c)) { let k = r - 1; while (k > 1 && isNum(k - 1, c)) k--; ref = rangeStr({ r1: k, c1: c, r2: r - 1, c2: c }); }
      else if (c > 1 && isNum(r, c - 1)) { let k = c - 1; while (k > 1 && isNum(r, k - 1)) k--; ref = rangeStr({ r1: r, c1: k, r2: r, c2: c - 1 }); }
      if (!startEdit(sim, false, 'cell', '=' + name + '(' + ref + ')')) return;
      return;
    }
    if (!guard(sim, g)) return;
    for (let c = g.c1; c <= g.c2; c++) {
      const last = M.val(s, addr(g.r2, c));
      const rr = last == null || last === '' ? g.r2 : g.r2 + 1;
      const top = g.r1;
      if (rr - 1 < top) continue;
      pushUndo(sim);
      M.setInput(st.wb, s, addr(rr, c), '=' + name + '(' + rangeStr({ r1: top, c1: c, r2: rr - 1, c2: c }) + ')');
      changed(sim);
      sim.emit({ a: 'edit', t: 'cell:' + addr(rr, c), cell: addr(rr, c), sheet: s.name, value: '=' + name + '(' + rangeStr({ r1: top, c1: c, r2: rr - 1, c2: c }) + ')' });
    }
  }
  function doCopy(sim, cut) { const ui = sim.st.ui; ui.clip = M.copy(S(sim), clampUsed(sim, ui.sel), cut); }
  function clampUsed(sim, g) { const s = S(sim); return { r1: g.r1, c1: g.c1, r2: Math.min(g.r2, Math.max(g.r1, M.maxRow(s))), c2: Math.min(g.c2, Math.max(g.c1, M.maxCol(s))) }; }
  function doPaste(sim, mode) {
    const st = sim.st, ui = st.ui, s = S(sim);
    if (!ui.clip) return false;
    const h = ui.clip.cells.length, w = ui.clip.cells[0].length;
    const tg = mode === 'transpose' ? { r1: ui.act.r, c1: ui.act.c, r2: ui.act.r + w - 1, c2: ui.act.c + h - 1 } : { r1: ui.act.r, c1: ui.act.c, r2: ui.act.r + h - 1, c2: ui.act.c + w - 1 };
    if (!guard(sim, tg)) return false;
    pushUndo(sim);
    const g = M.paste(st.wb, s, ui.clip, ui.act.r, ui.act.c, mode);
    if (ui.clip.cut) ui.clip = null;
    changed(sim);
    select(sim, g, { r: g.r1, c: g.c1 });
    sim.emit({ a: 'paste', t: 'cell:' + addr(g.r1, g.c1), mode: mode || 'all', range: rangeStr(g) });
    return true;
  }
  function doSort(sim, dir, col) {
    const st = sim.st, ui = st.ui, s = S(sim);
    const g = region(sim);
    if (!guard(sim, g)) return;
    const header = M.hasHeader(s, g);
    pushUndo(sim);
    M.sort(s, g, [{ c: col || ui.act.c, dir }], header);
    changed(sim);
    for (const pv of st.wb.pivots) if (pv.src.startsWith(s.name + '!')) M.pivotRender(st.wb, pv);
    changed(sim);
    sim.emit({ a: 'sort', t: 'col:' + colName(col || ui.act.c), dir });
  }
  function toggleFilter(sim, on) {
    const s = S(sim), ui = sim.st.ui;
    if (s.af && on !== true) { pushUndo(sim); s.af = null; M.applyFilter(s); return; }
    if (s.af) return;
    const g = region(sim);
    if (g.r1 === g.r2 && g.c1 === g.c2 && M.val(s, addr(g.r1, g.c1)) == null) { msg(sim, '請先點選資料範圍裡的任何一個儲存格，再按「篩選」。'); return; }
    pushUndo(sim);
    s.af = { range: rangeStr(g), crit: {} };
    M.applyFilter(s);
    ui.tab = ui.tab === 'chart' ? 'data' : ui.tab;
  }
  function insertSheet(sim, before, name) {
    const wb = sim.st.wb;
    let n = wb.sheets.length + 1;
    while (wb.sheets.some((x) => x.name === '工作表' + n)) n++;
    const s = M.newSheet(name || '工作表' + n);
    const i = before ? wb.active : wb.active + 1;
    wb.sheets.splice(i, 0, s);
    wb.active = i;
    sim.st.ui.sel = { r1: 1, c1: 1, r2: 1, c2: 1 }; sim.st.ui.act = { r: 1, c: 1 }; sim.st.ui.top = 1; sim.st.ui.left = 1;
    return s;
  }
  function activateSheet(sim, i) {
    const st = sim.st, ui = st.ui;
    if (i < 0 || i >= st.wb.sheets.length) return;
    if (st.wb.active === i) return;
    st.wb.active = i;
    if (!ui.edit) { ui.sel = { r1: 1, c1: 1, r2: 1, c2: 1 }; ui.act = { r: 1, c: 1 }; }
    ui.top = 1; ui.left = 1; ui.chart = null; ui.trace = null; if (ui.tab === 'chart') ui.tab = 'home';
    const pv = st.wb.pivots.find((p) => p.sheet === S(sim).name);
    ui.pane = pv ? pv.id : null;
  }
  function validSheetName(sim, name, self) {
    if (!name || /[\\/?*[\]:]/.test(name) || name.length > 31) return '工作表名稱不可空白，也不能有 \\ / ? * [ ] : 這些符號。';
    if (sim.st.wb.sheets.some((x, i) => i !== self && x.name === name)) return '這個名稱已經有其他工作表在用了，請換一個名稱。';
    return '';
  }
  function renameSheet(sim, i, name) {
    const wb = sim.st.wb;
    const err = validSheetName(sim, name, i);
    if (err) { msg(sim, err); return false; }
    const old = wb.sheets[i].name;
    if (old === name) return true;
    pushUndo(sim);
    wb.sheets[i].name = name;
    const q = (n) => (/^[\w㐀-鿿]+$/.test(n) ? n : "'" + n + "'");
    for (const s of wb.sheets) for (const a of Object.keys(s.cells)) { const c = s.cells[a]; if (c.f && c.f.includes(old)) c.f = c.f.split(q(old) + '!').join(q(name) + '!').split("'" + old + "'!").join(q(name) + '!'); }
    for (const k of Object.keys(wb.names)) wb.names[k] = wb.names[k].replace(new RegExp('^\'?' + old.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\'?!'), q(name) + '!');
    for (const pv of wb.pivots) { if (pv.sheet === old) pv.sheet = name; if (pv.src.startsWith(old + '!')) pv.src = name + pv.src.slice(old.length); }
    changed(sim);
    sim.emit({ a: 'rename', t: 'sheet:' + name, from: old });
    return true;
  }
  function autoFitCol(s, c) {
    let w = 4;
    for (const a of Object.keys(s.cells)) {
      const p = parseAddr(a);
      if (p.c !== c) continue;
      if (s.merges.some((m) => { const q = parseRange(m); return q.c1 <= c && q.c2 >= c && q.c1 !== q.c2 && q.r1 <= p.r && q.r2 >= p.r; })) continue;
      const txt = M.display(s, a);
      const sz = (M.style(s, a).size || 12) / 12;
      const len = [...txt].reduce((t, ch) => t + (/[⺀-￿]/.test(ch) ? 2 : 1), 0) * sz;
      w = Math.max(w, len * 0.95 + 1.5);
    }
    s.cw[colName(c)] = Math.round(w * 10) / 10;
  }
  Excel.autoFitCol = autoFitCol;
  function nextChartPos(s, g) {
    let x = 0; for (let c = 1; c <= g.c2 + 1; c++) x += Excel.colW(s, c);
    let y = 0; for (let r = 1; r < g.r1; r++) y += Excel.rowH(s, r);
    return { x: Math.min(x + 10, 800), y: Math.max(10, y) };
  }
  function makeChart(sim, type) {
    const st = sim.st, ui = st.ui, s = S(sim);
    const g = region(sim);
    let any = false;
    M.eachCell(g, (r, c) => { if (typeof M.val(s, addr(r, c)) === 'number') any = true; });
    if (!any) { msg(sim, '請先選取要畫成圖表的資料範圍（要包含數字），再按圖表按鈕。'); return; }
    if (s.protect) { guard(sim, null); return; }
    pushUndo(sim);
    const p = nextChartPos(s, g);
    const ids = new Set(st.wb.sheets.flatMap((x) => x.charts.map((c) => c.id)));
    let n = 1;
    while (ids.has('ch' + n)) n++;
    const id = 'ch' + n;      // 新圖表依序是 ch1、ch2…（題目可以直接指定）
    const ch = { id, type, src: s.name + '!' + rangeStr(g), x: p.x, y: p.y, w: 440, h: 270, title: '', titleOn: true, legend: !(type === 'column' || type === 'bar' || type === 'line' || type === 'area') || g.c2 - g.c1 > 1 || type === 'pie' || type === 'doughnut', labels: false, axis: false, grid: true, trend: false, style: 1 };
    if (type === 'pie' || type === 'doughnut') ch.legend = true;
    s.charts.push(ch);
    ui.chart = id; ui.tab = 'chart';
    sim.emit({ a: 'chart', t: 'chart:' + id, type });
  }
  function curChart(sim) { const s = S(sim); return s.charts.find((x) => x.id === sim.st.ui.chart) || null; }
  function definedNameOk(n) { return /^[A-Za-z_㐀-鿿][\w.㐀-鿿]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) && !/^(TRUE|FALSE)$/i.test(n); }
  function absRef(s, g) { const q = /^[\w㐀-鿿]+$/.test(s.name) ? s.name : "'" + s.name + "'"; const a = (r, c) => '$' + colName(c) + '$' + r; return q + '!' + (g.r1 === g.r2 && g.c1 === g.c2 ? a(g.r1, g.c1) : a(g.r1, g.c1) + ':' + a(g.r2, g.c2)); }
  function headerName(s, g) {
    const above = g.r1 > 1 ? M.val(s, addr(g.r1 - 1, g.c1)) : null;
    if (typeof above === 'string' && g.c1 === g.c2) return above.replace(/\s/g, '');
    const v = M.val(s, addr(g.r1, g.c1));
    return typeof v === 'string' && g.r2 > g.r1 ? v.replace(/\s/g, '') : '';
  }
  function parseRefInput(sim, txt) {
    txt = String(txt || '').trim().replace(/^=/, '');
    const i = txt.lastIndexOf('!');
    const sh = i >= 0 ? M.sheet(sim.st.wb, txt.slice(0, i).replace(/^'|'$/g, '')) : S(sim);
    const g = parseRange(txt.slice(i + 1));
    return sh && g ? { s: sh, g } : null;
  }

  // ================================================================ 對話框
  function openDlg(sim, id, v, extra) {
    const ui = sim.st.ui;
    closePopups(ui);
    ui.dlg = Object.assign({ id, v: v || {} }, extra || {});
  }
  Excel.openDlg = openDlg;
  function dlgOk(sim) {
    const st = sim.st, ui = st.ui, d = ui.dlg, v = d.v, s = S(sim);
    const g = ui.sel;
    const close = () => { ui.dlg = null; };
    switch (d.id) {
      case 'fmt': {
        if (!guard(sim, g) && v.lock === undefined) { return; }
        pushUndo(sim);
        const p = { nf: v.nf === 'general' ? undefined : v.nf, dec: v.dec === '' || v.dec == null ? undefined : +v.dec, align: v.align || undefined, wrap: v.wrap ? true : undefined, b: v.b ? true : undefined, i: v.i ? true : undefined, size: v.size ? +v.size : undefined, color: Excel.colorHex(v.color) || undefined, fill: Excel.colorHex(v.fill) || undefined, lock: v.lock === false ? false : undefined };
        M.setStyle(s, clampUsed(sim, g), p);
        if (v.border) Excel.applyBorder(s, clampUsed(sim, g), v.border);
        const key = rangeStr(g);
        if (v.merge && !s.merges.includes(key) && (g.r1 !== g.r2 || g.c1 !== g.c2)) s.merges.push(key);
        if (!v.merge) s.merges = s.merges.filter((m) => m !== key);
        changed(sim); close(); return;
      }
      case 'width': case 'height': {
        const n = parseFloat(v.v);
        if (!(n >= 0 && n <= 255)) { msg(sim, '請輸入 0 到 255 之間的數字。'); return; }
        pushUndo(sim);
        if (d.id === 'width') for (let c = g.c1; c <= Math.min(g.c2, MAXC); c++) s.cw[colName(c)] = n;
        else for (let r = g.r1; r <= Math.min(g.r2, M.maxRow(s) + 20); r++) s.rh[r] = n;
        close(); return;
      }
      case 'cf': {
        pushUndo(sim);
        const rng = rangeStr(clampUsed(sim, g));
        s.cf.push({ range: rng, type: d.kind, v1: numOr(v.v1), v2: numOr(v.v2), fmt: v.fmt || 'red' });
        close(); sim.emit({ a: 'cf', t: 'cf:' + d.kind, range: rng }); return;
      }
      case 'dv': {
        pushUndo(sim);
        const rng = rangeStr(clampUsed(sim, g));
        s.dv = s.dv.filter((x) => x.range !== rng);
        if (v.type && v.type !== 'any') s.dv.push({ range: rng, type: v.type, op: v.op || 'between', v1: v.v1, v2: v.v2, list: v.list, msg: v.msg || '' });
        close(); return;
      }
      case 'sort': {
        const gg = d.g;
        const keys = [{ c: colNum(v.col1), dir: v.ord1 || 'asc' }];
        if (v.col2) keys.push({ c: colNum(v.col2), dir: v.ord2 || 'asc' });
        if (!guard(sim, gg)) return;
        pushUndo(sim);
        M.sort(s, gg, keys, v.header !== false);
        changed(sim); close();
        sim.emit({ a: 'sort', t: 'col:' + v.col1, dir: v.ord1 });
        return;
      }
      case 'fltnum': case 'top10': {
        pushUndo(sim);
        const cr = d.id === 'top10' ? { op: 'top', v1: +v.v1 || 10 } : { op: v.op, v1: numOr(v.v1) };
        if (d.id === 'fltnum' && d.two && v.v2 !== '' && v.v2 != null) Object.assign(cr, { op2: v.op2, v2: numOr(v.v2), or: v.andor === 'or' });
        s.af.crit[d.c] = cr;
        M.applyFilter(s); close();
        sim.emit({ a: 'filter', t: 'flt:' + colName(d.c) });
        return;
      }
      case 'goal': {
        const a = parseRefInput(sim, v.set), b = parseRefInput(sim, v.by);
        const to = parseFloat(v.to);
        if (!a || !b || isNaN(to)) { msg(sim, '請輸入正確的目標儲存格、目標值與變數儲存格。'); return; }
        const ac = a.s.cells[addr(a.g.r1, a.g.c1)];
        if (!ac || !ac.f) { msg(sim, '「目標儲存格」必須是含有公式的儲存格。'); return; }
        if (b.s.cells[addr(b.g.r1, b.g.c1)] && b.s.cells[addr(b.g.r1, b.g.c1)].f) { msg(sim, '「變數儲存格」必須是數值（不能是公式）。'); return; }
        pushUndo(sim);
        const r = M.goalSeek(st.wb, a.s.name, addr(a.g.r1, a.g.c1), to, b.s.name, addr(b.g.r1, b.g.c1));
        ui.dlg = null;
        msg(sim, r.ok ? '目標搜尋已找到一個解答。\n目標值：' + to + '\n變數儲存格 ' + addr(b.g.r1, b.g.c1) + ' ＝ ' + X.general(r.value) : '找不到解答，請換一個目標值或變數儲存格。', { title: '目標搜尋狀態' });
        changed(sim);
        sim.emit({ a: 'goal', t: 'cell:' + addr(b.g.r1, b.g.c1) });
        return;
      }
      case 'sub': {
        const gg = d.g;
        if (!guard(sim, gg)) return;
        pushUndo(sim);
        M.subtotal(st.wb, s, gg, colNum(v.by), v.fn || 'sum', [colNum(v.col)]);
        changed(sim); close();
        select(sim, { r1: gg.r1, c1: gg.c1, r2: gg.r1, c2: gg.c1 });
        sim.emit({ a: 'subtotal', t: 'rb:subtotal' });
        return;
      }
      case 'pivot': {
        const p = parseRefInput(sim, v.range);
        if (!p || p.g.r2 <= p.g.r1) { msg(sim, '資料來源參照無效：請選取包含標題列的資料範圍（例如 A1:D20）。'); return; }
        pushUndo(sim);
        const src = p.s.name + '!' + rangeStr(p.g);
        let ts = s;
        if (v.where !== 'here') ts = insertSheet(sim, true);
        const id = 'pv' + (st.wb.pivots.length + 1) + Date.now().toString(36).slice(-3);
        const at = v.where === 'here' ? addr(1, M.maxCol(s) + 2) : 'A3';
        const pv = { id, src, sheet: ts.name, at, rows: [], cols: [], vals: [], filter: {} };
        st.wb.pivots.push(pv);
        M.pivotRender(st.wb, pv); changed(sim);
        ui.dlg = null; ui.pane = id;
        const pa = parseAddr(at); select(sim, { r1: pa.r, c1: pa.c, r2: pa.r, c2: pa.c });
        sim.emit({ a: 'pivot', t: 'pivot:' + id });
        return;
      }
      case 'name': {
        const n = String(v.name || '').trim();
        if (!definedNameOk(n)) { msg(sim, '您輸入的名稱無效。\n名稱不能有空白、不能像儲存格位址（例如 A1），開頭要是文字或底線。'); return; }
        const p = parseRefInput(sim, v.ref);
        if (!p) { msg(sim, '「參照到」的範圍不正確。'); return; }
        pushUndo(sim);
        st.wb.names[n] = absRef(p.s, p.g);
        changed(sim); close();
        sim.emit({ a: 'name', t: 'name:' + n });
        return;
      }
      case 'note': {
        const a = addr(ui.act.r, ui.act.c);
        pushUndo(sim);
        if (v.text) s.notes[a] = String(v.text); else delete s.notes[a];
        close(); sim.emit({ a: 'note', t: 'cell:' + a }); return;
      }
      case 'protect': pushUndo(sim); s.protect = { pw: String(v.pw || '') }; close(); sim.emit({ a: 'protect', t: 'sheet:' + s.name }); return;
      case 'unprotect':
        if (String(v.pw || '') !== s.protect.pw) { msg(sim, '您提供的密碼不正確。請確認 CAPS LOCK 鍵已關閉，並使用正確的大小寫。'); return; }
        pushUndo(sim); s.protect = null; close(); sim.emit({ a: 'unprotect', t: 'sheet:' + s.name }); return;
      case 'replace': case 'find': case 'namemgr': close(); return;
      case 'goto': { const p = parseRefInput(sim, v.ref) || (st.wb.names[v.ref] && parseRefInput(sim, st.wb.names[v.ref])); if (!p) { msg(sim, '參照位址不正確。'); return; } activateSheet(sim, st.wb.sheets.indexOf(p.s)); select(sim, p.g); close(); return; }
      case 'hf': pushUndo(sim); s.print.header = v.header || ''; s.print.footer = v.footer || ''; close(); return;
      case 'pagesetup': pushUndo(sim); Object.assign(s.print, { orient: v.orient, margins: v.margins, fit: v.fit, header: v.header || '', footer: v.footer || '' }); close(); return;
      case 'macro': {
        const n = String(v.name || '').trim();
        if (!/^[A-Za-z_㐀-鿿][\w㐀-鿿]*$/.test(n)) { msg(sim, '巨集名稱無效：開頭要是文字，不能有空白或符號。'); return; }
        ui.rec = { name: n, steps: [] }; close();
        sim.emit({ a: 'macroRec', t: 'macro:' + n });
        return;
      }
      case 'ctitle': { const ch = curChart(sim); if (ch) { pushUndo(sim); ch.title = String(v.text || ''); ch.titleOn = true; } close(); return; }
      case 'table': {
        const p = parseRefInput(sim, v.range);
        if (!p) { msg(sim, '參照不正確。'); return; }
        pushUndo(sim);
        s.tables = s.tables.filter((t) => t.range !== rangeStr(p.g));
        s.tables.push({ range: rangeStr(p.g), style: d.style || 'blue', header: v.header !== false, name: '表格' + (s.tables.length + 1) });
        s.af = { range: rangeStr(p.g), crit: {} }; M.applyFilter(s);
        close(); sim.emit({ a: 'table', t: 'table' }); return;
      }
      case 'ins': case 'del': {
        const mode = v.mode;
        close();
        if (mode === 'row' || mode === 'col') return rowColOp(sim, d.id === 'ins' ? 'insert' : 'delete', mode);
        pushUndo(sim);
        shiftCells(s, g, d.id === 'ins' ? mode : mode === 'up' ? 'up' : 'left', d.id === 'ins');
        changed(sim); return;
      }
      case 'zoom': S(sim).zoom = +v.v || 100; close(); return;
      case 'fx': { const fn = v.fn; close(); if (fn) startEdit(sim, false, 'cell', '=' + fn + '('); return; }
      case 'chartmove': {
        const ch = curChart(sim);
        const n = String(v.name || '').trim() || '圖表1';
        const err = validSheetName(sim, n, -1);
        if (err) { msg(sim, err); return; }
        if (!ch) { close(); return; }
        pushUndo(sim);
        s.charts = s.charts.filter((x) => x !== ch);
        const ns = insertSheet(sim, true, n);
        Object.assign(ch, { x: 10, y: 10, w: 900, h: 430 });
        ns.charts.push(ch); ns.grid = false;
        ui.chart = ch.id; close(); return;
      }
      case 'tabcolor': pushUndo(sim); s.tab = Excel.colorHex(v.color) || null; close(); return;
      case 'rename': if (renameSheet(sim, st.wb.active, String(v.name || '').trim())) close(); return;
      case 'dedupe': {
        const gg = d.g; const c = colNum(v.col);
        pushUndo(sim);
        const seen = new Set(); const keep = [];
        const header = M.hasHeader(s, gg);
        for (let r = gg.r1 + (header ? 1 : 0); r <= gg.r2; r++) { const k = String(M.val(s, addr(r, c))); if (!seen.has(k)) { seen.add(k); keep.push(r); } }
        const removed = gg.r2 - gg.r1 + 1 - (header ? 1 : 0) - keep.length;
        const rows = keep.map((r) => { const o = []; for (let cc = gg.c1; cc <= gg.c2; cc++) o.push(s.cells[addr(r, cc)] || null); return o; });
        for (let r = gg.r1 + (header ? 1 : 0); r <= gg.r2; r++) for (let cc = gg.c1; cc <= gg.c2; cc++) delete s.cells[addr(r, cc)];
        rows.forEach((o, i) => o.forEach((cell, j) => { if (cell) s.cells[addr(gg.r1 + (header ? 1 : 0) + i, gg.c1 + j)] = cell; }));
        changed(sim);
        ui.dlg = null; msg(sim, '找到並移除了 ' + removed + ' 個重複值，保留了 ' + keep.length + ' 個唯一值。');
        sim.emit({ a: 'dedupe', t: 'rb:dedupe' });
        return;
      }
      default: close();
    }
  }
  function numOr(x) { if (x == null || x === '') return x; const n = parseFloat(String(x).replace(/,/g, '')); return isNaN(n) || String(n) !== String(x).replace(/,/g, '').replace(/\.0+$/, '').replace(/^\+/, '') && !/^[\d.,]+$/.test(String(x)) ? x : n; }
  function shiftCells(s, g, mode, ins) {
    const h = g.r2 - g.r1 + 1, w = g.c2 - g.c1 + 1;
    const out = {};
    for (const a of Object.keys(s.cells)) {
      const p = parseAddr(a);
      let r = p.r, c = p.c;
      if ((mode === 'down' || mode === 'up') && c >= g.c1 && c <= g.c2 && r >= g.r1) { if (!ins && r <= g.r2) continue; r += ins ? h : -h; }
      if ((mode === 'right' || mode === 'left') && r >= g.r1 && r <= g.r2 && c >= g.c1) { if (!ins && c <= g.c2) continue; c += ins ? w : -w; }
      out[addr(r, c)] = s.cells[a];
    }
    s.cells = out;
  }
  function rowColOp(sim, op, kind) {
    const st = sim.st, ui = st.ui, s = S(sim);
    const g = ui.sel;
    if (s.protect) { guard(sim, null); return; }
    pushUndo(sim);
    if (kind === 'row') { const n = Math.min(g.r2, fullRow(g) ? g.r2 : M.maxRow(s) + 1, MAXR) - g.r1 + 1; M.shift(st.wb, s, 'row', g.r1, op === 'insert' ? n : -n); }
    else { const n = Math.min(g.c2, fullCol(g) ? g.c2 : M.maxCol(s) + 1, MAXC) - g.c1 + 1; M.shift(st.wb, s, 'col', g.c1, op === 'insert' ? n : -n); }
    changed(sim);
    sim.emit({ a: op === 'insert' ? 'insert' : 'delete', t: kind + ':' + (kind === 'row' ? g.r1 : colName(g.c1)), kind });
  }

  // ================================================================ 檔案
  function saveFile(sim, name, ext) {
    const st = sim.st;
    name = String(name == null ? st.file.name : name).trim();
    ext = ext || st.file.ext || 'xlsx';
    if (!name || /[\\/:*?"<>|]/.test(name)) { msg(sim, '檔案名稱不可以空白，也不能有 \\ / : * ? " < > | 這些符號。'); return false; }
    if (ext === 'xlsx' && Object.keys(st.wb.macros || {}).length) {
      msg(sim, '下列功能無法儲存在沒有巨集的活頁簿中：VB 專案（巨集）。\n要保留巨集，請在「檔案類型」選「Excel 啟用巨集的活頁簿 (*.xlsm)」。', { title: 'Microsoft Excel' });
      sim.emit({ a: 'macroLost', t: 'bs:type' });
      return false;
    }
    if (ext === 'pdf' || ext === 'csv') {
      st.files[name + '.' + ext] = M.clone(st.wb);
      st.exported = { name, ext };
      st.ui.bs = null;
      sim.emit({ a: 'save', t: 'file:' + name + '.' + ext, name, ext });
      return true;
    }
    st.file = { name, ext, saved: true, dirty: false, folder: st.file.folder || '文件' };
    st.files[name + '.' + ext] = M.clone(st.wb);
    if (!(st.recent || []).includes(name + '.' + ext)) (st.recent = st.recent || []).unshift(name + '.' + ext);
    st.ui.bs = null;
    sim.emit({ a: 'save', t: 'file:' + name + '.' + ext, name, ext });
    const pend = st.pending; st.pending = null;
    if (pend) afterClose(sim, pend);
    return true;
  }
  function save(sim) {
    const st = sim.st;
    if (st.file.saved) return saveFile(sim, st.file.name, st.file.ext);
    st.ui.bs = { page: 'saveas' };
    closePopups(st.ui);
    return false;
  }
  function openBook(sim, wb, name, ext, saved) {
    const st = sim.st;
    st.wb = wb; M.recalc(wb);
    st.file = { name, ext: ext || 'xlsx', saved: !!saved, dirty: false, folder: '文件' };
    st.ui = Object.assign(Excel.freshState().ui, { tab: 'home' });
    st.scene = 'excel'; st.open = true;
  }
  function closeExcel(sim, then) {
    const st = sim.st;
    if (st.scene === 'excel' && st.file.dirty) { st.pending = then; st.ui.dlg = { id: 'close', v: {} }; return; }
    afterClose(sim, then);
  }
  function afterClose(sim, then) {
    const st = sim.st;
    st.open = false; st.ui.dlg = null; st.ui.bs = null;
    if (then === 'book') { st.scene = 'xlstart'; st.open = true; }
    else st.scene = 'desk';
    if (then === 'shutdown' || then === 'restart') power(sim, then);
    sim.emit({ a: 'scene', t: 'scene:' + st.scene });
  }
  function power(sim, what) {
    const st = sim.st;
    if (what !== 'boot' && st.open && st.scene === 'excel' && st.file.dirty) { st.ui.start = false; closeExcel(sim, what); return; }
    st.ui.start = false; st.ui.power = false;
    const later = (fn, ms) => { if (sim.fast) fn(); else sim.timer = setTimeout(() => { if (!sim.dead) { fn(); render(sim); } }, ms); };
    if (what === 'boot') { st.scene = 'boot'; later(() => { st.scene = 'lock'; sim.emit({ a: 'scene', t: 'scene:lock' }); }, 1400); }
    else if (what === 'shutdown') { st.open = false; st.scene = 'shut'; later(() => { st.scene = 'off'; sim.emit({ a: 'scene', t: 'scene:off' }); }, 1400); }
    else if (what === 'restart') { st.open = false; st.scene = 'shut'; later(() => { st.scene = 'boot'; later(() => { st.scene = 'lock'; sim.emit({ a: 'scene', t: 'scene:lock' }); }, 1200); }, 1000); }
    else if (what === 'sleep') { st.scene = 'lock'; }
    sim.emit({ a: 'scene', t: 'scene:' + st.scene });
  }

  // ================================================================ 主要的動作處理
  function act(sim, a, t, info) {
    info = info || {};
    const st = sim.st, ui = st.ui;
    if (!t) return;
    const [k0, k1, k2] = t.split(':');
    // ---- 開關機與桌面
    if (st.scene === 'off') {
      if (t === 'hw:power' && a === 'click') power(sim, 'boot');
      render(sim); return;
    }
    if (st.scene === 'lock') { if (a === 'click' || a === 'key') { st.scene = 'desk'; sim.emit({ a: 'scene', t: 'scene:desk' }); } render(sim); return; }
    if (st.scene === 'boot' || st.scene === 'shut') return;
    if (t === 'tb:start' && a === 'click') { ui.start = !ui.start; ui.power = false; render(sim); return; }
    if (t === 'start:power') { ui.power = !ui.power; render(sim); return; }
    if (k0 === 'power') { power(sim, k1); render(sim); return; }
    if (t === 'start:excel' || (t === 'desk:excel' && a === 'dblclick') || (t === 'tb:excel' && a === 'click')) {
      ui.start = false;
      if (st.open && st.min) { st.min = false; st.scene = st.minScene || 'excel'; }
      else if (!st.open) { st.scene = 'xlstart'; st.open = true; }
      sim.emit({ a: 'open', t: 'app:excel' });
      render(sim); return;
    }
    if (k0 === 'start' || k0 === 'desk') { ui.start = false; ui.deskSel = t; render(sim); return; }
    if (t === 'win:min') { st.min = true; st.minScene = st.scene; st.scene = 'desk'; render(sim); return; }
    if (t === 'xl:close') { closeExcel(sim, 'exit'); render(sim); return; }
    if (st.scene === 'desk') { ui.start = false; render(sim); return; }
    if (st.scene === 'xlstart') {
      if (t === 'xl:blank' || t === 'xl:new') openBook(sim, M.newBook(), '活頁簿1', 'xlsx', false);
      else if (k0 === 'xl' && k1 === 'tpl') openBook(sim, Excel.buildBook(Excel.TEMPLATES[k2]), k2, 'xlsx', false);
      else if (k0 === 'xl' && k1 === 'recent') { const f = st.files[t.slice(10)]; if (f) openBook(sim, M.clone(f), t.slice(10).replace(/\.\w+$/, ''), (/\.(\w+)$/.exec(t) || [])[1], true); }
      render(sim); return;
    }
    // ---- 對話框
    if (ui.dlg) {
      const d = ui.dlg;
      if (k0 !== 'dlg' && a !== 'key') { if (a === 'click') sim.say && 0; return; }
      if (k0 === 'dlg') {
        if (a === 'set') {
          if (d.v && k2 && !['ok', 'cancel'].includes(k2)) { d.v[k2] = info.value; if (info.rerender !== false) render(sim); }
          return;
        }
        if (a !== 'click') return;
        if (k1 === 'msg') { const kind = d.kind; ui.dlg = null; if (kind === 'delSheet' && k2 === 'ok') deleteSheet(sim, true); render(sim); return; }
        if (k1 === 'close') {
          if (k2 === 'cancel') { st.pending = null; ui.dlg = null; }
          else if (k2 === 'nosave') { st.file.dirty = false; ui.dlg = null; afterClose(sim, st.pending); st.pending = null; }
          else { ui.dlg = null; const p = st.pending; if (st.file.saved) { saveFile(sim, st.file.name, st.file.ext); if (st.pending === p && p) { st.pending = null; afterClose(sim, p); } } else { ui.bs = { page: 'saveas' }; } }
          render(sim); return;
        }
        if (k1 === 'dvfail') { ui.dlg = null; if (k2 === 'cancel') cancelEdit(sim); render(sim); return; }
        if (k2 === 'cancel') { ui.dlg = null; render(sim); return; }
        if (k2 === 'ok') { dlgOk(sim); render(sim); return; }
        if (k1 === 'sort' && k2 === 'add') { d.levels2 = true; if (!d.v.col2) d.v.col2 = ''; render(sim); return; }
        if (k1 === 'find' && k2 === 'next') { findNext(sim, d.v.what); render(sim); return; }
        if (k1 === 'replace' && k2 === 'all') { replaceAll(sim, d.v.what, d.v.with); render(sim); return; }
        if (k1 === 'macrorun' && k2 === 'run') { const n = d.v.name || Object.keys(st.wb.macros)[0]; ui.dlg = null; runMacro(sim, n); render(sim); return; }
      }
      if (a === 'key' && info.keys === 'esc') { if (ui.dlg.id === 'dvfail') cancelEdit(sim); ui.dlg = null; render(sim); }
      if (a === 'key' && info.keys === 'enter' && ui.dlg && !['msg', 'close', 'dvfail'].includes(ui.dlg.id)) { dlgOk(sim); render(sim); }
      else if (a === 'key' && info.keys === 'enter' && ui.dlg && ui.dlg.id === 'msg') { ui.dlg = null; render(sim); }
      return;
    }
    // ---- 後台（檔案索引標籤）
    if (ui.bs) {
      if (a === 'set') { if (t === 'bs:name') ui.bs.name = info.value; else if (t === 'bs:type') ui.bs.type = info.value; else if (t === 'bs:copies') ui.bs.copies = +info.value; else if (k0 === 'bs' && ['orient', 'margins', 'fit'].includes(k1)) { S(sim).print[k1] = info.value; st.file.dirty = true; if (info.rerender !== false) render(sim); } return; }
      if (a !== 'click' && a !== 'key') return;
      if (a === 'key') { if (info.keys === 'esc') ui.bs = null; else if (info.keys === 'enter' && ui.bs.page === 'saveas') saveFile(sim, ui.bs.name != null ? ui.bs.name : st.file.name, ui.bs.type || st.file.ext); render(sim); return; }
      if (t === 'bs:back') ui.bs = null;
      else if (t === 'bs:save') { if (st.file.saved) saveFile(sim); else ui.bs = { page: 'saveas' }; }
      else if (t === 'bs:dosave') saveFile(sim, ui.bs.name != null ? ui.bs.name : st.file.name, ui.bs.type || st.file.ext);
      else if (t === 'bs:doprint') { st.printed++; const s = S(sim); st.lastPrint = Object.assign({ sheet: s.name, copies: ui.bs.copies || 1 }, s.print); ui.bs = null; sim.emit({ a: 'print', t: 'bs:doprint' }); Excel.say(sim, '🖨 已送到印表機', 2500); }
      else if (t === 'bs:close') { ui.bs = null; closeExcel(sim, 'book'); }
      else if (t === 'bs:blank') openBook(sim, M.newBook(), '活頁簿' + (Object.keys(st.files).length + 2), 'xlsx', false);
      else if (k0 === 'bs' && k1 === 'tpl') openBook(sim, Excel.buildBook(Excel.TEMPLATES[k2]), k2, 'xlsx', false);
      else if (k0 === 'bs' && k1 === 'file') { const n = t.slice(8); const f = st.files[n]; if (f) openBook(sim, M.clone(f), n.replace(/\.\w+$/, ''), (/\.(\w+)$/.exec(n) || [])[1], true); }
      else if (['info', 'new', 'open', 'saveas', 'print'].includes(k1)) ui.bs = { page: k1 };
      render(sim); return;
    }
    // ---- 編輯中
    const e = ui.edit;
    if (e) {
      if (t === 'fbar:cancel') { cancelEdit(sim); render(sim); return; }
      if (t === 'fbar:ok') { commitEdit(sim, null); render(sim); return; }
      if ((k0 === 'cell' || k0 === 'col' || k0 === 'row') && (a === 'click' || a === 'drag') && canPoint(e)) {
        let g = k0 === 'cell' ? parseRange(k1) : k0 === 'col' ? { r1: 1, c1: colNum(k1), r2: MAXR, c2: colNum(k1) } : { r1: +k1, c1: 1, r2: +k1, c2: MAXC };
        if (a === 'drag' && info.to) { const h2 = parseRange(info.to.split(':')[1]); if (h2) g = { r1: Math.min(g.r1, h2.r1), c1: Math.min(g.c1, h2.c1), r2: Math.max(g.r2, h2.r2), c2: Math.max(g.c2, h2.c2) }; }
        if (k0 === 'col') { e.lastPoint = null; pointRefText(sim, k1 + ':' + (a === 'drag' && info.to ? info.to.split(':')[1] : k1)); }
        else pointRef(sim, g);
        render(sim); return;
      }
      if (k0 === 'sheet' && k1 !== 'add' && a === 'click' && e.text[0] === '=') {
        const i = st.wb.sheets.findIndex((x) => x.name === t.slice(6));
        if (i >= 0) { st.wb.active = i; e.lastPoint = null; }
        render(sim); return;
      }
      if (t === 'editor' || t === 'fbar' || t === 'ime') return;
      if (a === 'key') { /* 由 onKey 處理 */ }
      else if (!commitEdit(sim, null)) { render(sim); return; }
    }
    // ---- 選單、右鍵、篩選選單
    if (k0 === 'menu') { ui.menu = null; doMenu(sim, k1, k2); render(sim); return; }
    if (k0 === 'color') { const m = ui.menu; ui.menu = null; ui.ctx = null; if (m && m.id === 'tabcolor') { pushUndo(sim); S(sim).tab = Excel.colorHex(k1) || null; } else applyCmd(sim, m && m.id === 'fcolor' ? 'color' : 'fill', k1); render(sim); return; }
    if (k0 === 'ctx') { const c = ui.ctx; ui.ctx = null; doCtx(sim, t.slice(4), c); render(sim); return; }
    if (k0 === 'flt' && ui.flt && !(k1 && /^[A-Z]{1,3}$/.test(k1))) { doFilterMenu(sim, t); render(sim); return; }
    if (k0 === 'chartel') { const ch = curChart(sim); if (ch) { pushUndo(sim); if (k1 === 'title') ch.titleOn = ch.titleOn === false; else ch[k1] = !ch[k1]; sim.emit({ a: 'chartel', t, on: k1 === 'title' ? ch.titleOn : ch[k1] }); } render(sim); return; }
    if (k0 === 'dvopt') { ui.dvList = null; const s = S(sim); const aa = addr(ui.act.r, ui.act.c); if (guard(sim, ui.sel)) { pushUndo(sim); M.setInput(st.wb, s, aa, t.slice(6)); changed(sim); sim.emit({ a: 'edit', t: 'cell:' + aa, cell: aa, sheet: s.name, value: t.slice(6) }); } render(sim); return; }
    if (k0 === 'pv') { doPivot(sim, t, info); render(sim); return; }
    if (a === 'click' && !(k0 === 'flt' && /^[A-Z]{1,3}$/.test(k1 || '')) && k0 !== 'chartbtn') { const had = ui.menu || ui.ctx || ui.flt || ui.chartEl || ui.dvList; closePopups(ui); if (had && k0 !== 'rb' && k0 !== 'tab' && k0 !== 'cell' && k0 !== 'col' && k0 !== 'row' && k0 !== 'sheet' && k0 !== 'chart') { render(sim); return; } }
    if (a === 'rclick') closePopups(ui);

    // ---- 各種目標
    switch (k0) {
      case 'tab':
        if (k1 === 'file') { ui.bs = { page: 'info' }; } else ui.tab = k1;
        break;
      case 'qa':
        if (k1 === 'save') save(sim);
        else if (k1 === 'undo') undo(sim);
        else if (k1 === 'redo') undo(sim, true);
        break;
      case 'rb':
        if (a === 'dblclick' && t === 'rb:painter') { const s0 = S(sim); ui.painter = { s: M.clone(M.style(s0, addr(ui.act.r, ui.act.c))), lock: true }; break; }   // 連按兩下：可以連續刷好幾次，按 Esc 結束
        doRibbon(sim, t.slice(3), info); break;
      case 'cell': case 'col': case 'row': case 'all': onGrid(sim, a, t, info); break;
      case 'fill': if (a === 'drag' && info.to) doFill(sim, info.to); else if (a === 'dblclick') doFillDouble(sim); break;
      case 'coledge': case 'rowedge': {
        const s = S(sim);
        if (a === 'dblclick') { pushUndo(sim); if (k0 === 'coledge') { const cols = ui.sel.c1 <= colNum(k1) && ui.sel.c2 >= colNum(k1) && fullCol(ui.sel) ? range(ui.sel.c1, ui.sel.c2) : [colNum(k1)]; for (const c of cols) autoFitCol(s, c); } else delete s.rh[k1]; sim.emit({ a: 'autofit', t }); }
        else if (a === 'drag' && info.dx != null) { pushUndo(sim); if (k0 === 'coledge') { const c = colNum(k1); s.cw[k1] = Math.max(0, Math.round(((s.cw[k1] != null ? s.cw[k1] : 10) + info.dx / 8 / ((s.zoom || 100) / 100)) * 10) / 10); if (!s.cw[k1]) { s.hc[k1] = true; delete s.cw[k1]; } void c; } else { s.rh[k1] = Math.max(0, Math.round(((s.rh[k1] != null ? s.rh[k1] : 18) + (info.dy || 0) * 0.75) * 10) / 10); } }
        break;
      }
      case 'sheet': {
        if (k1 === 'add') { pushUndo(sim); insertSheet(sim, false); sim.emit({ a: 'sheetAdd', t }); break; }
        const name = t.slice(6);
        const i = st.wb.sheets.findIndex((x) => x.name === name);
        if (i < 0) break;
        if (a === 'click') activateSheet(sim, i);
        else if (a === 'dblclick') { activateSheet(sim, i); ui.renaming = i; }
        else if (a === 'rclick') { activateSheet(sim, i); ui.ctx = { kind: 'sheet', x: info.x != null ? info.x : posOf(sim, t, false).x, y: Math.max(40, (info.y != null ? info.y : posOf(sim, t, false).y) - 230) }; }
        else if (a === 'drag' && info.to && info.to.startsWith('sheet:')) { const j = st.wb.sheets.findIndex((x) => x.name === info.to.slice(6)); if (j >= 0 && j !== i) { pushUndo(sim); const [sh] = st.wb.sheets.splice(i, 1); st.wb.sheets.splice(j, 0, sh); st.wb.active = j; } }
        break;
      }
      case 'sheetname':
        if (a === 'set') { ui.renameText = info.value; return; }
        if (a === 'commit') { const i = ui.renaming; ui.renaming = null; if (i != null) renameSheet(sim, i, String(info.value != null ? info.value : ui.renameText || '').trim()); }
        break;
      case 'namebox': if (a === 'commit') nameBox(sim, info.value); break;
      case 'fbar': if (a === 'click' || a === 'focus') { if (!ui.edit) startEdit(sim, true, 'fbar'); } break;
      case 'fx': if (a === 'click') openDlg(sim, 'fx', { fn: 'SUM' }); break;
      case 'flt': if (a === 'click') openFilterMenu(sim, colNum(k1), t); break;
      case 'dvdrop': ui.dvList = posOf(sim, 'cell:' + addr(ui.act.r, ui.act.c)); break;
      case 'chart': {
        const s = S(sim);
        const ch = s.charts.find((x) => x.id === k1);
        if (!ch) break;
        ui.chart = ch.id;
        if (a === 'click' && ui.tab !== 'chart') ui.tab = 'chart';
        if (a === 'dblclick' && k2 === 'title') openDlg(sim, 'ctitle', { text: typeof ch.title === 'string' ? ch.title : '' });
        if (a === 'rclick') ui.ctx = { kind: 'chart', x: info.x || ch.x + 100, y: info.y || ch.y + 200 };
        if (a === 'drag' && (info.dx || info.dy)) { pushUndo(sim); ch.x = Math.max(0, ch.x + (info.dx || 0)); ch.y = Math.max(0, ch.y + (info.dy || 0)); }
        break;
      }
      case 'chartbtn': ui.chartEl = ui.chartEl ? null : posOf(sim, 'chartbtn:el'); if (ui.chartEl) ui.chartEl.x = Math.min(ui.chartEl.x + 30, Excel.W - 200); break;
      case 'outline': { const s = S(sim); M.outline(s, +k1); break; }
      case 'zoom': { const s = S(sim); s.zoom = Math.max(10, Math.min(400, (s.zoom || 100) + (k1 === '+' ? 10 : -10))); sim.emit({ a: 'zoom', t, value: s.zoom }); break; }
      case 'scroll': { const s = S(sim); if (k1 === 'down') ui.top += 5; else if (k1 === 'up') ui.top = Math.max(1, ui.top - 5); else if (k1 === 'right') ui.left += 3; else ui.left = Math.max(1, ui.left - 3); void s; break; }
      case 'macro': if (k1 === 'stop') stopMacro(sim); break;
      case 'key': break;
      default: break;
    }
    if (a === 'key') onKey(sim, info.keys);
    render(sim);
  }
  Excel.act = act;
  function range(a, b) { const o = []; for (let i = a; i <= b; i++) o.push(i); return o; }
  function pointRefText(sim, txt) { const e = sim.st.ui.edit; e.text += txt; e.lastPoint = txt; refsOfEdit(sim); }

  // ---------------------------------------------------------------- 表格區域的滑鼠
  function onGrid(sim, a, t, info) {
    const st = sim.st, ui = st.ui, s = S(sim);
    const [k0, k1] = t.split(':');
    const cellG = (tt) => { const [p, q] = tt.split(':'); if (p === 'cell') return parseRange(q); if (p === 'col') return { r1: 1, c1: colNum(q), r2: MAXR, c2: colNum(q) }; if (p === 'row') return { r1: +q, c1: 1, r2: +q, c2: MAXC }; if (p === 'all') return { r1: 1, c1: 1, r2: MAXR, c2: MAXC }; return null; };
    let g = cellG(t);
    if (!g) return;
    if (ui.chart) { ui.chart = null; if (ui.tab === 'chart') ui.tab = 'home'; }
    if (a === 'drag' && info.to) { const h2 = cellG(info.to); if (h2) g = { r1: Math.min(g.r1, h2.r1), c1: Math.min(g.c1, h2.c1), r2: Math.max(g.r2, h2.r2), c2: Math.max(g.c2, h2.c2) }; }
    const inSel = (x) => x.r1 >= ui.sel.r1 && x.r2 <= ui.sel.r2 && x.c1 >= ui.sel.c1 && x.c2 <= ui.sel.c2;
    if (a === 'rclick') {
      if (!inSel(g)) select(sim, g, k0 === 'cell' ? { r: g.r1, c: g.c1 } : { r: g.r1, c: g.c1 });
      const p = info.x != null ? { x: info.x, y: info.y } : posOf(sim, t, false);
      ui.ctx = { kind: k0 === 'col' ? 'col' : k0 === 'row' ? 'row' : 'cell', x: Math.min(p.x + 4, Excel.W - 230), y: Math.min(p.y + 4, Excel.H - 420) };
      return;
    }
    if (a === 'dblclick' && k0 === 'cell') { select(sim, g); startEdit(sim, true, 'cell'); return; }
    if (a === 'click' && info.shift && k0 === 'cell') { const an = ui.act; select(sim, { r1: an.r, c1: an.c, r2: g.r1, c2: g.c1 }, an); return; }
    select(sim, g, k0 === 'cell' ? { r: g.r1, c: g.c1 } : { r: g.r1, c: g.c1 });
    if (a === 'drag' && k0 === 'cell') { const st0 = parseRange(k1); ui.act = { r: st0.r1, c: st0.c1 }; }
    if (ui.painter) { const p = ui.painter; if (!p.lock) ui.painter = null; if (guard(sim, g)) { pushUndo(sim); M.eachCell(clampUsed(sim, g), (r, c) => { const cell = s.cells[addr(r, c)] || (s.cells[addr(r, c)] = { v: null }); cell.s = M.clone(p.s || {}); }); changed(sim); sim.emit({ a: 'painter', t, range: rangeStr(g) }); } }
    const pv = s.cells[addr(g.r1, g.c1)] && s.cells[addr(g.r1, g.c1)].pv;
    if (pv && !ui.pane) ui.pane = pv;
  }
  function doFill(sim, to) {
    const st = sim.st, ui = st.ui, s = S(sim);
    const tg = parseRange(to.split(':')[1]);
    if (!tg) return;
    const g = ui.sel;
    let dst = Object.assign({}, g);
    const downBy = tg.r1 - g.r2, rightBy = tg.c1 - g.c2, upBy = g.r1 - tg.r1, leftBy = g.c1 - tg.c1;
    const m = Math.max(downBy, rightBy, upBy, leftBy);
    if (m <= 0) return;
    if (m === downBy) dst.r2 = tg.r1; else if (m === rightBy) dst.c2 = tg.c1; else if (m === upBy) dst.r1 = tg.r1; else dst.c1 = tg.c1;
    if (!guard(sim, dst)) return;
    pushUndo(sim);
    M.autofill(s, g, dst);
    changed(sim);
    ui.sel = dst;
    sim.emit({ a: 'fill', t: 'fill', range: rangeStr(dst) });
  }
  function doFillDouble(sim) {
    const s = S(sim), g = sim.st.ui.sel;
    let r = g.r2;
    const nb = g.c1 > 1 ? g.c1 - 1 : g.c2 + 1;
    while (M.val(s, addr(r + 1, nb)) != null && M.val(s, addr(r + 1, nb)) !== '') r++;
    if (r > g.r2) doFill(sim, 'cell:' + addr(r, g.c1));
  }
  function nameBox(sim, txt) {
    const st = sim.st;
    txt = String(txt || '').trim();
    if (!txt) return;
    const p = parseRefInput(sim, txt);
    if (p && /^\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?$/.test(txt.split('!').pop())) { if (p.s !== S(sim)) activateSheet(sim, st.wb.sheets.indexOf(p.s)); select(sim, p.g); return; }
    const key = Object.keys(st.wb.names).find((n) => n.toLowerCase() === txt.toLowerCase());
    if (key) { const q = parseRefInput(sim, st.wb.names[key]); if (q) { activateSheet(sim, st.wb.sheets.indexOf(q.s)); select(sim, q.g); } return; }
    if (!definedNameOk(txt)) { msg(sim, '您輸入的參照或名稱無效。'); return; }
    pushUndo(sim);
    st.wb.names[txt] = absRef(S(sim), sim.st.ui.sel);
    changed(sim);
    sim.emit({ a: 'name', t: 'name:' + txt });
  }

  // ---------------------------------------------------------------- 功能區
  function doRibbon(sim, cmd, info) {
    const st = sim.st, ui = st.ui, s = S(sim);
    if (cmd.endsWith(':menu')) { const base = cmd.slice(0, -5); const it = findItem(base); if (it) ui.menu = Object.assign({ id: it[4] }, posOf(sim, 'rb:' + base)); return; }
    const it = findItem(cmd);
    if (it && it[4] && !Excel.SPLIT[it[4]]) { ui.menu = Object.assign({ id: it[4] }, posOf(sim, 'rb:' + cmd)); return; }
    if (cmd === 'size') { ui.menu = Object.assign({ id: 'size' }, posOf(sim, 'rb:size')); return; }
    if (cmd === 'nf') { ui.menu = Object.assign({ id: 'nf' }, posOf(sim, 'rb:nf')); return; }
    const simple = { bold: 1, italic: 1, underline: 1, alignL: 1, alignC: 1, alignR: 1, wrap: 1, grow: 1, shrink: 1, currency: 1, percent: 1, comma: 1, decInc: 1, decDec: 1 };
    if (simple[cmd]) { applyCmd(sim, cmd); return; }
    const sp = cmd.split(':');
    switch (sp[0]) {
      case 'paste': doPaste(sim, 'all'); return;
      case 'copy': doCopy(sim, false); return;
      case 'cut': doCopy(sim, true); return;
      case 'painter': if (ui.painter && ui.painter.lock) { ui.painter = null; return; } ui.painter = { s: M.clone(M.style(s, addr(ui.act.r, ui.act.c))) }; return;
      case 'border': applyCmd(sim, 'border', ui.lastBorder || 'bottom'); return;
      case 'fill': applyCmd(sim, 'fill', ui.lastFill || '#FFFF00'); return;
      case 'color': applyCmd(sim, 'color', '#FF0000'); return;
      case 'merge': applyCmd(sim, 'merge', 'center'); return;
      case 'autosum': case 'autosum2': autoSum(sim, 'sum'); return;
      case 'pivot': { const g = region(sim); if (g.r1 === g.r2) { msg(sim, '請先點選資料範圍裡的任何一個儲存格，再建立樞紐分析表。'); return; } openDlg(sim, 'pivot', { range: s.name + '!' + rangeStr(g), where: 'new' }); return; }
      case 'tableI': { const g = region(sim); openDlg(sim, 'table', { range: rangeStr(g), header: M.hasHeader(s, g) }, { style: 'blue' }); return; }
      case 'chart': makeChart(sim, sp[1]); return;
      case 'hf': openDlg(sim, 'hf', { header: s.print.header, footer: s.print.footer }); return;
      case 'pagesetup': openDlg(sim, 'pagesetup', Object.assign({}, s.print)); return;
      case 'gridlines': s.grid = s.grid === false; return;
      case 'fx': openDlg(sim, 'fx', { fn: 'SUM' }); return;
      case 'defname': { const g = clampUsed(sim, ui.sel); openDlg(sim, 'name', { name: headerName(s, g), ref: absRef(s, g) }); return; }
      case 'namemgr': openDlg(sim, 'namemgr', {}); return;
      case 'trace': {
        const c = s.cells[addr(ui.act.r, ui.act.c)];
        if (!c || !c.f) { msg(sim, '選取的儲存格沒有公式，所以沒有前導參照。'); return; }
        ui.trace = { sheet: s.name, r: ui.act.r, c: ui.act.c, refs: X.refsIn(c.f).filter((x) => !x.sheet || x.sheet === s.name).map((x) => parseRange(x.text)).filter(Boolean) };
        sim.emit({ a: 'trace', t: 'cell:' + addr(ui.act.r, ui.act.c) });
        return;
      }
      case 'showf': ui.showF = !ui.showF; return;
      case 'errcheck': errCheck(sim); return;
      case 'sortAsc': doSort(sim, 'asc'); return;
      case 'sortDesc': doSort(sim, 'desc'); return;
      case 'sort': { const g = region(sim); const head = M.hasHeader(s, g); openDlg(sim, 'sort', { col1: colName(ui.act.c), ord1: 'asc', header: head }, { g }); return; }
      case 'filter': toggleFilter(sim); return;
      case 'clearFilter': if (s.af) { pushUndo(sim); s.af.crit = {}; M.applyFilter(s); } return;
      case 'dv': { const r = M.dvFor(s, addr(ui.act.r, ui.act.c)); openDlg(sim, 'dv', r ? { type: r.type, op: r.op, v1: r.v1, v2: r.v2, list: r.list, msg: r.msg } : { type: 'any', op: 'between' }); return; }
      case 'dedupe': { const g = region(sim); openDlg(sim, 'dedupe', { col: colName(ui.act.c) }, { g }); return; }
      case 'subtotal': {
        const g = region(sim);
        if (g.r2 <= g.r1) { msg(sim, '請先點選資料範圍裡的儲存格，再按「小計」。'); return; }
        if (s.sub) { msg(sim, '這份資料已經有小計了。若要重做，請先按「全部移除」。', { buttons: [['ok', '確定']] }); return; }
        let num = g.c2; for (let c = g.c2; c >= g.c1; c--) if (typeof M.val(s, addr(g.r1 + 1, c)) === 'number') { num = c; break; }
        openDlg(sim, 'sub', { by: colName(g.c1), fn: 'sum', col: colName(num) }, { g });
        return;
      }
      case 'note': openDlg(sim, 'note', { text: s.notes[addr(ui.act.r, ui.act.c)] || '' }); return;
      case 'protect': if (s.protect) openDlg(sim, 'unprotect', { pw: '' }); else openDlg(sim, 'protect', { pw: '' }); return;
      case 'zoom': openDlg(sim, 'zoom', { v: String(s.zoom || 100) }); return;
      case 'zoom100': s.zoom = 100; return;
      case 'switchrc': { const ch = curChart(sim); if (ch) { pushUndo(sim); ch.byRow = !ch.byRow; } return; }
      case 'cstyle': { const ch = curChart(sim); if (ch) { pushUndo(sim); ch.style = +sp[1]; } return; }
      case 'chartmove': { const ch = curChart(sim); if (ch) openDlg(sim, 'chartmove', { name: '圖表' + (st.wb.sheets.length) }); return; }
      default: void info;
    }
  }
  function findItem(cmd) {
    for (const tab of Object.keys(Excel.RIBBON)) for (const [, items] of Excel.RIBBON[tab]) for (const it of items) if (Array.isArray(it) && it[0] === 'rb:' + cmd) return it;
    return null;
  }
  function errCheck(sim) {
    const s = S(sim);
    const errs = Object.keys(s.cells).filter((a) => X.isErr(s.cells[a].v)).sort((a, b) => parseAddr(a).r - parseAddr(b).r || parseAddr(a).c - parseAddr(b).c);
    if (!errs.length) { msg(sim, '已完成整張工作表的錯誤檢查。沒有找到錯誤。'); return; }
    const a = errs[0], code = s.cells[a].v.code;
    select(sim, parseRange(a));
    const why = { '#DIV/0!': '公式裡有「除以 0」或除以空白儲存格。', '#NAME?': '公式裡有 Excel 不認得的文字：可能是函數名稱拼錯，或文字沒有用雙引號括起來。', '#VALUE!': '公式把「文字」拿去做數學運算，或引數的種類不對。', '#REF!': '公式參照的儲存格已經被刪除了。', '#N/A': '查詢函數（例如 VLOOKUP）找不到要查的值。', '#NUM!': '數字太大或不合理（例如開根號負數）。' }[code] || '';
    msg(sim, '儲存格 ' + a + ' 發生錯誤：' + code + '\n' + why + '\n公式：=' + (s.cells[a].f || ''), { title: '錯誤檢查' });
    sim.emit({ a: 'errcheck', t: 'cell:' + a });
  }
  function findNext(sim, what) {
    const s = S(sim), ui = sim.st.ui;
    if (!what) return;
    const cells = Object.keys(s.cells).filter((a) => M.display(s, a).includes(what) || (s.cells[a].f || '').includes(what)).sort((a, b) => parseAddr(a).r - parseAddr(b).r || parseAddr(a).c - parseAddr(b).c);
    if (!cells.length) { const d = ui.dlg; msg(sim, 'Microsoft Excel 找不到您要搜尋的資料。'); ui.back = d; return; }
    const cur = addr(ui.act.r, ui.act.c);
    const i = cells.findIndex((a) => parseAddr(a).r > parseAddr(cur).r || (parseAddr(a).r === parseAddr(cur).r && parseAddr(a).c > parseAddr(cur).c));
    const a = cells[i >= 0 ? i : 0];
    const d = ui.dlg; select(sim, parseRange(a)); ui.dlg = d;
    sim.emit({ a: 'find', t: 'cell:' + a });
  }
  function replaceAll(sim, what, withText) {
    const st = sim.st, s = S(sim);
    if (!what) return;
    if (!guard(sim, { r1: 1, c1: 1, r2: M.maxRow(s), c2: M.maxCol(s) })) return;
    pushUndo(sim);
    let n = 0;
    for (const a of Object.keys(s.cells)) {
      const c = s.cells[a];
      if (c.f) { if (c.f.includes(what)) { c.f = c.f.split(what).join(withText || ''); n++; } }
      else if (typeof c.v === 'string' && c.v.includes(what)) { const nv = c.v.split(what).join(withText || ''); const p = X.parseInput(nv); c.v = p.v; n++; }
    }
    changed(sim);
    st.ui.dlg = null;
    msg(sim, '全部完成。已取代 ' + n + ' 筆資料。');
    sim.emit({ a: 'replace', t: 'rb:find', count: n });
  }

  // ---------------------------------------------------------------- 選單
  function doMenu(sim, id, k) {
    const st = sim.st, ui = st.ui, s = S(sim);
    switch (id) {
      case 'paste': doPaste(sim, k); return;
      case 'border': ui.lastBorder = k; applyCmd(sim, 'border', k); return;
      case 'merge': applyCmd(sim, 'merge', k); return;
      case 'size': applyCmd(sim, 'size', k); return;
      case 'nf': applyCmd(sim, 'nf', k); return;
      case 'cf':
        if (['databar', 'scale', 'icons'].includes(k)) { pushUndo(sim); const rng = rangeStr(clampUsed(sim, ui.sel)); s.cf.push({ range: rng, type: k }); sim.emit({ a: 'cf', t: 'cf:' + k, range: rng }); return; }
        if (k === 'clear') { pushUndo(sim); const g = ui.sel; s.cf = s.cf.filter((x) => { const q = parseRange(x.range); return !(q.r1 <= g.r2 && q.r2 >= g.r1 && q.c1 <= g.c2 && q.c2 >= g.c1); }); return; }
        if (k === 'clearAll') { pushUndo(sim); s.cf = []; return; }
        openDlg(sim, 'cf', { v1: k === 'top' || k === 'bottom' ? '10' : '', v2: '', fmt: 'red' }, { kind: k, title: (Excel.MENUS.cf.find((x) => x[0] === k) || ['', ''])[1].replace('…', '') });
        return;
      case 'table': { const g = region(sim); openDlg(sim, 'table', { range: rangeStr(g), header: M.hasHeader(s, g) }, { style: k }); return; }
      case 'insert': if (k === 'row' || k === 'col') rowColOp(sim, 'insert', k); else if (k === 'sheet') { pushUndo(sim); insertSheet(sim, true); sim.emit({ a: 'sheetAdd', t: 'menu:insert:sheet' }); } else openDlg(sim, 'ins', { mode: 'down' }); return;
      case 'delete': if (k === 'row' || k === 'col') rowColOp(sim, 'delete', k); else if (k === 'sheet') deleteSheet(sim); else openDlg(sim, 'del', { mode: 'up' }); return;
      case 'format':
        switch (k) {
          case 'width': openDlg(sim, 'width', { v: s.cw[colName(ui.act.c)] != null ? s.cw[colName(ui.act.c)] : 10 }); return;
          case 'height': openDlg(sim, 'height', { v: s.rh[ui.act.r] != null ? s.rh[ui.act.r] : 18 }); return;
          case 'autofit': pushUndo(sim); for (let c = ui.sel.c1; c <= Math.min(ui.sel.c2, Math.max(ui.sel.c1, M.maxCol(s))); c++) autoFitCol(s, c); sim.emit({ a: 'autofit', t: 'menu:format:autofit' }); return;
          case 'autoheight': pushUndo(sim); for (let r = ui.sel.r1; r <= Math.min(ui.sel.r2, M.maxRow(s)); r++) delete s.rh[r]; return;
          case 'hideRow': pushUndo(sim); for (let r = ui.sel.r1; r <= Math.min(ui.sel.r2, M.maxRow(s) + 5); r++) s.hr[r] = true; changed(sim); return;
          case 'hideCol': pushUndo(sim); for (let c = ui.sel.c1; c <= Math.min(ui.sel.c2, M.maxCol(s) + 3); c++) s.hc[colName(c)] = true; return;
          case 'unhideRow': pushUndo(sim); for (let r = ui.sel.r1; r <= ui.sel.r2 && r <= MAXR; r++) delete s.hr[r]; return;
          case 'unhideCol': pushUndo(sim); for (let c = ui.sel.c1; c <= ui.sel.c2 && c <= MAXC; c++) delete s.hc[colName(c)]; return;
          case 'rename': ui.renaming = st.wb.active; return;
          case 'tabcolor': ui.menu = Object.assign({ id: 'tabcolor' }, posOf(sim, 'rb:format')); return;
          case 'cells': openFmt(sim); return;
          default: return;
        }
      case 'autosum': autoSum(sim, k); return;
      case 'clear': applyCmd(sim, 'clear', k === 'contents' ? 'contents' : k); return;
      case 'sf':
        if (k === 'asc' || k === 'desc') doSort(sim, k);
        else if (k === 'custom') doRibbon(sim, 'sort');
        else if (k === 'filter') toggleFilter(sim);
        else if (k === 'clear' && s.af) { pushUndo(sim); s.af.crit = {}; M.applyFilter(s); }
        return;
      case 'find': if (k === 'replace') openDlg(sim, 'replace', { what: '', with: '' }); else if (k === 'goto') openDlg(sim, 'goto', { ref: '' }); else openDlg(sim, 'find', { what: '' }); return;
      case 'margins': case 'orient': case 'fit': pushUndo(sim); s.print[id] = k; sim.emit({ a: 'print' + id, t: 'menu:' + id + ':' + k }); return;
      case 'whatif': openDlg(sim, 'goal', { set: addr(ui.act.r, ui.act.c), to: '', by: '' }); return;
      case 'freeze': {
        pushUndo(sim);
        if (k === 'off') s.freeze = null;
        else if (k === 'top') s.freeze = 'A2';
        else if (k === 'first') s.freeze = 'B1';
        else s.freeze = s.freeze ? null : (ui.act.r === 1 && ui.act.c === 1 ? null : addr(ui.act.r, ui.act.c));
        ui.top = 1; ui.left = 1;
        sim.emit({ a: 'freeze', t: 'menu:freeze:' + k });
        return;
      }
      case 'macro':
        if (k === 'record') openDlg(sim, 'macro', { name: '巨集' + (Object.keys(st.wb.macros).length + 1) });
        else if (k === 'stop') stopMacro(sim);
        else if (k === 'run') { if (!Object.keys(st.wb.macros).length) msg(sim, '這本活頁簿還沒有巨集。請先「錄製巨集」。'); else openDlg(sim, 'macrorun', { name: Object.keys(st.wb.macros)[0] }); }
        return;
      case 'chartel': { const ch = curChart(sim); if (ch) { pushUndo(sim); if (k === 'title') ch.titleOn = ch.titleOn === false; else ch[k] = !ch[k]; sim.emit({ a: 'chartel', t: 'chartel:' + k }); } return; }
      case 'charttype': { const ch = curChart(sim); if (ch) { pushUndo(sim); ch.type = k; if (k === 'pie' || k === 'doughnut') ch.legend = true; sim.emit({ a: 'charttype', t: 'chart:' + ch.id, type: k }); } return; }
      case 'fill': applyCmd(sim, 'fill', k); return;
      case 'fcolor': applyCmd(sim, 'color', k); return;
      default: return;
    }
  }
  function openFmt(sim) {
    const s = S(sim), ui = sim.st.ui;
    const cs = M.style(s, addr(ui.act.r, ui.act.c));
    openDlg(sim, 'fmt', { nf: cs.nf || 'general', dec: cs.dec != null ? cs.dec : '', align: cs.align || '', wrap: !!cs.wrap, merge: s.merges.includes(rangeStr(ui.sel)), b: !!cs.b, i: !!cs.i, size: cs.size || 12, color: colorKey(cs.color) || 'black', fill: colorKey(cs.fill) || 'none', border: '', lock: cs.lock !== false });
  }
  Excel.openFmt = openFmt;
  function colorKey(hex) { const c = Excel.COLORS.find((x) => x[2] && hex && x[2].toLowerCase() === hex.toLowerCase()); return c ? c[0] : ''; }
  function deleteSheet(sim, sure) {
    const st = sim.st;
    if (st.wb.sheets.length <= 1) { msg(sim, '活頁簿至少要有一張看得到的工作表。'); return; }
    const s = S(sim);
    if (!sure && Object.keys(s.cells).length) { msg(sim, 'Microsoft Excel 將永久刪除這張工作表。要繼續嗎？', { kind: 'delSheet', buttons: [['ok', '刪除'], ['cancel', '取消']] }); return; }
    pushUndo(sim);
    const name = s.name;
    st.wb.sheets.splice(st.wb.active, 1);
    st.wb.active = Math.max(0, st.wb.active - 1);
    for (const sh of st.wb.sheets) for (const a of Object.keys(sh.cells)) { const c = sh.cells[a]; if (c.f && (c.f.includes(name + '!') || c.f.includes("'" + name + "'!"))) c.f = c.f.split("'" + name + "'!").join('#REF!').split(name + '!').join('#REF!'); }
    changed(sim);
    sim.emit({ a: 'sheetDelete', t: 'sheet:' + name });
  }

  // ---------------------------------------------------------------- 右鍵選單
  function doCtx(sim, k, c) {
    const st = sim.st, ui = st.ui, s = S(sim);
    const kind = c ? c.kind : 'cell';
    switch (k) {
      case 'cut': doCopy(sim, true); return;
      case 'copy': doCopy(sim, false); return;
      case 'paste': doPaste(sim, 'all'); return;
      case 'pasteValues': doPaste(sim, 'values'); return;
      case 'insert': if (kind === 'col' || kind === 'row') rowColOp(sim, 'insert', kind); else openDlg(sim, 'ins', { mode: 'down' }); return;
      case 'delete': if (kind === 'col' || kind === 'row') rowColOp(sim, 'delete', kind); else openDlg(sim, 'del', { mode: 'up' }); return;
      case 'clear': applyCmd(sim, 'clear', 'contents'); return;
      case 'sortAsc': doSort(sim, 'asc'); return;
      case 'sortDesc': doSort(sim, 'desc'); return;
      case 'filterVal': { toggleFilter(sim, true); const v = M.display(s, addr(ui.act.r, ui.act.c)); if (s.af) { s.af.crit[ui.act.c] = { vals: [v] }; M.applyFilter(s); sim.emit({ a: 'filter', t: 'flt:' + colName(ui.act.c) }); } return; }
      case 'note': doRibbon(sim, 'note'); return;
      case 'format': openFmt(sim); return;
      case 'defname': doRibbon(sim, 'defname'); return;
      case 'width': doMenu(sim, 'format', 'width'); return;
      case 'height': doMenu(sim, 'format', 'height'); return;
      case 'hide': doMenu(sim, 'format', kind === 'row' ? 'hideRow' : 'hideCol'); return;
      case 'unhide': doMenu(sim, 'format', kind === 'row' ? 'unhideRow' : 'unhideCol'); return;
      case 'sheetInsert': pushUndo(sim); insertSheet(sim, true); sim.emit({ a: 'sheetAdd', t: 'ctx:sheetInsert' }); return;
      case 'sheetDelete': deleteSheet(sim); return;
      case 'sheetRename': ui.renaming = st.wb.active; return;
      case 'sheetCopy': {
        pushUndo(sim);
        const cp = M.clone(s);
        let n = 2; while (st.wb.sheets.some((x) => x.name === s.name + ' (' + n + ')')) n++;
        cp.name = s.name + ' (' + n + ')';
        cp.charts.forEach((ch) => { ch.id = ch.id + 'c' + n; ch.src = ch.src.replace(s.name + '!', cp.name + '!'); });
        st.wb.sheets.splice(st.wb.active + 1, 0, cp);
        st.wb.active++;
        changed(sim);
        sim.emit({ a: 'sheetCopy', t: 'sheet:' + cp.name });
        return;
      }
      case 'sheetColor': ui.menu = { id: 'tabcolor', x: c ? c.x : 300, y: c ? c.y : 300 }; return;
      case 'sheetProtect': doRibbon(sim, 'protect'); return;
      case 'sheetHide': msg(sim, '（練習用）隱藏工作表在這個練習裡先不開放，避免找不到資料。'); return;
      case 'chartDelete': { pushUndo(sim); s.charts = s.charts.filter((x) => x.id !== ui.chart); ui.chart = null; if (ui.tab === 'chart') ui.tab = 'home'; sim.emit({ a: 'chartDelete', t: 'ctx:chartDelete' }); return; }
      case 'chartType': ui.menu = { id: 'charttype', x: c ? c.x : 300, y: c ? c.y : 300 }; return;
      case 'chartTitle': { const ch = curChart(sim); if (ch) openDlg(sim, 'ctitle', { text: typeof ch.title === 'string' ? ch.title : '' }); return; }
      default: return;
    }
  }

  // ---------------------------------------------------------------- 篩選選單
  function openFilterMenu(sim, c, t) {
    const st = sim.st, ui = st.ui, s = S(sim);
    if (!s.af) return;
    const g = parseRange(s.af.range);
    const vals = M.filterValues(s, c);
    const cr = s.af.crit[c];
    let numeric = 0, cnt = 0;
    for (let r = g.r1 + 1; r <= g.r2; r++) { const v = M.val(s, addr(r, c)); if (v != null && v !== '') { cnt++; if (typeof v === 'number') numeric++; } }
    const p = posOf(sim, t);
    ui.flt = { c, x: Math.min(p.x - 120, Excel.W - 270), y: Math.min(p.y, Excel.H - 430), vals: cr && cr.vals ? cr.vals.slice() : vals.slice(), numeric: numeric > cnt / 2, name: M.display(s, addr(g.r1, c)) || colName(c) };
    if (ui.flt.x < 0) ui.flt.x = 0;
  }
  function doFilterMenu(sim, t) {
    const st = sim.st, ui = st.ui, s = S(sim), f = ui.flt;
    const all = M.filterValues(s, f.c);
    if (t === 'flt:all') { f.vals = f.vals.length === all.length ? [] : all.slice(); return; }
    if (t.startsWith('flt:v:')) { const v = t.slice(6); f.vals = f.vals.includes(v) ? f.vals.filter((x) => x !== v) : f.vals.concat([v]); return; }
    if (t === 'flt:cancel') { ui.flt = null; return; }
    if (t === 'flt:num') { f.sub = !f.sub; return; }
    if (t === 'flt:ok') {
      if (!f.vals.length) { msg(sim, '至少要勾選一個項目。'); return; }
      pushUndo(sim);
      if (f.vals.length === all.length) delete s.af.crit[f.c]; else s.af.crit[f.c] = { vals: f.vals.slice() };
      M.applyFilter(s); ui.flt = null;
      sim.emit({ a: 'filter', t: 'flt:' + colName(f.c) });
      return;
    }
    if (t === 'flt:clear') { pushUndo(sim); delete s.af.crit[f.c]; M.applyFilter(s); ui.flt = null; sim.emit({ a: 'filter', t: 'flt:' + colName(f.c) }); return; }
    if (t === 'flt:sortAsc' || t === 'flt:sortDesc') { const c = f.c; ui.flt = null; const g = parseRange(s.af.range); pushUndo(sim); M.sort(s, g, [{ c, dir: t === 'flt:sortAsc' ? 'asc' : 'desc' }], true); changed(sim); sim.emit({ a: 'sort', t: 'col:' + colName(c), dir: t === 'flt:sortAsc' ? 'asc' : 'desc' }); return; }
    if (t.startsWith('flt:op:')) {
      const op = t.slice(7); const c = f.c; ui.flt = null;
      if (op === 'top10') { openDlg(sim, 'top10', { v1: 10 }, { c }); return; }
      if (op === 'aboveAvg') { pushUndo(sim); s.af.crit[c] = { op: 'aboveAvg' }; M.applyFilter(s); sim.emit({ a: 'filter', t: 'flt:' + colName(c) }); return; }
      if (op === 'between') { openDlg(sim, 'fltnum', { op: 'ge', v1: '', andor: 'and', op2: 'le', v2: '' }, { c, two: true }); return; }
      openDlg(sim, 'fltnum', { op, v1: '', andor: 'and', op2: 'lt', v2: '' }, { c, two: false });
    }
  }

  // ---------------------------------------------------------------- 樞紐分析表欄位
  function doPivot(sim, t, info) {
    const st = sim.st, ui = st.ui;
    const pv = st.wb.pivots.find((p) => p.id === ui.pane);
    if (t === 'pv:close') { ui.pane = null; return; }
    if (!pv) return;
    pushUndo(sim);
    if (t === 'pv:fn') { const fn = info.value; for (const v of pv.vals || []) v.fn = fn; }
    else {
      const parts = t.split(':');
      const area = parts.pop(); const f = parts.slice(1).join(':');
      pv.rows = (pv.rows || []).filter((x) => x !== f); pv.cols = (pv.cols || []).filter((x) => x !== f); pv.vals = (pv.vals || []).filter((x) => x.f !== f);
      pv.filter = Object.assign({}, pv.filter || {}); delete pv.filter[f];
      if (area === 'rows') pv.rows.push(f);
      else if (area === 'cols') pv.cols.push(f);
      else if (area === 'filter') pv.filter[f] = null;
      else if (area === 'vals') {
        const P = M.pivotCompute(st.wb, Object.assign({}, pv, { rows: [], cols: [] }));
        const numeric = P.recs.some((o) => typeof o[f] === 'number');
        pv.vals.push({ f, fn: numeric ? ((pv.vals[0] || {}).fn || 'sum') : 'count' });
      }
    }
    M.pivotRender(st.wb, pv); changed(sim);
    sim.emit({ a: 'pivotField', t });
  }

  // ---------------------------------------------------------------- 巨集
  function stopMacro(sim) {
    const st = sim.st, ui = st.ui;
    if (!ui.rec) return;
    st.wb.macros[ui.rec.name] = ui.rec.steps.slice();
    sim.emit({ a: 'macroStop', t: 'macro:' + ui.rec.name, steps: ui.rec.steps.length });
    ui.rec = null;
    st.file.dirty = true;
  }
  function runMacro(sim, name) {
    const st = sim.st, ui = st.ui;
    const steps = st.wb.macros[name];
    if (!steps) { msg(sim, '找不到巨集「' + name + '」。'); return; }
    for (const s of steps) {
      if (s.cmd === 'input') { const sh = S(sim); pushUndo(sim); M.setInput(st.wb, sh, addr(ui.act.r, ui.act.c), s.text); changed(sim); }
      else applyCmd(sim, s.cmd, s.arg, true);
    }
    sim.emit({ a: 'macroRun', t: 'macro:' + name });
  }

  // ================================================================ 鍵盤
  function normKeys(k) {
    const parts = String(k || '').toLowerCase().replace(/\s+/g, '').split('+').filter(Boolean);
    const mods = ['ctrl', 'shift', 'alt'].filter((m) => parts.includes(m));
    const rest = parts.filter((p) => !mods.includes(p)).map((p) => ({ escape: 'esc', return: 'enter', del: 'delete', arrowup: 'up', arrowdown: 'down', arrowleft: 'left', arrowright: 'right', ' ': 'space' }[p] || p));
    return mods.concat(rest).join('+');
  }
  Excel.normKeys = normKeys;
  const KEY_NAME = { ctrl: 'Ctrl', shift: 'Shift', alt: 'Alt', enter: 'Enter', esc: 'Esc', tab: 'Tab', delete: 'Delete', backspace: 'Backspace', up: '↑', down: '↓', left: '←', right: '→', home: 'Home', end: 'End', space: '空白鍵', pageup: 'PageUp', pagedown: 'PageDown' };
  Excel.keyLabel = (k) => normKeys(k).split('+').map((p) => KEY_NAME[p] || p.toUpperCase()).join(' ＋ ');
  function onKey(sim, keys) {
    const st = sim.st, ui = st.ui, s = S(sim);
    const k = normKeys(keys);
    if (ui.edit) return editKey(sim, k);
    if (ui.renaming != null) { if (k === 'esc') ui.renaming = null; return; }
    if (k === 'esc') { closePopups(ui); ui.clip = null; ui.painter = null; ui.trace = null; return; }
    if (ui.chart && (k === 'delete' || k === 'backspace')) { doCtx(sim, 'chartDelete'); return; }
    const mv = { up: [-1, 0], down: [1, 0], left: [0, -1], right: [0, 1] };
    const parts = k.split('+'); const base = parts[parts.length - 1];
    const ctrl = parts.includes('ctrl'), shift = parts.includes('shift');
    if (mv[base] && !parts.includes('alt')) {
      const [dr, dc] = mv[base];
      let r = shift ? (dr ? (ui.act.r === ui.sel.r1 ? ui.sel.r2 : ui.sel.r1) : ui.act.r) : ui.act.r;
      let c = shift ? (dc ? (ui.act.c === ui.sel.c1 ? ui.sel.c2 : ui.sel.c1) : ui.act.c) : ui.act.c;
      if (shift) { r = dr ? (ui.act.r === ui.sel.r1 ? ui.sel.r2 : ui.sel.r1) : ui.sel.r2; c = dc ? (ui.act.c === ui.sel.c1 ? ui.sel.c2 : ui.sel.c1) : ui.sel.c2; if (!dr) r = ui.act.r === ui.sel.r1 ? ui.sel.r2 : ui.sel.r1; if (!dc) c = ui.act.c === ui.sel.c1 ? ui.sel.c2 : ui.sel.c1; }
      if (ctrl) { const filled = (y, x) => M.val(s, addr(y, x)) != null && M.val(s, addr(y, x)) !== ''; let y = r, x = c; const cur = filled(y, x), nx = filled(y + dr, x + dc); if (cur && nx) { while (y + dr >= 1 && x + dc >= 1 && filled(y + dr, x + dc)) { y += dr; x += dc; } } else { y += dr; x += dc; while (y >= 1 && x >= 1 && y < 300 && x < MAXC && !filled(y, x)) { y += dr; x += dc; } if (y < 1 || x < 1 || y >= 300 || x >= MAXC) { y = Math.max(1, Math.min(y, 300)); x = Math.max(1, Math.min(x, MAXC)); } } r = y; c = x; }
      else { r += dr; c += dc; while (r > 1 && M.rowHidden(s, r) && dr) r += dr; while (c > 1 && s.hc[colName(c)] && dc) c += dc; }
      r = Math.max(1, Math.min(MAXR, r)); c = Math.max(1, Math.min(MAXC, c));
      if (shift) { const an = ui.act; ui.sel = { r1: Math.min(an.r, r), c1: Math.min(an.c, c), r2: Math.max(an.r, r), c2: Math.max(an.c, c) }; scrollTo(sim, r, c); }
      else select(sim, { r1: r, c1: c, r2: r, c2: c });
      return;
    }
    switch (k) {
      case 'enter': if (ui.clip) { doPaste(sim, 'all'); ui.clip = null; return; } moveInSel(sim, 1, 0); return;
      case 'shift+enter': moveInSel(sim, -1, 0); return;
      case 'tab': moveInSel(sim, 0, 1); return;
      case 'shift+tab': moveInSel(sim, 0, -1); return;
      case 'delete': applyCmd(sim, 'clear', 'contents'); return;
      case 'backspace': if (startEdit(sim, false, 'cell', '')) return; return;
      case 'f2': startEdit(sim, true, 'cell'); return;
      case 'ctrl+home': select(sim, { r1: 1, c1: 1, r2: 1, c2: 1 }); ui.top = 1; ui.left = 1; return;
      case 'ctrl+end': { const r = M.maxRow(s) || 1, c = M.maxCol(s) || 1; select(sim, { r1: r, c1: c, r2: r, c2: c }); return; }
      case 'ctrl+a': { const g = M.region(s, ui.act.r, ui.act.c); const same = rangeStr(g) === rangeStr(ui.sel); select(sim, same || (g.r1 === g.r2 && g.c1 === g.c2) ? { r1: 1, c1: 1, r2: MAXR, c2: MAXC } : g, ui.act); return; }
      case 'ctrl+c': doCopy(sim, false); return;
      case 'ctrl+x': doCopy(sim, true); return;
      case 'ctrl+v': doPaste(sim, 'all'); return;
      case 'ctrl+z': undo(sim); return;
      case 'ctrl+y': undo(sim, true); return;
      case 'ctrl+s': save(sim); return;
      case 'ctrl+b': applyCmd(sim, 'bold'); return;
      case 'ctrl+i': applyCmd(sim, 'italic'); return;
      case 'ctrl+u': applyCmd(sim, 'underline'); return;
      case 'ctrl+1': openFmt(sim); return;
      case 'ctrl+shift+%': applyCmd(sim, 'percent'); return;
      case 'ctrl+shift+$': applyCmd(sim, 'currency'); return;
      case 'ctrl+shift+!': applyCmd(sim, 'comma'); return;
      case 'ctrl+d': fillDir(sim, 'down'); return;
      case 'ctrl+r': fillDir(sim, 'right'); return;
      case 'ctrl+f': openDlg(sim, 'find', { what: '' }); return;
      case 'ctrl+h': openDlg(sim, 'replace', { what: '', with: '' }); return;
      case 'ctrl+g': case 'f5': openDlg(sim, 'goto', { ref: '' }); return;
      case 'ctrl+shift+l': toggleFilter(sim); return;
      case 'ctrl+t': doRibbon(sim, 'tableI'); return;
      case 'alt+=': autoSum(sim, 'sum'); return;
      case 'ctrl+;': { const a = addr(ui.act.r, ui.act.c); if (guard(sim, ui.sel)) { const d = X.serialDate(X.todaySerial()); startEdit(sim, false, 'cell', d.y + '/' + d.m + '/' + d.d); } void a; return; }
      case 'ctrl+`': ui.showF = !ui.showF; return;
      case 'ctrl+pagedown': activateSheet(sim, st.wb.active + 1); return;
      case 'ctrl+pageup': activateSheet(sim, st.wb.active - 1); return;
      case 'ctrl+n': openBook(sim, M.newBook(), '活頁簿2', 'xlsx', false); return;
      case 'ctrl+p': ui.bs = { page: 'print' }; return;
      case 'f12': ui.bs = { page: 'saveas' }; return;
      case 'alt+f4': closeExcel(sim, 'exit'); return;
      case 'f11': makeChart(sim, 'column'); return;
      default: return;
    }
  }
  function moveInSel(sim, dr, dc) {
    const ui = sim.st.ui, g = ui.sel;
    const multi = g.r1 !== g.r2 || g.c1 !== g.c2;
    if (!multi) { const r = Math.max(1, ui.act.r + dr), c = Math.max(1, ui.act.c + dc); select(sim, { r1: r, c1: c, r2: r, c2: c }); return; }
    let r = ui.act.r + dr, c = ui.act.c + dc;
    if (dr) { if (r > g.r2) { r = g.r1; c = c + 1 > g.c2 ? g.c1 : c + 1; } if (r < g.r1) { r = g.r2; c = c - 1 < g.c1 ? g.c2 : c - 1; } }
    if (dc) { if (c > g.c2) { c = g.c1; r = r + 1 > g.r2 ? g.r1 : r + 1; } if (c < g.c1) { c = g.c2; r = r - 1 < g.r1 ? g.r2 : r - 1; } }
    ui.act = { r, c };
    scrollTo(sim, r, c);
  }
  function fillDir(sim, dir) {
    const ui = sim.st.ui, g = ui.sel, s = S(sim);
    if (!guard(sim, g)) return;
    if (dir === 'down' && g.r2 > g.r1) { pushUndo(sim); M.autofill(s, { r1: g.r1, c1: g.c1, r2: g.r1, c2: g.c2 }, g); }
    else if (dir === 'down') { pushUndo(sim); M.autofill(s, { r1: g.r1 - 1, c1: g.c1, r2: g.r1 - 1, c2: g.c2 }, { r1: g.r1 - 1, c1: g.c1, r2: g.r2, c2: g.c2 }); }
    else if (g.c2 > g.c1) { pushUndo(sim); M.autofill(s, { r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c1 }, g); }
    changed(sim);
    sim.emit({ a: 'fill', t: 'key:ctrl+' + (dir === 'down' ? 'd' : 'r'), range: rangeStr(g) });
  }
  function editKey(sim, k) {
    const ui = sim.st.ui, e = ui.edit;
    switch (k) {
      case 'enter': commitEdit(sim, 'down'); return;
      case 'shift+enter': commitEdit(sim, 'up'); return;
      case 'tab': commitEdit(sim, 'right'); return;
      case 'shift+tab': commitEdit(sim, 'left'); return;
      case 'esc': cancelEdit(sim); return;
      case 'f4': e.text = X.cycleAbs(e.text); e.lastPoint = null; refsOfEdit(sim); return;
      case 'f2': e.f2 = !e.f2; return;
      case 'alt+enter': e.text += '\n'; return;
      case 'up': case 'down': case 'left': case 'right':
        if (!e.f2 && e.via === 'cell') {
          if (canPoint(e)) { const d = { up: [-1, 0], down: [1, 0], left: [0, -1], right: [0, 1] }[k]; const base = e.pointAt || { r: e.r, c: e.c }; const r = Math.max(1, base.r + d[0]), c = Math.max(1, base.c + d[1]); e.pointAt = { r, c }; pointRef(sim, { r1: r, c1: c, r2: r, c2: c }); return; }
          if (e.pointAt && e.lastPoint && e.text.endsWith(e.lastPoint)) { const d = { up: [-1, 0], down: [1, 0], left: [0, -1], right: [0, 1] }[k]; const r = Math.max(1, e.pointAt.r + d[0]), c = Math.max(1, e.pointAt.c + d[1]); e.pointAt = { r, c }; pointRef(sim, { r1: r, c1: c, r2: r, c2: c }); return; }
          commitEdit(sim, k);
        }
        return;
      default: return;
    }
  }
  Excel.editInput = function (sim, text) {
    const e = sim.st.ui.edit;
    if (!e) return;
    e.text = text;
    if (e.lastPoint && !text.endsWith(e.lastPoint)) { e.lastPoint = null; e.pointAt = null; }
    refsOfEdit(sim);
  };

  global.Excel = Excel;
})(window);
