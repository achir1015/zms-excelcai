/* 虛擬 Excel 的滑鼠、觸控、鍵盤事件：把真正的操作轉成 act()，並送出事件給題目引擎。
 * 點一下 click、連按兩下 dblclick、右鍵 rclick、拖曳 drag（{to: 放開位置的目標}）、按鍵 key、打字（儲存格送出 edit）。 */
(function (global) {
  'use strict';
  const Excel = global.Excel, M = global.XLModel;
  const tOf = (el) => (el && el.closest ? el.closest('[data-t]') : null);
  const DRAGGABLE = /^(cell|col|row|fill|coledge|rowedge|chart|sheet):/;

  Excel.bind = function (sim) {
    const box = sim.box;
    let down = null;
    const xy = (e) => { const b = box.getBoundingClientRect(); return { x: (e.clientX - b.left) / sim.scale, y: (e.clientY - b.top) / sim.scale }; };
    const send = (a, t, info) => {
      if (sim.playing) return;
      Excel.act(sim, a, t, info || {});
      const ev = { a, t };
      if (info) for (const k of ['to', 'value', 'keys', 'dx', 'dy']) if (info[k] !== undefined && info[k] !== null) ev[k] = info[k];
      sim.emit(ev);
    };
    const fieldT = (el) => el && el.dataset && el.dataset.t;

    box.addEventListener('pointerdown', (e) => {
      if (sim.playing) { e.preventDefault(); return; }
      sim.hasFocus = true;
      const el = tOf(e.target);
      if (e.button === 2) return;
      if (!el) { down = null; return; }
      const t = el.dataset.t;
      const tag = e.target.tagName;
      if ((tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') && !/^(ime)$/.test(t)) { down = null; return; }
      const editing = sim.st.ui.edit;
      if (editing && /^(cell|col|row|sheet):/.test(t)) e.preventDefault();
      if (DRAGGABLE.test(t + ':') || DRAGGABLE.test(t)) {
        down = { t, p: xy(e), id: e.pointerId, moved: false, last: t, touch: e.pointerType === 'touch' };
        if (/^(cell|col|row):/.test(t)) {
          e.preventDefault();
          if (!editing && !e.shiftKey) { Excel.act(sim, 'press', t); }
        }
        try { box.setPointerCapture(e.pointerId); } catch (er) { /* 不支援 */ }
      } else down = { t, p: xy(e), simple: true };
    });
    box.addEventListener('pointermove', (e) => {
      if (!down || down.simple || sim.playing) return;
      const p = xy(e);
      if (!down.moved && Math.hypot(p.x - down.p.x, p.y - down.p.y) < 6) return;
      down.moved = true;
      const under = tOf(document.elementFromPoint(e.clientX, e.clientY));
      const ut = under ? under.dataset.t : null;
      if (/^(cell|col|row):/.test(down.t) && ut && ut.split(':')[0] === down.t.split(':')[0] && ut !== down.last) {
        down.last = ut;
        const ui = sim.st.ui;
        if (ui.edit) return;
        const [k, a] = down.t.split(':'); const [, b] = ut.split(':');
        const g = k === 'cell' ? Excel.unionCells(a, b) : k === 'col' ? { r1: 1, c1: Math.min(global.XLCalc.colNum(a), global.XLCalc.colNum(b)), r2: Excel.MAXR, c2: Math.max(global.XLCalc.colNum(a), global.XLCalc.colNum(b)) } : { r1: Math.min(+a, +b), c1: 1, r2: Math.max(+a, +b), c2: Excel.MAXC };
        ui.sel = g; ui.drag = true;
        Excel.render(sim);
      } else if (down.t === 'fill' && ut && ut.startsWith('cell:')) {
        down.last = ut;
        showFillPreview(sim, ut);
      } else if (/^(coledge|rowedge):/.test(down.t)) {
        showResize(sim, down, p);
      } else if (down.t.startsWith('chart:') && !down.t.endsWith(':title')) {
        const el = box.querySelector('.xl-chart.on') || tOf(document.elementFromPoint(e.clientX, e.clientY));
        if (el && el.classList.contains('xl-chart')) el.style.transform = 'translate(' + (p.x - down.p.x) + 'px,' + (p.y - down.p.y) + 'px)';
      }
    });
    box.addEventListener('pointerup', (e) => {
      if (!down || sim.playing) { down = null; return; }
      const d = down; down = null;
      sim.st.ui.drag = false;
      try { box.releasePointerCapture(e.pointerId); } catch (er) { /* 不支援 */ }
      if (d.simple) return;
      const p = xy(e);
      if (!d.moved) {
        if (e.detail >= 2) return;      // 連按兩下由 dblclick 處理
        send('click', d.t, { shift: e.shiftKey, ctrl: e.ctrlKey || e.metaKey });
        return;
      }
      if (/^(coledge|rowedge):/.test(d.t)) { send('drag', d.t, { dx: p.x - d.p.x, dy: p.y - d.p.y }); return; }
      if (d.t.startsWith('chart:')) { send('drag', d.t.replace(/:title$/, ''), { dx: p.x - d.p.x, dy: p.y - d.p.y }); return; }
      const under = tOf(document.elementFromPoint(e.clientX, e.clientY));
      const to = (under && under.dataset.t) || d.last;
      if (d.t === 'fill') { send('drag', 'fill', { to: d.last && d.last.startsWith('cell:') ? d.last : to }); return; }
      if (d.t.startsWith('sheet:')) { if (to && to.startsWith('sheet:') && to !== d.t) send('drag', d.t, { to }); return; }
      if (to === d.t) send('click', d.t, {}); else send('drag', d.t, { to: d.last && d.last.split(':')[0] === d.t.split(':')[0] ? d.last : to });
    });
    box.addEventListener('click', (e) => {
      if (sim.playing) { e.preventDefault(); return; }
      const el = tOf(e.target);
      if (!el) return;
      const t = el.dataset.t;
      if (DRAGGABLE.test(t) || DRAGGABLE.test(t + ':')) return;
      const tag = e.target.tagName;
      if (tag === 'SELECT' || (tag === 'INPUT' && e.target.type !== 'checkbox' && e.target.type !== 'radio')) { if (t === 'fbar') send('click', 'fbar'); return; }
      if (tag === 'INPUT' && (e.target.type === 'checkbox') && /^dlg:/.test(t)) return;   // change 事件處理
      if (e.detail >= 2 && /^(desk|xl:)/.test(t)) return;
      e.preventDefault();
      send('click', t, { x: (e.clientX - box.getBoundingClientRect().left) / sim.scale, y: (e.clientY - box.getBoundingClientRect().top) / sim.scale });
    });
    box.addEventListener('dblclick', (e) => {
      if (sim.playing) return;
      const el = tOf(e.target);
      if (!el) return;
      const t = el.dataset.t;
      if (/^(INPUT|SELECT)$/.test(e.target.tagName) && t !== 'ime') return;
      e.preventDefault();
      send('dblclick', t);
    });
    box.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      if (sim.playing) return;
      const el = tOf(e.target);
      if (!el) return;
      const p = xy(e);
      send('rclick', el.dataset.t, { x: p.x, y: p.y });
    });
    box.addEventListener('wheel', (e) => {
      if (sim.st.scene !== 'excel' || sim.st.ui.dlg || sim.st.ui.bs) return;
      if (!e.target.closest('.xl-grid')) return;
      e.preventDefault();
      const ui = sim.st.ui;
      if (e.shiftKey || Math.abs(e.deltaX) > Math.abs(e.deltaY)) ui.left = Math.max(1, ui.left + (e.deltaX + (e.shiftKey ? e.deltaY : 0) > 0 ? 2 : -2));
      else ui.top = Math.max(1, ui.top + (e.deltaY > 0 ? 3 : -3));
      Excel.render(sim);
    }, { passive: false });

    // ---- 輸入框（儲存格編輯、資料編輯列、名稱方塊、對話框欄位、改工作表名稱）
    box.addEventListener('input', (e) => {
      if (sim.playing) return;
      const t = fieldT(e.target);
      if (!t) return;
      const ui = sim.st.ui;
      if (t === 'ime') {
        if (e.isComposing) return;
        const v = e.target.value;
        if (!v) return;
        if (Excel.startEdit(sim, false, 'cell', v)) { Excel.render(sim); focusEditor(sim, true); }
        else e.target.value = '';
        return;
      }
      if (t === 'editor' || t === 'fbar') {
        if (!ui.edit) { if (t === 'fbar') { Excel.startEdit(sim, true, 'fbar'); } else return; }
        Excel.editInput(sim, e.target.value);
        syncEdit(sim, t);
        return;
      }
      if (t === 'sheetname') { Excel.act(sim, 'set', 'sheetname', { value: e.target.value }); return; }
      if (/^(dlg|bs):/.test(t) && e.target.tagName === 'INPUT' && e.target.type !== 'checkbox') {
        Excel.act(sim, 'set', t, { value: e.target.value, rerender: false });
      }
    });
    box.addEventListener('compositionend', (e) => {
      const t = fieldT(e.target);
      if (t === 'ime' && e.target.value) { if (Excel.startEdit(sim, false, 'cell', e.target.value)) { Excel.render(sim); focusEditor(sim, true); } }
      else if (t === 'editor' || t === 'fbar') { Excel.editInput(sim, e.target.value); syncEdit(sim, t); }
    });
    box.addEventListener('change', (e) => {
      if (sim.playing) return;
      const t = fieldT(e.target);
      if (!t) return;
      if (/^(dlg|bs):/.test(t) || t === 'pv:fn') {
        const v = e.target.type === 'checkbox' ? e.target.checked : e.target.value;
        if (t === 'pv:fn') { Excel.act(sim, 'set', t, { value: v }); sim.emit({ a: 'set', t, value: v }); return; }
        if (e.target.tagName === 'INPUT' && e.target.type !== 'checkbox') return;
        send('set', t, { value: v });
      }
    });
    box.addEventListener('focusin', (e) => {
      const t = fieldT(e.target);
      sim.hasFocus = true;
      if (t === 'fbar' && sim.st.ui.edit && sim.st.ui.edit.via === 'cell') sim.st.ui.edit.via = 'fbar';
    });
    box.addEventListener('focusout', (e) => {
      if (!e.relatedTarget || !box.contains(e.relatedTarget)) setTimeout(() => { if (!box.contains(document.activeElement)) sim.hasFocus = false; }, 0);
    });
    box.addEventListener('keydown', (e) => {
      if (sim.playing) { e.preventDefault(); return; }
      if (e.isComposing || e.keyCode === 229) return;
      const t = fieldT(e.target);
      const ui = sim.st.ui;
      const keys = keyOf(e);
      if (!keys) return;
      if (t === 'namebox') { if (keys === 'enter') { e.preventDefault(); send('commit', 'namebox', { value: e.target.value }); focusGrid(sim); } else if (keys === 'esc') { Excel.render(sim); } return; }
      if (t === 'sheetname') { if (keys === 'enter') { e.preventDefault(); send('commit', 'sheetname', { value: e.target.value }); } else if (keys === 'esc') { ui.renaming = null; Excel.render(sim); } return; }
      if (/^(dlg|bs):/.test(t) || t === 'pv:fn') {
        if (keys === 'enter' && e.target.tagName !== 'SELECT') { e.preventDefault(); if (e.target.type !== 'checkbox') Excel.act(sim, 'set', t, { value: e.target.value, rerender: false }); send('key', 'key:enter', { keys: 'enter' }); }
        else if (keys === 'esc') { e.preventDefault(); send('key', 'key:esc', { keys: 'esc' }); }
        return;
      }
      if (t === 'editor' || t === 'fbar') {
        if (!ui.edit) { if (t === 'fbar' && keys === 'enter') { e.preventDefault(); } return; }
        const handled = ['enter', 'shift+enter', 'tab', 'shift+tab', 'esc', 'f4', 'alt+enter'].includes(keys) || (/^(up|down|left|right)$/.test(keys) && !ui.edit.f2 && ui.edit.via === 'cell');
        if (!handled) return;
        e.preventDefault();
        Excel.editInput(sim, e.target.value);
        send('key', 'key:' + keys, { keys });
        if (!sim.st.ui.edit) focusGrid(sim); else focusEditor(sim, true);
        return;
      }
      // 沒有在輸入框：儲存格、桌面
      const printable = e.key && e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey;
      if (printable && t === 'ime') return;              // 交給 input 事件開始編輯（支援中文輸入法）
      if (printable && sim.st.scene === 'excel' && !ui.dlg && !ui.bs && !ui.edit) {
        e.preventDefault();
        if (Excel.startEdit(sim, false, 'cell', e.key)) { Excel.render(sim); focusEditor(sim, true); }
        return;
      }
      e.preventDefault();
      send('key', 'key:' + keys, { keys });
      if (sim.st.ui.edit) focusEditor(sim, true); else focusGrid(sim);
    });
  };

  function keyOf(e) {
    let k = e.key;
    if (!k || ['Control', 'Shift', 'Alt', 'Meta', 'Process', 'Dead', 'Unidentified'].includes(k)) return '';
    const map = { Escape: 'esc', Enter: 'enter', Tab: 'tab', Delete: 'delete', Backspace: 'backspace', ArrowUp: 'up', ArrowDown: 'down', ArrowLeft: 'left', ArrowRight: 'right', Home: 'home', End: 'end', PageUp: 'pageup', PageDown: 'pagedown', ' ': 'space' };
    k = map[k] || (k.length === 1 ? k.toLowerCase() : k.toLowerCase());
    if (e.code === 'Equal' && e.altKey) k = '=';
    if (e.code === 'Semicolon' && e.ctrlKey) k = ';';
    if (e.code === 'Backquote' && e.ctrlKey) k = '`';
    const mods = [];
    if (e.ctrlKey || e.metaKey) mods.push('ctrl');
    if (e.shiftKey && (k.length > 1 || e.ctrlKey || e.metaKey || e.altKey)) mods.push('shift');
    if (e.altKey) mods.push('alt');
    return mods.concat([k]).join('+');
  }
  Excel.keyOf = keyOf;

  Excel.unionCells = function (a, b) {
    const X = global.XLCalc;
    const p = X.parseAddr(a), q = X.parseAddr(b);
    return { r1: Math.min(p.r, q.r), c1: Math.min(p.c, q.c), r2: Math.max(p.r, q.r), c2: Math.max(p.c, q.c) };
  };
  function syncEdit(sim, from) {
    const e = sim.st.ui.edit;
    if (!e) return;
    const fb = sim.box.querySelector('.xl-fbarin'), ed = sim.box.querySelector('.xl-editor');
    if (from !== 'fbar' && fb) fb.value = e.text;
    if (from !== 'editor' && ed) ed.value = e.text;
    if (ed) ed.style.width = Math.max(parseFloat(ed.style.minWidth || 0) || 0, Math.min(600, 16 + e.text.length * 9)) + 'px';
    const g = sim.box.querySelector('.xl-cells');
    if (g) { g.querySelectorAll('.xl-refbox').forEach((x) => x.remove()); const L = Excel.layout(sim); (e.refs || []).forEach((r, k) => { const b = Excel.cellBox(L, r.r1, r.c1, r.r2, r.c2); if (b) { const d = document.createElement('div'); d.className = 'xl-refbox k' + (k % 4); Object.assign(d.style, { left: b.x + 'px', top: b.y + 'px', width: b.w + 'px', height: b.h + 'px' }); g.append(d); } }); }
    const old = sim.box.querySelector('.xl-fnhelp');
    const m = /([A-Z][A-Z0-9.]*)\((?:[^()]*)$/i.exec(e.text);
    const help = m && Excel.FN_HELP[m[1].toUpperCase()];
    if (old) old.remove();
    if (help && ed && g) { const d = document.createElement('div'); d.className = 'xl-fnhelp'; d.style.left = ed.style.left; d.style.top = (parseFloat(ed.style.top) + parseFloat(ed.style.height) + 2) + 'px'; d.innerHTML = '<b>' + Excel.esc(help[0]) + '</b><br>' + Excel.esc(help[1]); g.append(d); }
  }
  function focusEditor(sim, end) {
    const e = sim.st.ui.edit;
    if (!e) return;
    const el = e.via === 'fbar' ? sim.box.querySelector('.xl-fbarin') : sim.box.querySelector('.xl-editor') || sim.box.querySelector('.xl-fbarin');
    if (!el) return;
    if (el.value !== e.text) el.value = e.text;
    if (sim.opt.mute || sim.playing) return;
    try { el.focus({ preventScroll: true }); if (end) el.setSelectionRange(el.value.length, el.value.length); } catch (er) { /* 不支援 */ }
  }
  function focusGrid(sim) {
    if (sim.opt.mute || sim.playing || !sim.hasFocus) return;
    const ime = sim.box.querySelector('.xl-ime');
    try { (ime || sim.box).focus({ preventScroll: true }); } catch (er) { /* 不支援 */ }
  }
  Excel.afterRender = function (sim) {
    if (sim.st.ui.edit) { const el = sim.box.querySelector('.xl-editor'); if (el) el.value = sim.st.ui.edit.text; focusEditor(sim, true); }
  };
  const baseRender = Excel.render;
  Excel.render = function (sim) {
    baseRender(sim);
    if (sim.dead) return;
    const sn = sim.box.querySelector('.xl-sname');
    if (sn && !sim.playing) { try { sn.focus(); sn.select(); } catch (er) { /* 不支援 */ } }
    else if (!sim.st.ui.edit && sim.hasFocus && !sim.st.ui.dlg && !sim.st.ui.bs) focusGrid(sim);
    if (sim.st.ui.dlg && sim.hasFocus && !sim.playing) { const f = sim.box.querySelector('.xl-dlg input[type=text], .xl-dlg input[type=number]'); if (f && !sim.box.querySelector('.xl-dlg :focus')) try { f.focus({ preventScroll: true }); } catch (er) { /* 不支援 */ } }
  };
  function showFillPreview(sim, ut) {
    const X = global.XLCalc;
    const g = sim.st.ui.sel, tg = X.parseAddr(ut.split(':')[1]);
    const dst = Object.assign({}, g);
    const m = Math.max(tg.r - g.r2, tg.c - g.c2, g.r1 - tg.r, g.c1 - tg.c);
    if (m === tg.r - g.r2) dst.r2 = tg.r; else if (m === tg.c - g.c2) dst.c2 = tg.c; else if (m === g.r1 - tg.r) dst.r1 = tg.r; else dst.c1 = tg.c;
    const L = Excel.layout(sim);
    const b = Excel.cellBox(L, dst.r1, dst.c1, dst.r2, dst.c2);
    let el = sim.box.querySelector('.xl-fillprev');
    const host = sim.box.querySelector('.xl-cells');
    if (!b || !host) return;
    if (!el) { el = document.createElement('div'); el.className = 'xl-fillprev'; host.append(el); }
    Object.assign(el.style, { left: b.x + 'px', top: b.y + 'px', width: b.w + 'px', height: b.h + 'px' });
  }
  function showResize(sim, d, p) {
    let el = sim.box.querySelector('.xl-resize');
    const host = sim.box.querySelector('.xl-grid');
    if (!host) return;
    if (!el) { el = document.createElement('div'); el.className = 'xl-resize'; host.append(el); }
    const b = host.getBoundingClientRect(), bb = sim.box.getBoundingClientRect();
    const gx = (b.left - bb.left) / sim.scale, gy = (b.top - bb.top) / sim.scale;
    if (d.t.startsWith('coledge')) Object.assign(el.style, { left: (p.x - gx) + 'px', top: '0', width: '0', height: '100%', borderLeft: '1px dashed #217346' });
    else Object.assign(el.style, { top: (p.y - gy) + 'px', left: '0', height: '0', width: '100%', borderTop: '1px dashed #217346' });
  }
  /** pointerdown 時先選取（讓拖曳從這格開始） */
  const baseAct = Excel.act;
  Excel.act = function (sim, a, t, info) {
    if (a === 'press') {
      const ui = sim.st.ui;
      if (ui.edit || ui.dlg || ui.bs || ui.painter) return;
      const [k, v] = t.split(':');
      const X = global.XLCalc;
      if (k === 'cell') { const g = X.parseRange(v); ui.sel = g; ui.act = { r: g.r1, c: g.c1 }; }
      return;
    }
    return baseAct(sim, a, t, info);
  };
  void M;
})(window);
