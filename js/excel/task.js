/* 題目引擎：看著虛擬 Excel 的事件，判斷學員每一步有沒有做對；做錯時產生「針對錯誤」的提示（只提示、不代做）。
 *
 * 題目的步驟（step）：
 *   { say: '這一步要做什麼', do: 'click|dblclick|rclick|drag|key|type|set|wait', t: '目標代號', keys, toT, text, value,
 *     check: { 狀態條件（見 check.js）}  ← 有 check 時以「狀態」判斷完成（不管用什麼方法做到）
 *     any: [ {do, t}, … ]   wrong: [ { do, t, say } | { ev, t, say } ]
 *     where: '位置提示（錯第二次才給）', hint: '觀念提示（錯第三次才給）', strict: true, play: [ 自動示範步驟 ] }
 */
(function (global) {
  'use strict';
  const X = global.Excel, C = global.XLCalc, M = global.XLModel;

  const ACT_NAME = { click: '按一下左鍵', dblclick: '連按兩下左鍵', rclick: '按一下右鍵', drag: '按住左鍵拖曳', key: '按鍵盤', set: '調整', type: '打字' };
  const FMT_KEYS = ['b', 'i', 'u', 'wrap', 'align', 'size', 'fill', 'color', 'nf', 'dec', 'border'];

  function tmatch(t, pat) {
    if (!pat) return true;
    return String(pat).split('|').some((p) => (p.endsWith('*') ? String(t || '').startsWith(p.slice(0, -1)) : String(t || '').toLowerCase() === p.toLowerCase()));
  }
  function evMatch(ev, s) {
    if (!s || !s.do) return false;
    if (s.do === 'key') return ev.a === 'key' && X.normKeys(ev.keys) === X.normKeys(s.keys);
    if (s.do === 'type') return (ev.a === 'edit' && tmatch(ev.t, s.t)) || (ev.a === 'commit' && tmatch(ev.t, s.t));
    if (ev.a !== s.do) return false;
    if (!tmatch(ev.t, s.t)) return false;
    if (s.do === 'drag' && s.toT && ev.to !== s.toT) return false;
    if (s.do === 'set' && s.value !== undefined && String(ev.value) !== String(s.value)) return false;
    return true;
  }

  const ERR_TIP = {
    '#NAME?': '出現 #NAME? 表示 Excel 看不懂公式裡的某個名字：通常是函數名稱打錯（例如 SUN 應該是 SUM）、文字沒有加雙引號 " "，或用了還沒定義的範圍名稱。',
    '#DIV/0!': '出現 #DIV/0! 表示「除以 0」：除數那一格是 0 或空白。檢查一下公式裡 / 後面的儲存格。',
    '#VALUE!': '出現 #VALUE! 表示公式拿「文字」去做數學運算了。看看參照的儲存格裡是不是有文字或空白字元。',
    '#N/A': '出現 #N/A 表示「找不到」：查詢的值不在對照表的第一欄，或範圍選錯了。也檢查最後一個參數是不是 FALSE（完全符合）。',
    '#REF!': '出現 #REF! 表示公式參照的儲存格已經不存在（可能被刪除了），請重新點選正確的儲存格。',
    '#NUM!': '出現 #NUM! 表示數字不合理（例如負數開根號），請檢查輸入的數值。',
    '循環參照': '公式參照到它「自己」了（循環參照）。公式的範圍不能包含放答案的這一格。',
  };

  /** 這一步 check 裡要求的儲存格：[{ a, sheet, want }] */
  function wantedCells(s) {
    const out = [];
    const c = s && s.check;
    if (!c) return out;
    for (const a of Object.keys(c.cells || {})) out.push({ a: a.toUpperCase(), sheet: c.cells[a].sheet, want: c.cells[a] });
    for (const r of Object.keys(c.ranges || {})) { const g = C.parseRange(r); if (g) M.eachCell(g, (y, x) => out.push({ a: C.addr(y, x), sheet: c.ranges[r].sheet, want: c.ranges[r], range: r })); }
    return out;
  }
  function fmtRanges(s) {
    const c = s && s.check; const out = [];
    if (!c) return out;
    for (const a of Object.keys(c.cells || {})) if (FMT_KEYS.some((k) => k in c.cells[a])) out.push(a.toUpperCase());
    for (const r of Object.keys(c.ranges || {})) if (FMT_KEYS.some((k) => k in c.ranges[r])) out.push(r.toUpperCase());
    if (c.merge) out.push(...[].concat(c.merge));
    return out;
  }
  const inG = (g, h) => g.r1 <= h.r1 && g.c1 <= h.c1 && g.r2 >= h.r2 && g.c2 >= h.c2;
  const sameG = (g, h) => g.r1 === h.r1 && g.c1 === h.c1 && g.r2 === h.r2 && g.c2 === h.c2;

  /** 針對「輸入儲存格」的錯誤分析 */
  function editMistake(sim, s, ev) {
    const list = wantedCells(s);
    if (!list.length) return null;
    const st = sim.st, wb = st.wb;
    const here = list.find((x) => x.a === ev.cell && (!x.sheet || x.sheet === ev.sheet));
    if (!here) {
      if (list.some((x) => x.a === ev.cell)) return '您輸入在「' + ev.sheet + '」工作表，這一步要在「' + list[0].sheet + '」工作表的 ' + list[0].a + '。先按下面的工作表索引標籤切換過去。';
      const tgt = list.length === 1 ? list[0].a : (list[0].range || list[0].a);
      return '您在 ' + ev.cell + ' 輸入了「' + ev.value + '」，但這一步要輸入的位置是 ' + tgt + '。看看名稱方塊（左上角）顯示的位置，先點選正確的儲存格。可以按 Ctrl＋Z 復原剛剛的輸入。';
    }
    let w = here.want;
    const sh = M.sheet(wb, ev.sheet) || M.cur(wb);
    const cell = sh.cells[here.a] || {};
    const v = cell.v;
    const raw = String(ev.value || '');
    if (w.calc !== undefined && !('v' in w)) { const ev2 = M.evalIn(wb, sh.name, w.calc); if (!C.isErr(ev2)) w = Object.assign({}, w, { v: ev2 }); }
    const needF = !!(w.f || w.fx || w.has);
    if (needF && !raw.startsWith('=') && !raw.startsWith('+')) {
      if ('v' in w && X.cmp(v, w.v)) return '答案數字對了，但您是「直接打數字」。這一題要用公式讓 Excel 自己算：先打等號 = 開頭，' + (w.f ? '再用 ' + String(w.f).split('|')[0].replace(/^=/, '') + ' 函數。' : '再寫算式。') + '這樣資料改了答案也會跟著變。';
      if (/^[A-Za-z]+\(/.test(raw) || /^[A-Za-z]+\d+\s*[-+*/]/.test(raw)) return '公式最前面忘了打等號「=」！沒有 = 的話，Excel 會把它當成一般文字。請重新輸入，第一個字打 =。';
      return '這一格要輸入「公式」，公式一定要用等號 = 開頭。';
    }
    if (C.isErr(v)) return ERR_TIP[v.code] || ('公式算出錯誤 ' + v.code + '，請檢查公式。');
    if (w.f && cell.f) {
      const fns = C.functionsIn(cell.f);
      const okFns = String(w.f).split('|').filter((x) => !x.startsWith('='));
      if (okFns.length && !okFns.some((f) => fns.includes(f.toUpperCase()))) {
        const used = fns.length ? '您用的是 ' + fns.join('、') + '，' : '您沒有用到函數，';
        return used + '這一格要用 ' + okFns.join(' 或 ') + ' 函數。' + (X.FN_HELP && X.FN_HELP[okFns[0].toUpperCase()] ? '\n語法：' + X.FN_HELP[okFns[0].toUpperCase()][0] : '');
      }
    }
    if (w.has && cell.f) {
      const need = String(w.has).split('|')[0];
      const fx = cell.f.replace(/\s/g, '').toUpperCase();
      if (need.includes('$') && !fx.includes(need.toUpperCase())) {
        const plain = need.replace(/\$/g, '').toUpperCase();
        if (fx.includes(plain)) return '公式裡的 ' + plain + ' 要改成「絕對參照」' + need + '：複製公式時它才不會跟著移動。編輯時把游標放在 ' + plain + ' 上，按 F4 就會加上 $ 符號。';
        return '公式裡要用到固定的儲存格 ' + need + '（加 $ 的絕對參照）。';
      }
    }
    if ('v' in w && !X.cmp(v, w.v) && cell.f) {
      const refs = (C.refsIn ? C.refsIn(cell.f) : []).map((x) => x.text || x);
      return '公式算出來是 ' + M.display(sh, here.a) + '，和預期不一樣。' + (refs.length ? '檢查一下公式裡的範圍「' + refs.join('、') + '」有沒有選對（多選或少選了儲存格？）。' : '再檢查一下公式。');
    }
    if ('v' in w && !X.cmp(v, w.v) && !cell.f && !needF) {
      if (typeof w.v === 'string' && !/^[<>!~]/.test(w.v) && typeof v === 'string' && v.trim() === w.v.trim()) return '內容前後多了空白，請刪掉多餘的空格。';
      return '您在 ' + here.a + ' 輸入的是「' + (v == null ? '' : M.display(sh, here.a)) + '」，和題目要的不一樣，再看一下題目。';
    }
    return null;
  }

  /** 按了格式按鈕，但選取範圍不對 */
  function formatMistake(sim, s, ev) {
    if (!/^(rb:|menu:|color:|ctx:fmt|dlg:fmt:ok|key:ctrl\+[biu15])/.test(ev.t || '') && !(ev.a === 'key' && /^ctrl\+(b|i|u|1|shift\+[$%!])$/.test(ev.keys || ''))) return null;
    const need = fmtRanges(s);
    if (!need.length) return null;
    const sel = sim.st.ui.sel;
    for (const r of need) {
      const g = C.parseRange(r); if (!g) continue;
      if (!inG(sel, g)) return '您選取的範圍是 ' + C.rangeStr(sel) + '，但這一步要設定的是 ' + r + '。請先用滑鼠從 ' + C.addr(g.r1, g.c1) + ' 拖曳到 ' + C.addr(g.r2, g.c2) + '（反白選取），再按功能鈕。';
      if (s.check.merge && !sameG(sel, g)) return '合併儲存格時，選取範圍要剛好是 ' + r + '（您選了 ' + C.rangeStr(sel) + '）。先按 Ctrl＋Z 復原，重新選取再合併。';
    }
    return null;
  }

  /** 分析一個沒有完成這一步的事件：回傳錯誤說明（字串）或 null（不算錯） */
  function mistake(sim, ex, s, ev) {
    const lab = (t) => X.label(sim, t);
    for (const w of s.wrong || []) if ((w.do && evMatch(ev, w)) || (w.ev && ev.a === w.ev && tmatch(ev.t, w.t))) return w.say;
    switch (ev.a) {
      case 'formulaError': return '公式寫法有問題：' + (ev.error || '') + '\n常見原因：括號沒有成對、兩個運算符號連在一起、逗號打成全形「，」。';
      case 'dvfail': return '您輸入的「' + ev.value + '」不符合這一格的「資料驗證」規則，所以被擋下來了。請按「重試」，輸入符合規定的資料（可以看清單或提示訊息）。';
      case 'protected': return '這張工作表有「保護」，鎖定的儲存格不能修改。要先到「校閱」→「取消保護工作表」。';
      case 'macroLost': return '注意！存成 .xlsx 格式會把巨集刪掉。有巨集的活頁簿要存成「Excel 啟用巨集的活頁簿 (*.xlsm)」。';
      case 'edit': return editMistake(sim, s, ev);
      case 'paste': if (s.check && s.check.cells && s.do !== 'paste') { const m = editMistake(sim, s, { cell: (ev.t || '').slice(5), sheet: M.cur(sim.st.wb).name, value: '' }); return m && m.startsWith('您在') ? '貼上的位置是 ' + ev.t.slice(5) + '，這一步要貼到別的地方。可以按 Ctrl＋Z 復原。' : null; } return null;
      case 'sheetDelete': if (!(s.check && s.check.noSheets)) return '您刪除了工作表「' + ev.t.slice(6) + '」，這不是題目要的。按 Ctrl＋Z 可以復原。'; return null;
      case 'scene': if (ev.t === 'scene:off' && !(s.check && s.check.scene)) return '電腦被關機了，這不是這一步要做的。重新按主機的電源鍵開機後再試一次。'; return null;
      case 'save': if (s.check && s.check.ext && s.check.ext !== ev.ext) return '存檔類型是 .' + ev.ext + '，題目要的是 .' + s.check.ext + '。在「另存新檔」的「存檔類型」下拉選單改一下。'; if (s.check && s.check.file && !X.cmp(ev.name, s.check.file)) return '檔名是「' + ev.name + '」，題目要的檔名是「' + s.check.file + '」。'; return null;
      case 'sort': if (s.check && s.check.sorted) { const o = s.check.sorted; if (ev.t !== 'col:' + o.by) return '您排序的是 ' + ev.t.slice(4) + ' 欄，題目要依「' + o.by + ' 欄」排序。先點 ' + o.by + ' 欄裡的任一格，再按排序。'; if (ev.dir && ev.dir !== (o.dir || 'asc')) return '排序方向相反了：題目要「' + ((o.dir || 'asc') === 'asc' ? '從小到大（遞增 A→Z）' : '從大到小（遞減 Z→A）') + '」。'; } return null;
      case 'chart': case 'charttype': if (s.check && s.check.chart && s.check.chart.type && !String(s.check.chart.type).split('|').includes(ev.type)) return '您建立的是「' + chartName(ev.type) + '」，題目要的是「' + chartName(String(s.check.chart.type).split('|')[0]) + '」。可以在圖表上按右鍵 →「變更圖表類型」。'; return null;
      default: break;
    }
    const fm = formatMistake(sim, s, ev);
    if (fm) return fm;
    if (['open', 'scene', 'fill', 'autofit', 'zoom', 'find', 'pivotField', 'chartel', 'filter', 'cf', 'name', 'commit', 'set', 'macroRec', 'macroStop', 'insert', 'delete', 'sheetAdd', 'rename', 'print', 'save', 'press'].includes(ev.a)) return null;
    // 滑鼠：同一個目標、動作不對
    if (s.do && s.t && tmatch(ev.t, s.t) && ev.a !== s.do && ['click', 'dblclick', 'rclick', 'drag'].includes(ev.a)) {
      if (s.do === 'dblclick' && ev.a === 'click') return '只按了一下喔！要「連按兩下」：在同一個位置快速連按兩次左鍵。';
      if (s.do === 'click' && ev.a === 'rclick') return '您按到滑鼠「右鍵」了，這一步只要按「左鍵」一下。按 Esc 關掉選單再試一次。';
      if (s.do === 'rclick') return '這一步要按滑鼠的「右鍵」，才會出現選單喔。';
      if (s.do === 'drag') return '這一步要「拖曳」：在' + lab(s.t) + '上按住左鍵不要放，移動到目的地再放開。';
    }
    if (ev.a === 'key' && s.do === 'key') {
      if (/^(enter|esc|tab|backspace|up|down|left|right)$/.test(ev.keys)) return null;
      return '您按的是「' + X.keyLabel(ev.keys) + '」。這一步需要的按鍵不一樣；組合鍵要先按住前面的鍵（例如 Ctrl）不放，再按後面的鍵。';
    }
    if (/^hw:/.test(ev.t || '') && ev.t === 'hw:mon' && s.t === 'hw:power') return '那是「螢幕」的電源，只會打開螢幕。要開電腦，請按「主機」上有 ⏻ 符號的電源鍵。';
    if (['click', 'dblclick', 'rclick'].includes(ev.a) && ev.t && (s.strict || ex.strict || (s.near && s.near.some((p) => tmatch(ev.t, p)))) && s.t && !tmatch(ev.t, s.t) && !/^cell:/.test(ev.t)) {
      return '您' + (ACT_NAME[ev.a] || '按') + '的是' + lab(ev.t) + '，這一步要找的不是它。想想看要' + (ACT_NAME[s.do] || '操作') + '哪裡？';
    }
    return null;
  }
  const chartName = (t) => ({ column: '直條圖', bar: '橫條圖', line: '折線圖', pie: '圓形圖', doughnut: '環圈圖', area: '區域圖', scatter: 'XY 散佈圖' }[t] || t);

  const T = {};
  T.start = function (sim, ex, o) {
    o = o || {};
    const steps = ex.steps || [];
    const run = { cur: 0, errors: 0, stepErr: {}, done: false, log: [], stopped: false, mistakes: [] };
    const advance = (ev) => {
      let moved = false, used = false;
      while (run.cur < steps.length) {
        const s = steps[run.cur];
        let ok;
        if (s.check) ok = X.check(sim, s.check);
        else { ok = !used && ev && (evMatch(ev, s) || (s.any || []).some((x) => evMatch(ev, x))); if (ok) used = true; }
        if (!ok) break;
        run.log.push({ step: run.cur, at: Date.now() });
        if (o.onStep) o.onStep(run.cur, s);
        run.cur++; moved = true;
      }
      if (run.cur >= steps.length && !run.done) { run.done = true; if (o.onDone) o.onDone(run); }
      return moved;
    };
    const off = sim.on((ev) => {
      if (run.stopped || run.done) return;
      const s = steps[run.cur];
      if (!s) return;
      if (advance(ev)) return;
      if (sim.playing) return;
      const msg = mistake(sim, ex, s, ev);
      if (msg) {
        run.errors++;
        const n = run.stepErr[run.cur] = (run.stepErr[run.cur] || 0) + 1;
        let full = msg;
        if (n >= 2 && s.where) full += '\n💡 位置提示：' + s.where;
        if (n >= 3 && s.hint) full += '\n📘 觀念：' + s.hint;
        run.mistakes.push({ step: run.cur, msg, at: Date.now() });
        if (o.onMistake) o.onMistake({ msg: full, raw: msg, ev, step: s, index: run.cur, count: n });
      }
    });
    const poll = setInterval(() => { if (!run.stopped && !run.done && steps[run.cur] && steps[run.cur].check) advance(null); }, 400);
    run.stop = () => { run.stopped = true; off(); clearInterval(poll); };
    run.steps = steps;
    run.check = () => advance(null);
    setTimeout(() => advance(null), 50);
    return run;
  };

  /** 自動示範（與 AI 出題檢查）用的步驟 */
  T.solution = function (ex) {
    const out = [];
    for (const s of ex.steps || []) {
      if (s.play) out.push(...s.play.map((p) => Object.assign({ say: s.say }, p)));
      else if (s.do) out.push(s);
      else if (s.check) out.push({ do: 'wait', check: s.check, say: s.say });
    }
    return out;
  };

  T.actName = ACT_NAME;
  T.mistake = mistake;
  T.errTip = ERR_TIP;
  global.XLTask = T;
})(window);
