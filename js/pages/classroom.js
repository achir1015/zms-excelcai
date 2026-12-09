/* 上課：① 講解（虛擬畫面＋聚光框指出位置）→ ② 示範動畫（游標自己動、字幕＋真人語音）→ ③ 測驗（Excel MCP 佈置工作表與資料，學員親手操作）。
 * 測驗時 AI CAI 助秘在右邊等學員發問；操作錯誤（按錯鍵、點錯位置…）會立刻收到「針對錯誤」的提示，直到做對為止。
 * 助秘只給提示、不替學員操作；不限時間。實作完成後再答 2 題觀念選擇題，全對才通過並解鎖下一課。
 * 可以暫停休息、暫時下課；進度（階段、虛擬 Excel 的狀態、做到第幾步、對話）自動存檔，下次從同一個地方繼續。 */
(function (global) {
  'use strict';
  const { h } = global.UI;
  const C = global.Course;
  const S = global.Store;
  const X = global.Excel;
  const T = global.XLTask;
  const STAGES = [['explain', '① 講解'], ['demo', '② 示範動畫'], ['quiz', '③ 實作測驗']];
  const STAGE_NAME = { explain: '講解', demo: '示範動畫', quiz: '實作測驗' };

  /* 真人語音（IndexTTS 預先產生的 mp3，沒有檔案就只顯示字幕；不使用電腦內建的機器人聲） */
  const Voice = {
    on: localStorage.getItem('xl.voice') !== '0',
    audio: null,
    stop() { if (this.audio) { this.audio.pause(); this.audio.onended = this.audio.onerror = null; this.audio = null; } if (this.done) { const d = this.done; this.done = null; d(); } },
    play(name) {
      this.stop();
      if (!this.on || !name) return Promise.resolve(false);
      return new Promise((res) => {
        const a = this.audio = new Audio('assets/voice/' + name + '.mp3');
        const end = (ok) => { if (this.audio === a) this.audio = null; this.done = null; res(ok); };
        this.done = () => end(false);
        a.onended = () => end(true);
        a.onerror = () => end(false);
        a.play().catch(() => end(false));
      });
    },
  };
  global.XLVoice = Voice;

  const page = {
    st: null,

    async render(main, lid) {
      if (!lid) lid = await this.defaultLesson();
      const L = C.lesson(lid);
      if (!L) { main.append(h('div', { class: 'card' }, h('p', {}, '找不到這一課。'), h('button', { onclick: () => global.App.go('catalog') }, '回課程目錄'))); return; }
      let open;
      try { open = await S.openLesson(lid); }
      catch (e) {
        main.append(h('div', { class: 'card' }, h('h2', {}, '🔒 ' + L.id + ' ' + L.title), h('p', {}, e.message),
          h('button', { class: 'primary', onclick: () => global.App.go('catalog') }, '回課程目錄')));
        return;
      }
      const dr = open.draft || {};
      let saved = {};
      try { saved = dr.code ? JSON.parse(dr.code) : {}; } catch (e) { saved = {}; }
      const aiReady = await S.aiSettings().then((x) => x.ready).catch(() => false);
      const st = this.st = {
        L, sid: open.session_id, stage: dr.stage || 'explain', step: Math.min(dr.step || 0, Math.max(0, (L.explain || []).length - 1)),
        ex: open.exercise || null, saved, chat: dr.chat || [], passed: (open.progress || {}).status === 'passed',
        acc: 0, paused: false, hintIdx: {}, aiReady, busy: false, main, hints: 0,
      };
      this.clock = h('span', { class: 'clock', title: '本課累計上課時間（暫停時不計）' });
      this.secs = (open.progress || {}).seconds || 0;
      this.stageBar = h('div', { class: 'stages' });
      const vbtn = h('button', { title: '真人語音說明（開／關）', onclick: () => { Voice.on = !Voice.on; localStorage.setItem('xl.voice', Voice.on ? '1' : '0'); if (!Voice.on) Voice.stop(); vbtn.textContent = Voice.on ? '🔊 語音開' : '🔇 語音關'; } }, Voice.on ? '🔊 語音開' : '🔇 語音關');
      const head = h('section', { class: 'class-head' },
        h('h1', {}, L.id + '　' + L.title), this.stageBar, h('span', { class: 'grow' }), this.clock, vbtn,
        h('button', { onclick: () => this.pause(), title: '暫停計時，休息一下' }, '⏸ 暫停休息'),
        h('button', { onclick: () => this.leaveClass(), title: '先下課，下次從這裡繼續' }, '🚪 暫時下課'),
        h('div', { class: 'src' }, (L.source ? '參考：' + L.source + '　' : '') + (st.passed ? '✅ 這一課已經通過，可以複習或再練習。' : '完成實作測驗並答對觀念題，才會解鎖下一課。不限時間，慢慢來。')));
      this.body = h('div');
      main.append(head, this.body);
      if (open.draft) global.UI.toast('歡迎回來！從上次的「' + STAGE_NAME[st.stage] + '」繼續', 'ok');
      this.go(st.stage, true);
      this.startTimer();
    },

    async defaultLesson() {
      const pr = await S.progress();
      if (pr.resume) return pr.resume.lesson;
      const prog = pr.progress || {};
      return (C.lessons.find((L) => (prog[L.id] || {}).status !== 'passed') || C.lessons[0]).id;
    },

    // ---------------------------------------------------------------- 計時、暫停、下課
    startTimer() {
      clearInterval(this.t);
      this.drawClock();
      this.t = setInterval(() => {
        const st = this.st;
        if (!st || st.paused || document.hidden) return;
        st.acc++; this.secs++;
        this.drawClock();
        if (st.acc >= 20) this.flushTick();
      }, 1000);
    },
    drawClock() { this.clock.textContent = '⏱ ' + global.fmtClock(this.secs); },
    flushTick() {
      const st = this.st;
      if (!st || !st.acc) return;
      const n = st.acc; st.acc = 0;
      S.tick(st.sid, st.L.id, n, st.stage).catch(() => 0);
    },
    pause(auto) {
      const st = this.st;
      if (!st || st.paused) return;
      st.paused = true;
      Voice.stop();
      if (this.demoRun) this.demoRun.stopped = true;
      this.flushTick();
      this.saveDraftNow();
      S.event(st.sid, st.L.id, 'pause', auto ? '切到背景，自動暫停' : '暫停休息').catch(() => 0);
      const t0 = Date.now();
      const big = h('div', { class: 'big' }, '00:00');
      const back = h('div', { class: 'pause-back' },
        h('div', { style: { fontSize: '40px' } }, '☕'), h('h2', {}, '休息一下'),
        big, h('p', {}, '計時已暫停，虛擬 Excel 的畫面也幫您保留著。起來走走、喝杯水，眼睛看看遠方。準備好了再按「繼續上課」。'),
        h('div', { class: 'acts' },
          h('button', { class: 'primary big', onclick: () => resume() }, '▶ 繼續上課'),
          h('button', { class: 'big', onclick: () => { resume(true); this.leaveClass(); } }, '🚪 暫時下課')));
      const tt = setInterval(() => { big.textContent = global.fmtClock((Date.now() - t0) / 1000); }, 500);
      const resume = (silent) => {
        clearInterval(tt); back.remove(); st.paused = false;
        if (!silent) S.event(st.sid, st.L.id, 'resume', '休息 ' + global.fmtDur((Date.now() - t0) / 1000) + ' 後繼續').catch(() => 0);
      };
      document.body.append(back);
    },
    autoPause() { this.pause(true); },
    async leaveClass() {
      const st = this.st;
      if (!st) return;
      await this.saveDraftNow();
      this.flushTick();
      await S.event(st.sid, st.L.id, 'leave', '暫時下課（停在' + STAGE_NAME[st.stage] + (st.stage === 'quiz' && this.run ? '第 ' + (this.run.cur + 1) + ' 步' : '') + '）').catch(() => 0);
      await S.endSession(st.sid, st.L.id, 'break').catch(() => 0);
      st.ended = true;
      global.UI.toast('已經記下進度，下次會從「' + STAGE_NAME[st.stage] + '」繼續。辛苦了！', 'ok');
      global.App.go('home');
    },
    leave() {
      clearInterval(this.t);
      Voice.stop();
      this.cleanup();
      const st = this.st;
      if (!st) return;
      this.flushTick();
      if (!st.ended) { this.saveDraftNow(); S.endSession(st.sid, st.L.id, 'break').catch(() => 0); }
      this.st = null;
    },
    cleanup() {
      if (this.demoRun) this.demoRun.stopped = true;
      if (this.run) { this.snapshot(); this.run.stop(); this.run = null; }
      for (const s of [this.sim, this.mini]) if (s) s.destroy();
      this.sim = this.mini = null;
    },

    // ---------------------------------------------------------------- 草稿（虛擬 Excel 狀態也一起存）
    snapshot() {
      const st = this.st;
      if (!st || st.stage !== 'quiz' || !this.sim || !this.run || !st.ex || st.restart) return;
      st.saved = { exId: st.ex.id, sim: this.sim.serialize(), cur: this.run.cur, errors: this.run.errors, stepErr: this.run.stepErr, phase: st.phase || 'task', hints: st.hints };
    },
    saveDraft() { clearTimeout(this.dt); this.dt = setTimeout(() => this.saveDraftNow(), 1500); },
    saveDraftNow() {
      clearTimeout(this.dt);
      const st = this.st;
      if (!st || st.ended || st.passedNow) return Promise.resolve();
      this.snapshot();
      return S.saveDraft(st.L.id, { stage: st.stage, step: st.step, exercise_id: st.ex ? st.ex.id : 0, code: JSON.stringify(st.saved || {}), chat: st.chat.slice(-60) }).catch(() => 0);
    },

    // ---------------------------------------------------------------- 階段切換
    go(stage, first) {
      const st = this.st;
      if (!first && st.stage === 'quiz') this.snapshot();
      Voice.stop();
      this.cleanup();
      st.stage = stage;
      this.stageBar.innerHTML = '';
      const order = STAGES.map((x) => x[0]);
      for (const [k, t] of STAGES) {
        this.stageBar.append(h('button', { class: (k === stage ? 'on' : '') + (order.indexOf(k) < order.indexOf(stage) ? ' done' : ''), onclick: () => this.go(k) }, t));
      }
      this.body.innerHTML = '';
      if (stage === 'explain') this.renderExplain();
      else if (stage === 'demo') this.renderDemo();
      else this.renderQuiz();
      if (!first) { this.flushTick(); S.tick(st.sid, st.L.id, 0, stage).catch(() => 0); this.saveDraft(); }
      st.main.scrollTop = 0; window.scrollTo(0, 0);
    },

    // ---------------------------------------------------------------- ① 講解
    renderExplain() {
      const st = this.st, L = st.L, secs = L.explain || [];
      const sec = secs[st.step] || { h: '', p: '' };
      const aiOut = h('div');
      const q = h('input', { placeholder: '這段哪裡不懂？可以直接問助秘（選填）', style: { flex: 1, minWidth: '200px' } });
      const askAI = async () => {
        if (!st.aiReady) { aiOut.replaceChildren(h('div', { class: 'ai-box' }, '還沒有設定 AI 金鑰，助秘暫時不能換方式講解。可以先看示範動畫，或到「系統 → AI 助秘設定」填入金鑰。')); return; }
        const box = h('div', { class: 'ai-box typing' }, '助秘想一下…');
        aiOut.replaceChildren(box);
        try {
          const ans = await global.AI.explainMore(L, sec, q.value.trim());
          box.classList.remove('typing'); box.innerHTML = C.rich(ans);
          S.event(st.sid, L.id, 'aiexplain', '講解「' + sec.h + '」' + (q.value.trim() ? '：' + q.value.trim() : '（換個方式講）')).catch(() => 0);
          q.value = '';
        } catch (e) { box.classList.remove('typing'); box.textContent = e.message; }
      };
      q.addEventListener('keydown', (e) => { if (e.key === 'Enter') askAI(); });
      const last = st.step >= secs.length - 1;
      let simHost = null;
      if (sec.show) simHost = h('div', { class: 'mini-sim' });
      this.body.append(...[
        st.step === 0 ? h('section', { class: 'card' }, h('h2', {}, '🎯 這一課的學習目標'), h('ul', { class: 'goals' }, (L.goals || []).map((g) => h('li', { html: C.rich(g) })))) : null,
        h('section', { class: 'card explain-sec' + (simHost ? ' with-sim' : '') },
          h('div', { class: 'explain-text' },
            h('div', { class: 'muted small' }, '講解 ' + (st.step + 1) + '／' + secs.length),
            h('h3', {}, sec.h), h('p', { class: 'pre-line', html: C.rich(sec.p) }),
            h('div', { class: 'acts' }, h('button', { onclick: () => Voice.play('ex-' + L.id + '-' + (st.step + 1)) }, '🔊 再聽一次'))),
          simHost,
          h('div', { class: 'row-flex', style: { gap: '6px', flexWrap: 'wrap', marginTop: '8px', flexBasis: '100%' } },
            q, h('button', { onclick: askAI }, '🙋 請助秘換個方式講')),
          aiOut,
          h('div', { class: 'sec-nav' },
            h('button', { disabled: st.step === 0, onclick: () => { st.step--; this.go('explain'); } }, '◀ 上一段'),
            h('div', { class: 'acts' }, secs.map((_, i) => h('button', { class: 'small' + (i === st.step ? ' primary' : ''), onclick: () => { st.step = i; this.go('explain'); } }, i + 1))),
            last ? h('button', { class: 'primary', onclick: () => { S.event(st.sid, L.id, 'explain', '看完講解（' + secs.length + ' 段）').catch(() => 0); this.go('demo'); } }, '看示範動畫 ▶')
              : h('button', { class: 'primary', onclick: () => { st.step++; this.go('explain'); } }, '下一段 ▶')))].filter(Boolean));
      if (simHost) {
        const mini = this.mini = X.create(simHost, { device: (sec.show.setup || {}).device, maxHeight: 420 });
        mini.setup(sec.show.setup || {});
        setTimeout(() => { if (this.mini === mini) mini.mark(sec.show.mark); }, 250);
      }
      Voice.play('ex-' + L.id + '-' + (st.step + 1));
    },

    // ---------------------------------------------------------------- ② 示範動畫
    renderDemo() {
      const st = this.st, L = st.L;
      const tpls = L.exercises || [];
      const host = h('div', { class: 'demo-sim' });
      const cap = h('div', { class: 'demo-cap' }, '按「▶ 播放示範」，看游標在虛擬 Excel 上一步一步操作。');
      const list = h('ol', { class: 'demo-steps' });
      const tabs = h('div', { class: 'acts' });
      let cur = 0;
      const playBtn = h('button', { class: 'primary big', onclick: () => play() }, '▶ 播放示範');
      const stopBtn = h('button', { onclick: () => { if (this.demoRun) this.demoRun.stopped = true; Voice.stop(); } }, '⏹ 停止');
      const speedSel = h('select', { title: '示範速度' }, h('option', { value: '0.7' }, '慢速'), h('option', { value: '1', selected: true }, '正常'), h('option', { value: '1.6' }, '快速'));
      const sim = this.sim = X.create(host, { maxHeight: Math.max(380, window.innerHeight - 250) });
      const exOf = (i) => C.instantiate(L, tpls[i], firstCombo(tpls[i]));
      const prepare = (i) => {
        cur = i;
        const ex = exOf(i);
        [...tabs.children].forEach((b, k) => b.classList.toggle('primary', k === i));
        sim.reset(ex.setup || {});
        list.replaceChildren(...ex.steps.map((s) => h('li', {}, s.say)));
        cap.textContent = '示範題目：' + ex.title.replace(/\*\*/g, '');
        return ex;
      };
      tpls.forEach((t, i) => tabs.append(h('button', { class: 'small', onclick: () => { if (this.demoRun) this.demoRun.stopped = true; prepare(i); } }, '示範 ' + (i + 1) + '：' + C.fill(t.title, firstCombo(t), t.alias || {}))));
      const play = async () => {
        if (this.demoRun && !this.demoRun.stopped) return;
        const ex = prepare(cur);
        const run = this.demoRun = { stopped: false };
        playBtn.disabled = true;
        const lis = [...list.children];
        const sol = T.solution(ex);
        const firstOf = new Map();
        let si = -1;
        ex.steps.forEach((s, k) => { const n = s.play ? s.play.length : 1; firstOf.set(si + 1, k); si += n; });
        await new Promise((r) => setTimeout(r, 400));
        const ok = await X.play(sim, sol, {
          speed: +speedSel.value, stopped: () => run.stopped || this.demoRun !== run || !this.sim,
          onStep: async (i, s) => {
            if (!firstOf.has(i)) return;
            const k = firstOf.get(i);
            lis.forEach((li, j) => { li.classList.toggle('on', j === k); li.classList.toggle('done', j < k); });
            cap.textContent = '第 ' + (k + 1) + ' 步：' + ex.steps[k].say;
            sim.say(ex.steps[k].say);
            await Voice.play('demo-' + L.id + '-' + ex.template + '-' + (k + 1));
          },
        });
        playBtn.disabled = false;
        if (run.stopped || !this.sim) return;
        lis.forEach((li) => { li.classList.remove('on'); li.classList.add('done'); });
        sim.say(ok ? '✅ 示範完成！換您試試看。' : '', 4000);
        cap.textContent = ok ? '✅ 示範完成！可以再看一次、換另一個示範，或開始實作測驗自己動手做。' : '示範被中斷了，可以再按一次播放。';
        if (ok) S.event(st.sid, L.id, 'demo', '看示範動畫「' + ex.title.replace(/\*\*/g, '') + '」').catch(() => 0);
      };
      this.body.append(h('section', { class: 'card' },
        h('h2', {}, '② 示範動畫：看小柯操作一次'),
        h('p', { class: 'muted' }, '游標會自己移動、點擊、打字（藍圈＝按左鍵，橘圈＝按右鍵，綠圈＝拖曳），下方字幕說明每一步。看完可以自己在畫面上試著點點看，再開始測驗。'),
        tabs,
        h('div', { class: 'demo-wrap' }, h('div', { class: 'demo-left' }, host, cap), h('div', { class: 'demo-right' }, h('b', {}, '操作步驟'), list,
          h('div', { class: 'acts' }, playBtn, stopBtn, speedSel),
          h('button', { onclick: () => { if (this.demoRun) this.demoRun.stopped = true; prepare(cur); } }, '↺ 畫面重設')))),
        h('div', { class: 'sec-nav' },
          h('button', { onclick: () => { st.step = Math.max(0, (L.explain || []).length - 1); this.go('explain'); } }, '◀ 回講解'),
          h('button', { class: 'primary big', onclick: () => this.go('quiz') }, '我準備好了，開始實作測驗 ▶')));
      prepare(0);
      setTimeout(() => { if (this.sim === sim && this.st && this.st.stage === 'demo') play(); }, 700);
    },

    // ---------------------------------------------------------------- ③ 實作測驗
    renderQuiz() {
      const st = this.st;
      if (!st.ex) { this.renderPicker(); return; }
      this.renderExercise();
    },

    renderPicker() {
      const st = this.st, L = st.L;
      const n = C.variantCount(L);
      const msg = h('p', { class: 'muted' });
      const choose = async (kind) => {
        if (st.busy) return;
        st.busy = true;
        try {
          let ex;
          if (kind === 'ai') {
            msg.textContent = '🤖 AI 助秘出題中，並在虛擬 Excel 上自動試做一次確認可以完成（約 10～40 秒）…';
            try {
              const draft = await global.AI.newExercise(L, await S.usedTitles(L.id));
              ex = await S.addAIExercise(L.id, draft);
            } catch (e) {
              global.UI.toast('AI 出題沒有成功（' + e.message.slice(0, 80) + '），改用內建題目變化', 'err');
              ex = null;
            }
          }
          if (!ex) { msg.textContent = '出題中…'; ex = await S.pickExercise(L.id); }
          st.ex = ex; st.saved = {}; st.hintIdx = {}; st.hints = 0; st.phase = 'task';
          st.chat.push({ role: 'sys', text: '新題目：' + ex.title.replace(/\*\*/g, '') + (ex.source === 'ai' ? '（AI 出題）' : '') });
          S.event(st.sid, L.id, 'quiz', '出題：' + (ex.source === 'ai' ? 'AI 出題（Excel MCP）' : '內建題目變化') + '「' + ex.title.replace(/\*\*/g, '') + '」').catch(() => 0);
          this.saveDraftNow();
          this.go('quiz');
        } catch (e) { msg.textContent = e.message; }
        st.busy = false;
      };
      this.body.append(h('section', { class: 'card' },
        h('h2', {}, '③ 實作測驗：要怎麼出題？'),
        h('p', {}, '兩種都是「每次不一樣」的題目，不會一直考同一題。您要在虛擬 Excel 上親手操作完成；按錯了，右邊的 AI CAI 助秘會馬上告訴您哪裡錯、怎麼改，但不會幫您做。不限時間，完成後再答 2 題觀念題。'),
        h('div', { class: 'path' },
          h('button', { class: 'step', onclick: () => choose('builtin') }, h('span', { class: 'n' }, '🎲'), h('b', {}, '內建題目變化'), h('small', {}, '這一課有 ' + n + ' 種變化，優先出您還沒做過的。不需要 AI 金鑰。')),
          h('button', { class: 'step', onclick: () => (st.aiReady ? choose('ai') : global.UI.toast('還沒有設定 AI 金鑰：請到「系統 → AI 助秘設定」', 'err')) },
            h('span', { class: 'n' }, '🤖'), h('b', {}, 'AI 出新題（Excel MCP 出題）'), h('small', {}, st.aiReady ? '助秘換一個全新的生活情境出題，並先在虛擬 Excel 上試做確認。' : '需要先設定 Claude API 金鑰。'))),
        msg));
    },

    renderExercise() {
      const st = this.st, L = st.L, ex = st.ex;
      st.restart = false;
      const resume = st.saved && st.saved.exId === ex.id && st.saved.sim ? st.saved : null;
      const host = h('div', { class: 'quiz-sim' });
      const prog = h('ol', { class: 'quiz-steps' });
      const status = h('div', { class: 'quiz-status' });
      const after = h('div');
      const tags = [h('span', { class: 'tag' + (ex.source === 'ai' ? ' ai' : ' mcp') }, ex.source === 'ai' ? '🤖 AI 出題・Excel MCP' : '🎲 內建題目變化'),
        h('span', { class: 'tag' }, '共 ' + ex.steps.length + ' 個步驟'), ex.strict ? h('span', { class: 'tag' }, '注意：點錯會提醒') : null];
      const main = h('div', { class: 'quiz-main' },
        h('section', { class: 'card' }, h('div', { class: 'qmeta' }, tags), h('h2', {}, ex.title.replace(/\*\*/g, '')), h('div', { class: 'qprompt pre-line', html: C.rich(ex.prompt) }),
          h('div', { class: 'acts' },
            h('button', { onclick: () => this.builtinHint() }, '💡 給我提示'),
            h('button', { onclick: async () => { if (await global.UI.confirm('把虛擬 Excel 恢復成題目一開始的樣子，從第 1 步重新做？')) { st.saved = {}; st.restart = true; S.event(st.sid, L.id, 'retry', '重新開始這一題').catch(() => 0); this.go('quiz'); } } }, '↺ 重新開始'),
            h('button', { onclick: async () => { if (await global.UI.confirm('換一道題目？', '換一題')) { st.ex = null; st.saved = {}; this.go('quiz'); } } }, '🔄 換一題'),
            h('button', { onclick: () => this.go('demo') }, '◀ 回去看示範'))),
        h('div', { class: 'quiz-simwrap' }, host, this.mcpBox = h('div', { class: 'mcp-prep' })),
        h('div', { class: 'card quiz-prog' }, status, prog),
        after);
      this.body.append(h('div', { class: 'quiz' }, main, this.renderTutor()));
      this.progEl = prog; this.statusEl = status; this.afterEl = after;

      const sim = this.sim = X.create(host, Object.assign({ maxHeight: Math.max(380, window.innerHeight - 200) }, resume ? { state: JSON.parse(resume.sim) } : { device: (ex.setup || {}).device }));
      if (resume) { sim.render(); st.hints = resume.hints || 0; }
      const startRun = () => {
        const run = this.run = T.start(sim, ex, {
          onStep: (i) => { this.drawProg(); this.saveDraft(); if (i === 0 || i % 2) S.event(st.sid, L.id, 'step', '完成第 ' + (i + 1) + ' 步：' + ex.steps[i].say).catch(() => 0); },
          onMistake: (m) => this.onMistake(m),
          onDone: () => this.taskDone(),
        });
        if (resume) { run.cur = resume.cur || 0; run.errors = resume.errors || 0; run.stepErr = resume.stepErr || {}; }
        this.drawProg();
        if (resume && resume.phase === 'choice') { run.done = true; this.taskDone(true); }
      };
      if (resume) { this.mcpBox.remove(); startRun(); return; }
      this.mcpPrep(ex).then(() => {
        if (this.sim !== sim) return;
        sim.setup(ex.setup || {});
        startRun();
        S.event(st.sid, L.id, 'mcp', 'Excel MCP 佈置練習環境：' + describeSetup(ex.setup)).catch(() => 0);
      });
    },

    /** Excel MCP 佈置練習環境的動畫（開活頁簿、填資料、設定格式） */
    async mcpPrep(ex) {
      const box = this.mcpBox;
      const lines = mcpLines(ex);
      box.replaceChildren(h('div', { class: 'mcp-card' }, h('div', { class: 'mcp-title' }, '🧩 Excel MCP 正在佈置練習環境…'), h('pre', { class: 'mcp-log' })));
      const log = box.querySelector('.mcp-log');
      for (const ln of lines) {
        if (!this.sim) return;
        log.textContent += '› ' + ln + '\n';
        await new Promise((r) => setTimeout(r, 260));
      }
      log.textContent += '✔ 環境準備完成，請開始操作！\n';
      await new Promise((r) => setTimeout(r, 500));
      box.classList.add('fade');
      setTimeout(() => box.remove(), 400);
    },

    drawProg() {
      const st = this.st, ex = st.ex, run = this.run;
      if (!run || !this.progEl) return;
      const items = [];
      ex.steps.forEach((s, i) => {
        if (i < run.cur) items.push(h('li', { class: 'done' }, '✅ ' + s.say));
        else if (i === run.cur) items.push(h('li', { class: 'on' }, '👉 第 ' + (i + 1) + ' 步：？（自己想想看，卡住可以按「💡 給我提示」或問助秘）'));
      });
      const left = ex.steps.length - run.cur - 1;
      if (left > 0) items.push(h('li', { class: 'muted' }, '…後面還有 ' + left + ' 步'));
      this.progEl.replaceChildren(...items);
      const pct = Math.round(run.cur / ex.steps.length * 100);
      this.statusEl.replaceChildren(h('b', {}, '進度 ' + run.cur + '／' + ex.steps.length), h('div', { class: 'bar' }, h('i', { style: { width: pct + '%' } })),
        h('span', { class: 'muted small' }, '操作錯誤 ' + run.errors + ' 次・看提示 ' + st.hints + ' 次'));
    },

    onMistake(m) {
      const st = this.st;
      this.addChat('ai', '⚠️ ' + m.msg);
      if (this.sim) this.sim.say('⚠️ ' + m.raw, 5000);
      S.event(st.sid, st.L.id, 'error', '第 ' + (m.index + 1) + ' 步「' + m.step.say + '」：' + m.raw).catch(() => 0);
      S.event(st.sid, st.L.id, 'hint', '（操作錯誤自動提示）' + m.msg).catch(() => 0);
      if (m.count >= 3 && m.step.t && this.sim) this.sim.mark(m.step.t) && setTimeout(() => this.sim && this.sim.mark(null), 4000);
      this.drawProg();
      this.saveDraft();
    },

    /** 實作完成 → 觀念選擇題 */
    taskDone(resumed) {
      const st = this.st, L = st.L;
      st.phase = 'choice';
      this.drawProg();
      if (this.sim) this.sim.say('🎉 實作完成！', 3000);
      if (!resumed) {
        this.addChat('ai', '🎉 實作完成！您全部是自己動手做到的，很棒！下面還有 2 題觀念題，答對就通過這一課。');
        S.event(st.sid, L.id, 'task', '實作完成（操作錯誤 ' + this.run.errors + ' 次）').catch(() => 0);
      }
      this.saveDraftNow();
      const qs = shuffle((L.choices || []).slice()).slice(0, 2).map((q) => {
        const opts = shuffle(q.opts.map((o, i) => ({ o, right: i === 0 })));
        return { q: q.q, opts, why: q.why };
      });
      const sel = qs.map(() => -1);
      const box = h('section', { class: 'card choice-card' }, h('h2', {}, '✏️ 觀念題（' + qs.length + ' 題）'),
        qs.map((q, i) => h('div', { class: 'choice' }, h('p', {}, h('b', {}, (i + 1) + '. '), q.q),
          q.opts.map((o, k) => h('label', {}, h('input', { type: 'radio', name: 'ch' + i, onchange: () => { sel[i] = k; } }), ' ', o.o)))));
      const res = h('div');
      const sub = h('button', { class: 'primary big', onclick: async () => {
        if (sel.some((x) => x < 0)) { global.UI.toast('每一題都要選一個答案喔', 'err'); return; }
        sub.disabled = true;
        const ok = qs.filter((q, i) => q.opts[sel[i]].right).length;
        const passed = ok === qs.length;
        const r = await S.finishQuiz(st.sid, st.ex, { task: true, errors: this.run ? this.run.errors : 0, hints: st.hints, choiceOk: ok, choiceTotal: qs.length, passed }).catch((e) => ({ error: e.message }));
        if (r.error) { res.replaceChildren(h('div', { class: 'result-box fail' }, r.error)); sub.disabled = false; return; }
        if (passed) { this.passed(r); return; }
        res.replaceChildren(h('div', { class: 'result-box fail' }, h('h3', {}, '答對 ' + ok + '／' + qs.length + '，再想一想'),
          qs.map((q, i) => (q.opts[sel[i]].right ? null : h('p', {}, '❌ ' + q.q + (q.why ? '　💡 ' + q.why : '')))),
          h('p', { class: 'muted small' }, '實作的部分已經完成了，不用重做。按「換兩題再答」重新作答。'),
          h('button', { class: 'primary', onclick: () => { box.remove(); this.taskDone(true); } }, '換兩題再答')));
        S.event(st.sid, L.id, 'error', '觀念題答對 ' + ok + '／' + qs.length).catch(() => 0);
      } }, '✅ 送出答案');
      box.append(sub, res);
      this.afterEl.replaceChildren(box);
      setTimeout(() => box.scrollIntoView({ behavior: 'smooth', block: 'start' }), 200);
    },

    passed(r) {
      const st = this.st, L = st.L;
      st.passedNow = true; st.passed = true; st.ended = true;
      const next = r.next ? C.lesson(r.next) : null;
      this.afterEl.replaceChildren(h('div', { class: 'result-box pass' }, h('h3', {}, '🎉 恭喜通過 ' + L.id + '！'), h('p', {}, next ? '下一課已經解鎖。' : '全部課程完成！')));
      global.UI.dialog({
        title: '🎉 恭喜通過 ' + L.id, width: '440px',
        body: h('div', {}, h('p', { class: 'msg' }, '「' + L.title + '」完成！本課上課時間 ' + global.fmtDur(this.secs) + '，操作錯誤 ' + (this.run ? this.run.errors : 0) + ' 次。'),
          next ? h('p', {}, '下一課：' + next.id + ' ' + next.title) : h('p', {}, '🎓 全部課程都完成了，您已經是 Excel 高手了！')),
        buttons: [{ text: '回課程目錄', onclick: () => global.App.go('catalog') }].concat(next ? [{ text: '上下一課 ▶', cls: 'primary', onclick: () => global.App.go('classroom', next.id) }] : []),
      });
    },

    // ---------------------------------------------------------------- AI CAI 助秘（只給提示）
    renderTutor() {
      const st = this.st;
      this.chatBox = h('div', { class: 'chat' });
      if (!st.chat.some((m) => m.role === 'ai')) st.chat.unshift({ role: 'ai', text: '嗨，我是 AI CAI 助秘 👋\n請在左邊的虛擬 Excel 上自己動手做。按錯了我會馬上告訴您哪裡不對；不知道下一步也可以問我。\n不過我只能給「提示」，不能幫您操作喔，加油！' + (st.aiReady ? '' : '\n\n（目前沒有設定 AI 金鑰，我會用內建提示回答。）') });
      for (const m of st.chat) this.chatBox.append(bubble(m));
      const ta = h('textarea', { placeholder: '問助秘…（Enter 送出，Shift＋Enter 換行）' });
      ta.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); send(); } });
      const send = (text) => { const q = (text || ta.value).trim(); if (!q) return; ta.value = ''; this.ask(q); };
      const quick = h('div', { class: 'quick' },
        h('button', { onclick: () => send('我看不太懂這題要做什麼，可以提示一下嗎？') }, '看不懂題目'),
        h('button', { onclick: () => send('下一步我應該找畫面的哪裡？') }, '下一步在哪'),
        h('button', { onclick: () => send('我剛剛哪裡做錯了？') }, '我哪裡錯了'),
        h('button', { onclick: () => this.builtinHint() }, '💡 內建提示'));
      setTimeout(() => { this.chatBox.scrollTop = 1e9; }, 30);
      return h('aside', { class: 'card tutor' },
        h('div', { class: 'tutor-head' }, h('img', { src: 'icons/icon-192.png', alt: '' }), h('div', {}, h('b', {}, 'AI CAI 助秘'), h('small', {}, '隨時在旁邊・只給提示，不替您操作'))),
        this.chatBox, quick, h('div', { class: 'chat-in' }, ta, h('button', { class: 'primary', onclick: () => send() }, '送出')));
    },
    addChat(role, text) {
      const st = this.st;
      if (!st) return;
      const m = { role, text };
      st.chat.push(m);
      if (this.chatBox && this.chatBox.isConnected) { this.chatBox.append(bubble(m)); this.chatBox.scrollTop = 1e9; }
      this.saveDraft();
    },
    /** 內建提示：同一步一層一層給——先說這一步要做什麼，再給位置，再用聚光框指出來 */
    builtinHint() {
      const st = this.st, ex = st.ex, run = this.run;
      if (!ex || !run) return;
      if (run.done) { this.addChat('ai', '實作已經完成了！下面的觀念題回想一下講解的內容就可以答出來。'); return; }
      const s = ex.steps[run.cur];
      const lv = st.hintIdx[run.cur] = (st.hintIdx[run.cur] || 0) + 1;
      const general = (ex.hints || [])[Math.min(run.cur, (ex.hints || []).length - 1)];
      let t;
      if (lv === 1) t = '💡 這一步要做的是：「' + s.say + '」' + (general && general !== s.say ? '\n（' + general + '）' : '');
      else if (lv === 2) t = '💡 位置提示：' + (s.where || general || '看看畫面上有沒有跟題目文字一樣的按鈕或圖示。');
      else { t = '💡 我用紅色框標出要操作的地方了，看到了嗎？（我只指出位置，還是要您自己動手喔）'; const tgt = s.t || ((s.play || []).find((p) => p.t) || {}).t; if (!(tgt && this.sim && this.sim.mark(tgt))) t = '💡 ' + (s.where || '請照題目文字一步一步來，也可以回去看一次示範動畫。'); else setTimeout(() => this.sim && this.sim.mark(null), 5000); }
      st.hints++;
      this.addChat('ai', t);
      this.drawProg();
      S.event(st.sid, st.L.id, 'hint', '內建提示（第 ' + (run.cur + 1) + ' 步，第 ' + lv + ' 層）：' + t.replace(/^💡 /, '')).catch(() => 0);
    },
    async ask(q) {
      const st = this.st;
      this.addChat('me', q);
      S.event(st.sid, st.L.id, 'ask', q).catch(() => 0);
      if (!st.aiReady || !st.ex || !this.run) {
        if (!st.aiReady) this.addChat('sys', '（沒有設定 AI 金鑰，改用內建提示）');
        this.builtinHint();
        return;
      }
      const wait = { role: 'ai', text: '助秘想一下…' };
      const b = bubble(wait); b.classList.add('typing');
      this.chatBox.append(b); this.chatBox.scrollTop = 1e9;
      try {
        const run = this.run, ex = st.ex, s = ex.steps[run.cur] || {};
        const ctx = { index: run.cur, step: s.say, where: s.where, done: ex.steps.slice(0, run.cur).map((x) => x.say), mistakes: run.mistakes.map((m) => m.msg), screen: screenSummary(this.sim) };
        const ans = await global.AI.hint(st.L, ex, ctx, st.chat.slice(0, -1), q);
        b.remove();
        st.hints++;
        this.addChat('ai', ans);
        this.drawProg();
        S.event(st.sid, st.L.id, 'hint', ans).catch(() => 0);
      } catch (e) { b.remove(); this.addChat('sys', e.message); }
    },
  };

  function bubble(m) {
    return h('div', { class: 'bubble ' + (m.role === 'me' ? 'me' : m.role === 'sys' ? 'sys' : 'ai'), html: C.rich(m.text) });
  }
  function shuffle(a) { for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; }
  function firstCombo(t) { const v = {}; for (const k of Object.keys(t.params || {})) v[k] = t.params[k][0]; return v; }
  function describeSetup(sc) {
    sc = sc || {};
    const out = [];
    if (sc.scene && sc.scene !== 'excel') out.push({ off: '電腦關機中', desk: '桌面', xlstart: 'Excel 啟動畫面' }[sc.scene] || sc.scene);
    if (sc.sheets) out.push(sc.sheets.length + ' 張工作表（' + sc.sheets.map((s) => s.name).join('、') + '）');
    if (sc.file) out.push('檔案「' + (sc.file.name || sc.file) + '」');
    return out.join('、') || '空白活頁簿';
  }
  function mcpLines(ex) {
    const sc = ex.setup || {};
    const out = [];
    if (sc.scene === 'off') out.push('excel.power(關機狀態' + (sc.device === 'laptop' ? '・筆電' : '・桌機') + ')');
    else if (sc.scene === 'desk') out.push('excel.desktop()');
    else out.push('excel.workbook.new(' + (sc.file ? '"' + (sc.file.name || sc.file) + '"' : '活頁簿1') + ')');
    for (const s of sc.sheets || []) {
      const rows = (s.data || []).length, cols = Math.max(0, ...(s.data || []).map((r) => r.length));
      out.push('excel.sheet.add("' + s.name + '")' + (rows ? '.fill(' + rows + ' 列 × ' + cols + ' 欄)' : ''));
      if (s.fmt) out.push('  .format(' + Object.keys(s.fmt).length + ' 個範圍)');
      if (s.charts && s.charts.length) out.push('  .chart.add(' + s.charts.length + ')');
      if (s.cf && s.cf.length) out.push('  .conditionalFormat(' + s.cf.length + ')');
      if (s.protect) out.push('  .protect()');
    }
    for (const n of Object.keys(sc.names || {})) out.push('excel.names.add("' + n + '")');
    for (const n of Object.keys(sc.files || {})) out.push('excel.files.create("' + n + '")');
    out.push('excel.task.load("' + ex.title.replace(/\*\*/g, '').slice(0, 30) + '"，共 ' + ex.steps.length + ' 步)');
    return out;
  }
  function screenSummary(sim) {
    if (!sim) return '';
    const st = sim.st, ui = st.ui || {};
    if (st.scene !== 'excel') return '畫面：' + ({ off: '電腦關機', boot: '開機中', lock: '鎖定畫面', desk: 'Windows 桌面', xlstart: 'Excel 啟動畫面', shut: '關機中' }[st.scene] || st.scene);
    const M = global.XLModel, Cc = global.XLCalc;
    const s = M.cur(st.wb);
    const a = Cc.addr(ui.act.r, ui.act.c);
    const txt = M.inputText(s, a);
    return '工作表「' + s.name + '」；選取 ' + Cc.rangeStr(ui.sel) + '；作用儲存格 ' + a + (txt ? '（內容：' + txt + '）' : '（空白）') + '；索引標籤：' + ui.tab +
      (ui.edit ? '；正在編輯：' + ui.edit.text : '') + (ui.dlg ? '；開著對話框 ' + ui.dlg.id : '') + (ui.menu ? '；開著選單 ' + ui.menu.id : '') + (ui.ctx ? '；右鍵選單開著' : '') + (ui.bs ? '；在「檔案」頁面' : '');
  }
  global.App.register('classroom', page);
})(window);
