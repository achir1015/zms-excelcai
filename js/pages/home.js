/* 首頁：歡迎、整體進度百分比、繼續上課、上課方式說明。 */
(function (global) {
  'use strict';
  const { h } = global.UI;
  const P = global.Platform;
  const C = global.Course;

  const HOW = [
    ['1', '講解', '一段一段說明，畫面上用紅框指出位置，配真人語音'],
    ['2', '示範動畫', '游標自己在虛擬 Excel 上操作一次，字幕＋真人語音說明每一步'],
    ['3', '實作測驗', 'Excel MCP 佈置工作表與資料，您親手操作；做錯會馬上針對錯誤提示'],
    ['4', '通過', '實作完成＋觀念題全對才解鎖下一課；可以隨時暫停或暫時下課'],
  ];

  global.App.register('home', {
    async render(main) {
      const name = P.user ? P.user.name : '';
      const resumeBox = h('div', { class: 'acts' }, h('span', { class: 'muted' }, '讀取進度中…'));
      const hero = h('section', { class: 'hero' },
        h('div', {}, h('h1', {}, (name ? name + '，' : '') + '歡迎來到 Excel 學習 CAI！'),
          h('p', {}, '從開機、啟動 Excel、輸入資料，到公式函數、格式、排序篩選、圖表、樞紐分析、列印與巨集，共 ' + C.lessons.length + ' 課。每一課先講解、看示範動畫，再到「虛擬 Excel」上親手練習；按錯了 AI CAI 助秘會告訴您哪裡錯，但只給提示、不會替您操作。不限時間，通過了才往下一課。'),
          resumeBox));
      const how = h('section', { class: 'card' }, h('h2', {}, '每一課怎麼上'),
        h('div', { class: 'path' }, HOW.map(([n, t, d]) => h('div', { class: 'step' }, h('span', { class: 'n' }, n), h('b', {}, t), h('small', {}, d)))));
      const stats = h('section', { class: 'card' }, h('h2', {}, '我的進度'), h('div', { class: 'muted' }, '讀取中…'));
      main.append(hero, how, stats);

      try {
        const [pr, s] = await Promise.all([global.Store.progress(), global.Store.summary()]);
        const prog = pr.progress || {};
        const pc = global.App.percent(prog);
        // 下一課：草稿優先，其次第一個沒通過的課
        let target = pr.resume ? C.lesson(pr.resume.lesson) : null;
        if (!target) target = C.lessons.find((L) => (prog[L.id] || {}).status !== 'passed') || null;
        resumeBox.innerHTML = '';
        if (target) {
          const started = !!prog[target.id];
          resumeBox.append(
            h('button', { class: 'primary big', onclick: () => global.App.go('classroom', target.id) }, (started ? '▶ 繼續上課：' : '▶ 開始上課：') + target.id + ' ' + target.title),
            h('button', { class: 'big', onclick: () => global.App.go('catalog') }, '📚 課程目錄'),
            h('button', { class: 'big', onclick: () => global.Guide && global.Guide.menu() }, '🔊 聽語音教學'));
          if (pr.resume) resumeBox.append(h('p', { class: 'hint', style: { flexBasis: '100%' } }, '上次停在「' + ({ explain: '講解', demo: '示範動畫', quiz: '實作測驗' }[pr.resume.stage] || '講解') + '」（' + pr.resume.at + '），會從那裡接著上。'));
        } else {
          resumeBox.append(h('b', {}, '🎓 恭喜！全部課程都通過了。'), h('button', { class: 'big', onclick: () => global.App.go('lab') }, '🧪 到虛擬練習場自由練習'));
        }
        const c = s.counts || {};
        stats.innerHTML = '';
        stats.append(h('h2', {}, '我的進度'),
          h('div', { class: 'prog-bar', title: pc.pct + '%' }, h('i', { style: { width: pc.pct + '%' } })),
          h('p', {}, '已通過 ', h('b', {}, pc.passed), ' ／ ' + pc.total + ' 課，進度 ', h('b', {}, pc.pct + '%')),
          h('div', { class: 'kpis' },
            kpi(s.sessions || 0, '上課次數'), kpi(global.fmtDur(s.seconds), '上課時間'),
            kpi(c.ask || 0, '發問次數'), kpi(c.hint || 0, '助秘提示'), kpi(c.error || 0, '操作錯誤（學習中）'), kpi(c.pass || 0, '通過課數')),
          h('p', { class: 'muted small' }, s.last ? '最近一次上課：' + s.last : '還沒有上課紀錄。'),
          !P.desktop ? h('p', { class: 'hint small' }, '線上版的進度存在這台裝置的瀏覽器裡；想先看看紀錄長什麼樣子，可以到「系統 → 虛擬範例」載入範例。') : null);
      } catch (e) { stats.append(h('p', { class: 'muted' }, e.message)); }
    },
  });
  function kpi(v, t) { return h('div', { class: 'kpi' }, h('b', {}, v), h('small', {}, t)); }
})(window);
