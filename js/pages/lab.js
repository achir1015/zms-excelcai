/* 虛擬練習場：一個可以自由操作的虛擬 Excel（不計分、不算進度）。
 * 可以選情境（空白活頁簿、業績表、家計簿、成績單、從關機開始…），右邊即時顯示「您剛剛做了什麼」。
 * 虛擬 Excel 的狀態存在這台裝置，下次打開還在。 */
(function (global) {
  'use strict';
  const { h } = global.UI;
  const X = global.Excel;
  const KEY = 'xl.lab';

  const SALES = [['業務員', '地區', '一月', '二月', '三月', '合計'], ['王小明', '北區', 120, 135, 128, ''], ['李美華', '南區', 98, 110, 121, ''], ['陳大同', '北區', 150, 142, 160, ''], ['林佳穎', '中區', 87, 95, 102, ''], ['張家豪', '南區', 132, 128, 140, ''], ['黃怡君', '中區', 110, 118, 99, '']];
  const HOME = [['日期', '類別', '項目', '收入', '支出'], ['2026/1/3', '薪資', '一月薪水', 52000, ''], ['2026/1/5', '飲食', '超市採買', '', 1850], ['2026/1/8', '居家', '水電費', '', 2300], ['2026/1/12', '交通', '加油', '', 1200], ['2026/1/15', '飲食', '聚餐', '', 1680], ['2026/1/20', '其他', '二手拍賣', 1500, ''], ['2026/1/26', '居家', '網路費', '', 999]];
  const SCORE = [['座號', '姓名', '國文', '英文', '數學', '總分', '平均'], [1, '陳小安', 88, 92, 79, '', ''], [2, '林大維', 72, 65, 90, '', ''], [3, '黃思妤', 95, 89, 93, '', ''], [4, '吳承恩', 60, 58, 71, '', ''], [5, '劉雅婷', 83, 97, 85, '', ''], [6, '蔡明哲', 77, 80, 66, '', '']];
  const SCENES = [
    ['📄 空白活頁簿', '什麼都沒有，自由練習輸入與公式', { scene: 'excel' }],
    ['📊 業務業績表', '練習加總、排序、篩選、圖表、樞紐分析', { scene: 'excel', file: '第一季業績', sheets: [{ name: '業績', data: SALES, fmt: { 'A1:F1': { b: true, fill: 'lightgreen' } }, cw: { A: 10 } }] }],
    ['🏠 家庭收支表', '練習日期、SUMIF、格式化條件', { scene: 'excel', file: '家計簿', sheets: [{ name: '一月', data: HOME, fmt: { 'A1:E1': { b: true, fill: 'orange' }, 'D2:E8': { nf: 'comma' } }, cw: { A: 12, C: 12 } }] }],
    ['🎓 成績單', '練習平均、RANK、IF、絕對參照', { scene: 'excel', file: '期中考成績', sheets: [{ name: '成績', data: SCORE, fmt: { 'A1:G1': { b: true, fill: 'lightblue', align: 'center' } } }] }],
    ['⏻ 從關機開始', '按主機電源鍵開機 → 開啟 Excel', { scene: 'off', device: 'pc' }],
    ['💻 筆電關機中', '按筆電鍵盤右上角的電源鍵', { scene: 'off', device: 'laptop' }],
    ['🖥️ Windows 桌面', '從桌面或開始功能表啟動 Excel', { scene: 'desk' }],
  ];
  const ACT = { click: '按一下左鍵', dblclick: '連按兩下左鍵', rclick: '按一下右鍵', drag: '拖曳', key: '按鍵盤', set: '調整', edit: '輸入儲存格', paste: '貼上', sort: '排序', filter: '篩選', chart: '建立圖表', fill: '自動填滿', save: '儲存檔案', formulaError: '⚠️ 公式有錯', dvfail: '⚠️ 不符合資料驗證' };
  global.App.register('lab', {
    render(main) {
      const host = h('div', { class: 'lab-sim' });
      const log = h('ol', { class: 'lab-log', reversed: true });
      const scenes = h('div', { class: 'lab-scenes' }, SCENES.map(([t, d, sc]) => h('button', { class: 'step', onclick: () => this.load(sc, t) }, h('b', {}, t), h('small', {}, d))));
      main.append(h('section', { class: 'card' }, h('h2', {}, '🧪 虛擬練習場'),
        h('p', { class: 'muted' }, '這是一個可以自由操作的虛擬 Excel：不計分、不算進度，怎麼改都不會弄壞真正的檔案。選一個情境開始，右邊會顯示您每一個操作（輸入了什麼公式、按了哪個按鈕）。')),
      h('div', { class: 'lab' },
        h('div', {}, h('section', { class: 'card' }, h('h4', {}, '選擇情境'), scenes)),
        h('div', { class: 'lab-main' }, host),
        h('section', { class: 'card lab-list' }, h('h4', {}, '您剛剛做了什麼'), log,
          h('button', { onclick: () => { log.innerHTML = ''; } }, '清除紀錄'))));
      this.log = log;
      let saved = null;
      try { saved = JSON.parse(localStorage.getItem(KEY) || 'null'); } catch (e) { saved = null; }
      this.sim = X.create(host, saved ? { state: saved } : {});
      if (saved) this.sim.render(); else this.sim.setup(SCENES[1][2]);
      this.sim.on((ev) => {
        if (!ACT[ev.a]) return;
        if (ev.a === 'click' && /^cell:/.test(ev.t || '')) return;
        const txt = ev.a === 'edit' ? '✏️ ' + ev.cell + ' ← ' + ev.value : ev.a === 'formulaError' ? ACT[ev.a] + '：' + (ev.error || '') : ev.a === 'save' ? '💾 儲存成「' + ev.name + '.' + ev.ext + '」'
          : ACT[ev.a] + (ev.a === 'key' ? '：' + X.keyLabel(ev.keys || ev.t.slice(4)) : (ev.l ? '：' + ev.l : ''));
        log.prepend(h('li', { class: ev.a }, txt));
        while (log.children.length > 60) log.lastChild.remove();
        clearTimeout(this.st); this.st = setTimeout(() => this.save(), 1500);
      });
    },
    load(sc, t) {
      this.sim.reset(JSON.parse(JSON.stringify(sc)));
      this.log.prepend(h('li', { class: 'sys' }, '— 換成情境：' + t + ' —'));
      this.save();
    },
    save() { try { if (this.sim) localStorage.setItem(KEY, this.sim.serialize()); } catch (e) { /* 空間不足就不存 */ } },
    leave() { this.save(); if (this.sim) this.sim.destroy(); this.sim = null; },
  });
})(window);
