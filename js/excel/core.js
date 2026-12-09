/* 虛擬 Excel（教學用模擬器）核心：狀態、情境設定、畫面（電腦開關機、Windows 桌面、Excel 首頁、活頁簿視窗：
 * 功能區、名稱方塊、資料編輯列、儲存格、工作表索引標籤、狀態列、對話框、右鍵選單、圖表、樞紐分析表欄位）。
 *
 * 所有可以操作的東西都有 data-t（目標代號）與 data-l（中文名稱）。學員的每個操作都會送出事件 { a, t, l, … }，
 * 給題目引擎（task.js）判斷對錯。操作的處理在 act.js；狀態檢查、自動示範、自動試做在 check.js。
 *
 * 目標代號（題目、示範動畫用）：
 *   電腦：hw:power 主機電源鍵、hw:mon 螢幕電源、lock 鎖定畫面、desk:excel 桌面 Excel 圖示、tb:start 開始、tb:excel 工作列 Excel、
 *         start:excel、start:power、power:shutdown|restart|sleep
 *   Excel 首頁：xl:blank 空白活頁簿、xl:tpl:<範本>、xl:recent:<檔名>
 *   視窗：qa:save 儲存、qa:undo 復原、qa:redo、xl:close 關閉、win:min
 *   功能區：tab:file|home|insert|layout|formulas|data|review|view|chart、rb:<指令>（見 RIBBON）、menu:<選單>:<項目>、color:<顏色>
 *   表格：cell:B3、col:C、row:4、all（全選）、fill 填滿控點、coledge:C 欄的右邊界、namebox 名稱方塊、fbar 資料編輯列、fx 插入函數
 *         sheet:<名稱>、sheet:add、sheetname 改名輸入框、flt:<欄> 篩選鈕、dvdrop 下拉清單鈕、zoom:+|-
 *   右鍵選單：ctx:<項目>；對話框：dlg:<對話框>:<欄位|ok|cancel>；後台（檔案）：bs:<項目>
 *   圖表：chart:<id>、chart:<id>:title、chartbtn:el、chartel:<項目>；樞紐分析表欄位：pv:<欄位>:rows|cols|vals|filter|off、pv:fn */
(function (global) {
  'use strict';
  const X = global.XLCalc, M = global.XLModel;
  const { addr, colName, colNum, parseAddr, parseRange, rangeStr } = X;
  const W = 1280, H = 720;
  const esc = (s) => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const attr = (t, l) => ' data-t="' + esc(t) + '"' + (l ? ' data-l="' + esc(l) + '"' : '');
  const MAXR = 1000, MAXC = 60;

  const Excel = { W, H, esc, attr, MAXR, MAXC };

  // ================================================================ 色彩、格式
  const COLORS = [
    ['yellow', '黃色', '#FFFF00'], ['lightgreen', '淺綠色', '#92D050'], ['lightblue', '淺藍色', '#9BC2E6'], ['orange', '橙色', '#F4B084'],
    ['pink', '粉紅色', '#FFC7CE'], ['gray', '灰色', '#D9D9D9'], ['red', '紅色', '#FF0000'], ['blue', '藍色', '#0070C0'],
    ['green', '綠色', '#00B050'], ['purple', '紫色', '#7030A0'], ['black', '黑色', '#000000'], ['white', '白色', '#FFFFFF'], ['none', '無色彩', ''],
  ];
  Excel.COLORS = COLORS;
  Excel.colorHex = (k) => { const c = COLORS.find((x) => x[0] === k || x[2].toLowerCase() === String(k || '').toLowerCase()); return c ? c[2] : k; };
  Excel.colorName = (hex) => { const c = COLORS.find((x) => x[2].toLowerCase() === String(hex || '').toLowerCase() || x[0] === hex); return c ? c[1] : hex; };
  const NF = [['general', '通用格式'], ['number', '數值'], ['currency', '貨幣'], ['acct', '會計專用'], ['date', '簡短日期'], ['longdate', '詳細日期'], ['weekday', '星期'], ['time', '時間'], ['percent', '百分比'], ['comma', '千分位'], ['text', '文字']];
  Excel.NF = NF;
  const NF_NAME = Object.fromEntries(NF);
  Excel.NF_NAME = NF_NAME;

  // ================================================================ 功能區
  // [目標, 名稱, 圖示, 大按鈕?, 下拉選單 id]
  const RIBBON = {
    home: [
      ['剪貼簿', [['rb:paste', '貼上', '📋', 1, 'paste'], ['rb:cut', '剪下', '✂'], ['rb:copy', '複製', '⧉'], ['rb:painter', '複製格式', '🖌']]],
      ['字型', [['rb:size', '字型大小', '', 0, 'size'], ['rb:grow', '放大字型', 'A<sup>+</sup>'], ['rb:shrink', '縮小字型', 'A<sup>-</sup>'], '|', ['rb:bold', '粗體', '<b>B</b>'], ['rb:italic', '斜體', '<i>I</i>'], ['rb:underline', '底線', '<u>U</u>'], ['rb:border', '框線', '▦', 0, 'border'], ['rb:fill', '填滿色彩', '🪣', 0, 'fill'], ['rb:color', '字型色彩', '<span class="xl-fc">A</span>', 0, 'fcolor']]],
      ['對齊方式', [['rb:alignL', '靠左對齊', '⫷'], ['rb:alignC', '置中', '☰'], ['rb:alignR', '靠右對齊', '⫸'], '|', ['rb:wrap', '自動換列', '↵'], ['rb:merge', '跨欄置中', '⇔', 0, 'merge']]],
      ['數值', [['rb:nf', '數值格式', '', 0, 'nf'], '|', ['rb:currency', '會計數字格式', '$'], ['rb:percent', '百分比樣式', '%'], ['rb:comma', '千分位樣式', ','], ['rb:decInc', '增加小數位數', '.0→'], ['rb:decDec', '減少小數位數', '←.0']]],
      ['樣式', [['rb:cf', '設定格式化的條件', '▤', 1, 'cf'], ['rb:table', '格式化為表格', '▦', 1, 'table']]],
      ['儲存格', [['rb:insert', '插入', '⊞', 1, 'insert'], ['rb:delete', '刪除', '⊟', 1, 'delete'], ['rb:format', '格式', '⬚', 1, 'format']]],
      ['編輯', [['rb:autosum', '自動加總', 'Σ', 1, 'autosum'], ['rb:clear', '清除', '⌫', 0, 'clear'], ['rb:sortfilter', '排序與篩選', '⇅', 0, 'sf'], ['rb:find', '尋找與選取', '🔍', 0, 'find']]],
    ],
    insert: [
      ['表格', [['rb:pivot', '樞紐分析表', '⊞', 1], ['rb:tableI', '表格', '▦', 1]]],
      ['圖表', [['rb:chart:column', '直條圖', '📊', 1], ['rb:chart:bar', '橫條圖', '▬', 1], ['rb:chart:line', '折線圖', '📈', 1], ['rb:chart:pie', '圓形圖', '◔', 1], ['rb:chart:doughnut', '環圈圖', '◎'], ['rb:chart:area', '區域圖', '◭'], ['rb:chart:scatter', '散佈圖', '⁘']]],
      ['文字', [['rb:hf', '頁首及頁尾', '▭', 1]]],
    ],
    layout: [
      ['版面設定', [['rb:margins', '邊界', '⬚', 1, 'margins'], ['rb:orient', '方向', '⤾', 1, 'orient'], ['rb:pagesetup', '版面設定', '⚙', 1]]],
      ['配合調整大小', [['rb:fit', '縮放', '⇲', 1, 'fit']]],
      ['工作表選項', [['rb:gridlines', '格線', '#', 1]]],
    ],
    formulas: [
      ['函數庫', [['rb:fx', '插入函數', '<i>fx</i>', 1], ['rb:autosum2', '自動加總', 'Σ', 1, 'autosum']]],
      ['已定義之名稱', [['rb:defname', '定義名稱', '🏷', 1], ['rb:namemgr', '名稱管理員', '📇', 1]]],
      ['公式稽核', [['rb:trace', '追蹤前導參照', '↗', 1], ['rb:showf', '顯示公式', '𝑓', 1], ['rb:errcheck', '錯誤檢查', '⚠', 1]]],
    ],
    data: [
      ['排序與篩選', [['rb:sortAsc', '從 A 到 Z 排序', 'A↓Z', 1], ['rb:sortDesc', '從 Z 到 A 排序', 'Z↓A', 1], ['rb:sort', '排序', '⇅', 1], ['rb:filter', '篩選', '▽', 1], ['rb:clearFilter', '清除篩選', '⊘']]],
      ['資料工具', [['rb:dv', '資料驗證', '☑', 1], ['rb:dedupe', '移除重複項', '⧉', 1]]],
      ['預測', [['rb:whatif', '模擬分析', '❓', 1, 'whatif']]],
      ['大綱', [['rb:subtotal', '小計', '∑', 1]]],
    ],
    review: [
      ['附註', [['rb:note', '新增附註', '🗒', 1]]],
      ['保護', [['rb:protect', '保護工作表', '🔒', 1]]],
    ],
    view: [
      ['顯示', [['rb:gridlines', '格線', '#', 1]]],
      ['縮放', [['rb:zoom', '縮放', '🔍', 1], ['rb:zoom100', '100%', '1:1', 1]]],
      ['視窗', [['rb:freeze', '凍結窗格', '❄', 1, 'freeze']]],
      ['巨集', [['rb:macro', '巨集', '⏺', 1, 'macro']]],
    ],
    chart: [
      ['圖表版面配置', [['rb:chartel', '新增圖表項目', '➕', 1, 'chartel']]],
      ['圖表樣式', [['rb:cstyle:1', '樣式 1', '🎨'], ['rb:cstyle:2', '樣式 2', '🎨'], ['rb:cstyle:3', '樣式 3', '🎨']]],
      ['資料', [['rb:switchrc', '切換列/欄', '⇄', 1]]],
      ['類型', [['rb:charttype', '變更圖表類型', '📊', 1, 'charttype']]],
      ['位置', [['rb:chartmove', '移動圖表', '↦', 1]]],
    ],
  };
  Excel.RIBBON = RIBBON;
  const TABS = [['file', '檔案'], ['home', '常用'], ['insert', '插入'], ['layout', '頁面配置'], ['formulas', '公式'], ['data', '資料'], ['review', '校閱'], ['view', '檢視']];
  Excel.TABS = TABS;

  const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];
  const MENUS = {
    paste: [['all', '貼上'], ['values', '值'], ['formulas', '公式'], ['formats', '格式設定'], ['transpose', '轉置'], ['colw', '保留來源欄寬']],
    border: [['bottom', '下框線'], ['top', '上框線'], ['all', '所有框線'], ['outer', '外框線'], ['thick', '粗外框線'], ['double', '雙底框線'], ['none', '無框線']],
    merge: [['center', '跨欄置中'], ['across', '跨欄合併'], ['merge', '合併儲存格'], ['unmerge', '取消合併儲存格']],
    cf: [['gt', '大於…'], ['lt', '小於…'], ['between', '介於…'], ['eq', '等於…'], ['text', '包含下列的文字…'], ['dup', '重複的值…'], ['top', '前 10 個項目…'], ['bottom', '最後 10 個項目…'], ['aboveAvg', '高於平均'], ['belowAvg', '低於平均'], ['databar', '資料橫條'], ['scale', '色階'], ['icons', '圖示集'], ['clear', '清除選取儲存格的規則'], ['clearAll', '清除整張工作表的規則']],
    table: [['blue', '藍色，表格樣式中等深淺 2'], ['orange', '橙色，表格樣式中等深淺 3'], ['green', '綠色，表格樣式中等深淺 7'], ['gray', '灰色，表格樣式淺色 1']],
    insert: [['cells', '插入儲存格…'], ['row', '插入工作表列'], ['col', '插入工作表欄'], ['sheet', '插入工作表']],
    delete: [['cells', '刪除儲存格…'], ['row', '刪除工作表列'], ['col', '刪除工作表欄'], ['sheet', '刪除工作表']],
    format: [['height', '列高…'], ['autoheight', '自動調整列高'], ['width', '欄寬…'], ['autofit', '自動調整欄寬'], ['hideRow', '隱藏列'], ['hideCol', '隱藏欄'], ['unhideRow', '取消隱藏列'], ['unhideCol', '取消隱藏欄'], ['rename', '重新命名工作表'], ['tabcolor', '索引標籤色彩'], ['cells', '儲存格格式…']],
    autosum: [['sum', '加總'], ['avg', '平均值'], ['count', '計數'], ['max', '最大值'], ['min', '最小值']],
    clear: [['all', '全部清除'], ['formats', '清除格式'], ['contents', '清除內容'], ['notes', '清除附註']],
    sf: [['asc', '從 A 到 Z 排序'], ['desc', '從 Z 到 A 排序'], ['custom', '自訂排序…'], ['filter', '篩選'], ['clear', '清除']],
    find: [['find', '尋找…'], ['replace', '取代…'], ['goto', '到…']],
    margins: [['normal', '標準'], ['wide', '寬'], ['narrow', '窄']],
    orient: [['portrait', '直向'], ['landscape', '橫向']],
    fit: [['none', '不縮放'], ['page', '將工作表放入單一頁面'], ['cols', '將所有欄放入單一頁面'], ['rows', '將所有列放入單一頁面']],
    whatif: [['goal', '目標搜尋…']],
    freeze: [['panes', '凍結窗格'], ['top', '凍結頂端列'], ['first', '凍結首欄'], ['off', '取消凍結窗格']],
    macro: [['record', '錄製巨集…'], ['stop', '停止錄製'], ['run', '檢視巨集…']],
    chartel: [['title', '圖表標題'], ['legend', '圖例'], ['labels', '資料標籤'], ['axis', '座標軸標題'], ['grid', '格線'], ['trend', '趨勢線']],
    charttype: [['column', '直條圖'], ['bar', '橫條圖'], ['line', '折線圖'], ['pie', '圓形圖'], ['doughnut', '環圈圖'], ['area', '區域圖'], ['scatter', '散佈圖']],
    size: SIZES.map((n) => [String(n), String(n)]),
    nf: NF,
    fill: COLORS.map((c) => [c[0], c[1]]),
    fcolor: COLORS.filter((c) => c[0] !== 'none').map((c) => [c[0], c[1]]),
    tabcolor: COLORS.map((c) => [c[0], c[1]]),
  };
  Excel.MENUS = MENUS;
  const CHART_NAME = { column: '直條圖', bar: '橫條圖', line: '折線圖', pie: '圓形圖', doughnut: '環圈圖', area: '區域圖', scatter: '散佈圖' };
  Excel.CHART_NAME = CHART_NAME;

  // ================================================================ 對話框
  const SELECTS = {
    nf: NF, align: [['', '通用'], ['left', '靠左'], ['center', '置中'], ['right', '靠右']],
    color: COLORS.map((c) => [c[0], c[1]]), border: [['', '（不變）'], ['none', '無'], ['outer', '外框'], ['all', '內線＋外框']],
    cffmt: [['red', '淺紅色填滿與深紅色文字'], ['yellow', '黃色填滿與深黃色文字'], ['green', '綠色填滿與深綠色文字'], ['redText', '紅色文字'], ['redFill', '紅色填滿'], ['bold', '粗體']],
    dvtype: [['any', '任何值'], ['whole', '整數'], ['decimal', '實數'], ['list', '清單'], ['date', '日期'], ['textLength', '文字長度'], ['unique', '不可重複（自訂）']],
    dvop: [['between', '介於'], ['notBetween', '不介於'], ['eq', '等於'], ['ne', '不等於'], ['gt', '大於'], ['lt', '小於'], ['ge', '大於或等於'], ['le', '小於或等於']],
    order: [['asc', '最小到最大／A 到 Z'], ['desc', '最大到最小／Z 到 A']],
    fltop: [['gt', '大於'], ['ge', '大於或等於'], ['lt', '小於'], ['le', '小於或等於'], ['eq', '等於'], ['ne', '不等於'], ['contains', '包含'], ['begins', '開頭是']],
    andor: [['and', '且'], ['or', '或']],
    subfn: [['sum', '加總'], ['count', '項目個數'], ['avg', '平均值'], ['max', '最大值'], ['min', '最小值']],
    orient: MENUS.orient, margins: MENUS.margins, fit: MENUS.fit,
    pvwhere: [['new', '新工作表'], ['here', '目前工作表']],
    ins: [['down', '現有儲存格下移'], ['right', '現有儲存格右移'], ['row', '整列'], ['col', '整欄']],
    del: [['up', '下方儲存格上移'], ['left', '右方儲存格左移'], ['row', '整列'], ['col', '整欄']],
    zoom: [['50', '50%'], ['75', '75%'], ['100', '100%'], ['125', '125%'], ['150', '150%'], ['200', '200%']],
    ftype: [['xlsx', 'Excel 活頁簿 (*.xlsx)'], ['xlsm', 'Excel 啟用巨集的活頁簿 (*.xlsm)'], ['pdf', 'PDF (*.pdf)'], ['csv', 'CSV (逗號分隔) (*.csv)']],
  };
  Excel.SELECTS = SELECTS;
  /** 對話框：[欄位, 名稱, 種類 text|num|sel:<清單>|check|range|cols, 預設] */
  const DIALOGS = {
    fmt: ['儲存格格式', [['nf', '類別', 'sel:nf'], ['dec', '小數位數', 'num'], ['align', '水平對齊', 'sel:align'], ['wrap', '自動換列', 'check'], ['merge', '合併儲存格', 'check'], ['b', '粗體', 'check'], ['i', '斜體', 'check'], ['size', '大小', 'num'], ['color', '字型色彩', 'sel:color'], ['fill', '填滿色彩', 'sel:color'], ['border', '外框', 'sel:border'], ['lock', '鎖定（保護工作表後才有效）', 'check']]],
    width: ['欄寬', [['v', '欄寬（字元數）', 'num']]],
    height: ['列高', [['v', '列高（點）', 'num']]],
    cf: ['設定格式化的條件', [['v1', '格式化值', 'text'], ['v2', '到', 'text'], ['fmt', '顯示為', 'sel:cffmt']]],
    dv: ['資料驗證', [['type', '儲存格內允許', 'sel:dvtype'], ['op', '資料', 'sel:dvop'], ['v1', '最小值／值', 'text'], ['v2', '最大值', 'text'], ['list', '來源（用逗號分開）', 'text'], ['msg', '錯誤訊息', 'text']]],
    sort: ['排序', [['col1', '排序方式', 'cols'], ['ord1', '順序', 'sel:order'], ['col2', '次要排序方式', 'cols'], ['ord2', '順序', 'sel:order'], ['header', '我的資料有標題', 'check']]],
    fltnum: ['自訂自動篩選', [['op', '條件', 'sel:fltop'], ['v1', '值', 'text'], ['andor', '', 'sel:andor'], ['op2', '第二個條件', 'sel:fltop'], ['v2', '值', 'text']]],
    top10: ['前 10 項自動篩選', [['v1', '顯示前幾項', 'num']]],
    goal: ['目標搜尋', [['set', '目標儲存格', 'range'], ['to', '目標值', 'text'], ['by', '變數儲存格', 'range']]],
    sub: ['小計', [['by', '分組小計欄位', 'cols'], ['fn', '使用函數', 'sel:subfn'], ['col', '新增小計位置', 'cols']]],
    pivot: ['建立樞紐分析表', [['range', '表格／範圍', 'range'], ['where', '放置樞紐分析表的位置', 'sel:pvwhere']]],
    name: ['新名稱', [['name', '名稱', 'text'], ['ref', '參照到', 'range']]],
    namemgr: ['名稱管理員', []],
    note: ['新增附註', [['text', '附註內容', 'text']]],
    protect: ['保護工作表', [['pw', '要取消保護工作表的密碼（可空白）', 'text']]],
    unprotect: ['取消保護工作表', [['pw', '密碼', 'text']]],
    find: ['尋找', [['what', '尋找目標', 'text']]],
    replace: ['取代', [['what', '尋找目標', 'text'], ['with', '取代成', 'text']]],
    goto: ['到', [['ref', '參照位址', 'text']]],
    hf: ['頁首及頁尾', [['header', '頁首', 'text'], ['footer', '頁尾', 'text']]],
    pagesetup: ['版面設定', [['orient', '方向', 'sel:orient'], ['margins', '邊界', 'sel:margins'], ['fit', '縮放比例', 'sel:fit'], ['header', '頁首', 'text'], ['footer', '頁尾', 'text']]],
    macro: ['錄製巨集', [['name', '巨集名稱', 'text']]],
    macrorun: ['巨集', [['name', '巨集名稱', 'macros']]],
    ctitle: ['圖表標題', [['text', '標題文字', 'text']]],
    table: ['建立表格', [['range', '表格的資料來源', 'range'], ['header', '我的表格有標題', 'check']]],
    ins: ['插入', [['mode', '', 'sel:ins']]],
    del: ['刪除', [['mode', '', 'sel:del']]],
    zoom: ['縮放', [['v', '放大比例', 'sel:zoom']]],
    fx: ['插入函數', [['fn', '選取函數', 'fns']]],
    chartmove: ['移動圖表', [['name', '新工作表名稱', 'text']]],
    tabcolor: ['索引標籤色彩', [['color', '色彩', 'sel:color']]],
    rename: ['重新命名工作表', [['name', '新名稱', 'text']]],
    dedupe: ['移除重複項', [['col', '依據欄位', 'cols']]],
  };
  Excel.DIALOGS = DIALOGS;

  /** 函數說明（插入函數、輸入公式時的提示） */
  const FN_HELP = {
    SUM: ['SUM(數值1, [數值2], …)', '加總：把範圍裡的數字全部加起來'], AVERAGE: ['AVERAGE(數值1, [數值2], …)', '平均值（空白與文字不算）'],
    AVERAGEA: ['AVERAGEA(值1, …)', '平均值（文字當 0、空白不算）'], MAX: ['MAX(數值1, …)', '最大值'], MIN: ['MIN(數值1, …)', '最小值'],
    COUNT: ['COUNT(值1, …)', '計算有「數字」的儲存格個數'], COUNTA: ['COUNTA(值1, …)', '計算「不是空白」的儲存格個數'], COUNTBLANK: ['COUNTBLANK(範圍)', '計算空白儲存格個數'],
    COUNTIF: ['COUNTIF(範圍, 條件)', '計算符合條件的個數，例如 ">=60"'], COUNTIFS: ['COUNTIFS(範圍1, 條件1, 範圍2, 條件2, …)', '符合多個條件的個數'],
    SUMIF: ['SUMIF(範圍, 條件, [加總範圍])', '加總符合條件的數字'], SUMIFS: ['SUMIFS(加總範圍, 範圍1, 條件1, …)', '加總符合多個條件的數字'],
    AVERAGEIF: ['AVERAGEIF(範圍, 條件, [平均範圍])', '符合條件的平均值'], ROUND: ['ROUND(數值, 位數)', '四捨五入到指定位數'],
    ROUNDUP: ['ROUNDUP(數值, 位數)', '無條件進位'], ROUNDDOWN: ['ROUNDDOWN(數值, 位數)', '無條件捨去'], INT: ['INT(數值)', '取整數（往小的方向）'],
    PRODUCT: ['PRODUCT(數值1, …)', '相乘'], IF: ['IF(條件, 成立時, 不成立時)', '依條件傳回不同結果'], AND: ['AND(條件1, 條件2, …)', '全部成立才是 TRUE'],
    OR: ['OR(條件1, 條件2, …)', '有一個成立就是 TRUE'], NOT: ['NOT(條件)', '相反'], IFERROR: ['IFERROR(值, 錯誤時)', '發生錯誤時改顯示指定的值'],
    VLOOKUP: ['VLOOKUP(查詢值, 範圍, 欄號, [FALSE 完全符合])', '在範圍第一欄找查詢值，傳回同一列第幾欄的資料'], HLOOKUP: ['HLOOKUP(查詢值, 範圍, 列號, [FALSE])', '橫向查詢'],
    XLOOKUP: ['XLOOKUP(查詢值, 查詢範圍, 傳回範圍)', '新式查詢'], INDEX: ['INDEX(範圍, 列, [欄])', '取出範圍裡第幾列第幾欄的值'], MATCH: ['MATCH(查詢值, 範圍, [0])', '找出位置是第幾個'],
    RANK: ['RANK(數值, 範圍, [0 遞減/1 遞增])', '排名'], 'RANK.EQ': ['RANK.EQ(數值, 範圍, [順序])', '排名'],
    TODAY: ['TODAY()', '今天的日期'], NOW: ['NOW()', '現在的日期與時間'], DATE: ['DATE(年, 月, 日)', '組成日期'], YEAR: ['YEAR(日期)', '年'], MONTH: ['MONTH(日期)', '月'], DAY: ['DAY(日期)', '日'],
    WEEKDAY: ['WEEKDAY(日期, [類型])', '星期幾（1＝星期日）'], DATEDIF: ['DATEDIF(開始日, 結束日, "Y"|"M"|"D")', '兩個日期相差幾年／月／天'], EOMONTH: ['EOMONTH(日期, 月數)', '幾個月後的月底'],
    LEFT: ['LEFT(文字, 字數)', '取左邊幾個字'], RIGHT: ['RIGHT(文字, 字數)', '取右邊幾個字'], MID: ['MID(文字, 起始位置, 字數)', '從中間取幾個字'], LEN: ['LEN(文字)', '文字長度'],
    UPPER: ['UPPER(文字)', '轉大寫'], LOWER: ['LOWER(文字)', '轉小寫'], PROPER: ['PROPER(文字)', '英文字首大寫'], TRIM: ['TRIM(文字)', '去掉多餘空白'],
    CONCAT: ['CONCAT(文字1, 文字2, …)', '串接文字'], TEXT: ['TEXT(數值, "格式")', '把數字變成指定格式的文字'], ASC: ['ASC(文字)', '全形轉半形'],
    PMT: ['PMT(利率, 期數, 現值)', '每期應付金額（貸款月付額）'], SUBTOTAL: ['SUBTOTAL(函數代碼, 範圍)', '小計（9＝加總）'], MEDIAN: ['MEDIAN(數值1, …)', '中位數'],
    SUMPRODUCT: ['SUMPRODUCT(範圍1, 範圍2)', '對應相乘再加總（加權）'], LARGE: ['LARGE(範圍, k)', '第 k 大'], SMALL: ['SMALL(範圍, k)', '第 k 小'], MOD: ['MOD(數值, 除數)', '餘數'], ABS: ['ABS(數值)', '絕對值'],
  };
  Excel.FN_HELP = FN_HELP;

  // ================================================================ 預設狀態、情境
  function freshState() {
    return {
      scene: 'excel', device: 'pc',
      wb: M.newBook(),
      file: { name: '活頁簿1', ext: 'xlsx', saved: false, dirty: false, folder: '文件' },
      files: {}, printed: 0, lastPrint: null,
      ui: freshUI(),
    };
  }
  function freshUI() { return { tab: 'home', sel: { r1: 1, c1: 1, r2: 1, c2: 1 }, act: { r: 1, c: 1 }, top: 1, left: 1, edit: null, ctx: null, menu: null, dlg: null, bs: null, chart: null, pane: null, start: false, painter: null, rec: null, showF: false, trace: null, flt: null, undo: [], redo: [], clip: null }; }
  Excel.freshState = freshState;

  /** 依情境建立活頁簿：
   *  { scene: 'off'|'desk'|'xlstart'|'excel', device, file: '名稱', sheets: [{ name, data: [[…]], at: 'A1', cells: {A1:…}, cw: {A: 14}, fmt: {'A1:D1': {b:true}},
   *    merges, cf, dv, notes, freeze, filter: 'A1:D20', tables, charts, protect, tab }], active, names, sel, tab, pivots, files: {檔名: 情境}, dirty, saved } */
  function buildBook(sc) {
    const wb = M.newBook();
    const sheets = sc.sheets && sc.sheets.length ? sc.sheets : [{ name: '工作表1' }];
    wb.sheets = sheets.map((d, i) => {
      const s = M.newSheet(d.name || '工作表' + (i + 1));
      if (d.tab) s.tab = Excel.colorHex(d.tab);
      if (d.data) {
        const at = parseAddr(d.at || 'A1');
        d.data.forEach((row, r) => (row || []).forEach((v, c) => { if (v !== null && v !== undefined && v !== '') M.setInput(wb, s, addr(at.r + r, at.c + c), String(v)); }));
      }
      for (const a of Object.keys(d.cells || {})) M.setInput(wb, s, a, String(d.cells[a]));
      for (const k of Object.keys(d.cw || {})) s.cw[k] = d.cw[k];
      for (const rg of Object.keys(d.fmt || {})) { const f = Object.assign({}, d.fmt[rg]); if (f.fill) f.fill = Excel.colorHex(f.fill); if (f.color) f.color = Excel.colorHex(f.color); if (f.border) { applyBorder(s, parseRange(rg), f.border); delete f.border; } M.setStyle(s, rg, f); }
      s.merges = (d.merges || []).slice();
      s.cf = M.clone(d.cf || []);
      s.dv = M.clone(d.dv || []);
      s.notes = Object.assign({}, d.notes || {});
      s.freeze = d.freeze || null;
      if (d.filter) s.af = { range: d.filter, crit: {} };
      s.tables = M.clone(d.tables || []);
      s.charts = (d.charts || []).map((c, k) => Object.assign({ id: 'c' + (i + 1) + (k + 1), type: 'column', x: 420, y: 30, w: 420, h: 260, title: '', legend: true, labels: false, axis: false, grid: true, trend: false, style: 1 }, c));
      if (d.protect) s.protect = { pw: d.protect === true ? '' : String(d.protect) };
      if (d.hc) for (const k of d.hc) s.hc[k] = true;
      if (d.hr) for (const k of d.hr) s.hr[k] = true;
      if (d.print) Object.assign(s.print, d.print);
      return s;
    });
    wb.active = Math.max(0, Math.min(wb.sheets.length - 1, sc.active || 0));
    wb.names = Object.assign({}, sc.names || {});
    wb.macros = M.clone(sc.macros || {});
    wb.pivots = M.clone(sc.pivots || []);
    M.recalc(wb);
    for (const pv of wb.pivots) M.pivotRender(wb, pv);
    M.recalc(wb);
    return wb;
  }
  Excel.buildBook = buildBook;

  function applyBorder(s, g, kind) {
    M.eachCell(g, (r, c) => {
      const a = addr(r, c);
      const cell = s.cells[a] || (s.cells[a] = { v: null });
      const st = cell.s = Object.assign({}, cell.s || {});
      const bd = Object.assign({}, st.bd || {});
      const edge = { t: r === g.r1, b: r === g.r2, l: c === g.c1, r: c === g.c2 };
      if (kind === 'none') { delete st.bd; return; }
      if (kind === 'all') { bd.t = bd.b = bd.l = bd.r = 1; }
      else if (kind === 'outer' || kind === 'thick') { const w = kind === 'thick' ? 2 : 1; for (const k of ['t', 'b', 'l', 'r']) if (edge[k]) bd[k] = w; }
      else if (kind === 'bottom') { if (edge.b) bd.b = 1; }
      else if (kind === 'top') { if (edge.t) bd.t = 1; }
      else if (kind === 'double') { if (edge.b) bd.b = 3; }
      st.bd = bd;
    });
  }
  Excel.applyBorder = applyBorder;

  function setupScenario(sim, sc) {
    sc = sc || {};
    const st = sim.st;
    st.device = sc.device || 'pc';
    st.scene = sc.scene || 'excel';
    st.wb = buildBook(sc);
    st.file = { name: sc.file || '活頁簿1', ext: sc.ext || 'xlsx', saved: !!(sc.file && sc.saved !== false), dirty: !!sc.dirty, folder: '文件' };
    st.files = {};
    for (const n of Object.keys(sc.files || {})) st.files[n] = buildBook(sc.files[n]);
    if (sc.file && st.scene !== 'excel') st.files[sc.file + '.xlsx'] = M.clone(st.wb);
    st.recent = Object.keys(st.files);
    st.printed = 0; st.lastPrint = null;
    st.ui = freshUI();
    if (sc.tab) st.ui.tab = sc.tab;
    if (sc.sel) { const g = parseRange(sc.sel); st.ui.sel = g; st.ui.act = { r: g.r1, c: g.c1 }; }
    if (st.scene !== 'excel') st.open = false; else st.open = true;
  }

  // ================================================================ 建立模擬器
  Excel.create = function (host, opt) {
    opt = opt || {};
    const sim = {
      host, opt, st: opt.state ? opt.state : freshState(), listeners: [], scale: 1, playing: false, fast: false,
      on(fn) { this.listeners.push(fn); return () => { this.listeners = this.listeners.filter((f) => f !== fn); }; },
      emit(ev) {
        if (ev.t && !ev.l) ev.l = Excel.label(this, ev.t);
        for (const f of this.listeners.slice()) { try { f(ev); } catch (e) { console.error(e); } }
      },
      setup(sc) { setupScenario(this, M.clone(sc || {})); Excel.render(this); },
      reset(sc) { this.setup(sc); },
      render() { Excel.render(this); },
      serialize() { const s = Object.assign({}, this.st, { ui: Object.assign({}, this.st.ui, { undo: [], redo: [], edit: null, ctx: null, menu: null, flt: null }) }); return JSON.stringify(s); },
      destroy() { this.dead = true; if (this.ro) this.ro.disconnect(); clearTimeout(this.sayT); this.wrap.remove(); },
      check(c) { return Excel.check(this, c); },
      label(t) { return Excel.label(this, t); },
      mark(t) { return Excel.mark(this, t); },
      say(text, ms) { Excel.say(this, text, ms); },
      win() { return null; },
    };
    if (sim.st.wb) M.recalc(sim.st.wb);
    const wrap = sim.wrap = document.createElement('div');
    wrap.className = 'xl-wrap';
    const box = sim.box = document.createElement('div');
    box.className = 'xl-box';
    box.tabIndex = 0;
    box.style.width = W + 'px'; box.style.height = H + 'px';
    box.innerHTML = '<div class="xl-screen"></div><div class="xl-cursor"></div><div class="xl-say"></div><div class="xl-mark"></div>';
    sim.screen = box.querySelector('.xl-screen');
    sim.cursor = box.querySelector('.xl-cursor');
    sim.sayEl = box.querySelector('.xl-say');
    sim.markEl = box.querySelector('.xl-mark');
    wrap.append(box);
    host.append(wrap);
    const fit = () => {
      const w = host.clientWidth || W;
      let s = w / W;
      if (opt.maxHeight) s = Math.min(s, opt.maxHeight / H);
      s = Math.max(0.2, Math.min(1.25, s));
      sim.scale = s;
      box.style.transform = 'scale(' + s + ')';
      wrap.style.width = Math.round(W * s) + 'px';
      wrap.style.height = Math.round(H * s) + 'px';
    };
    fit();
    if (global.ResizeObserver) { sim.ro = new ResizeObserver(fit); sim.ro.observe(host); }
    if (Excel.bind) Excel.bind(sim);
    Excel.render(sim);
    return sim;
  };

  // ================================================================ 畫面
  Excel.render = function (sim) {
    if (sim.dead) return;
    const st = sim.st;
    let html;
    switch (st.scene) {
      case 'off': html = renderOff(sim); break;
      case 'boot': html = '<div class="xl-boot"><div class="xl-winlogo"><i></i><i></i><i></i><i></i></div><div class="xl-spin"></div></div>'; break;
      case 'shut': html = '<div class="xl-boot"><div class="xl-spin"></div><p>正在關機</p></div>'; break;
      case 'lock': html = renderLock(); break;
      case 'desk': html = renderDesk(sim); break;
      case 'xlstart': html = renderDesk(sim, renderXLStart(sim)); break;
      default: html = renderDesk(sim, renderExcel(sim), true); break;
    }
    sim.screen.innerHTML = html;
    sim.screen.className = 'xl-screen scene-' + st.scene;
    if (st.ui.edit && Excel.afterRender) Excel.afterRender(sim);
    if (sim.markT && sim.markTarget) placeMark(sim, sim.markTarget);
  };

  function renderOff(sim) {
    const lap = sim.st.device === 'laptop';
    return '<div class="xl-room">' +
      '<div class="xl-monitor' + (lap ? ' lap' : '') + '"><div class="xl-mscreen">' + (lap ? '' : '<span class="xl-hint">（螢幕是黑的：電腦關機中）</span>') + '</div>' +
      (lap ? '' : '<button class="xl-mpower"' + attr('hw:mon', '螢幕的電源按鈕') + '>⏻</button>') + '</div>' +
      (lap ? '<div class="xl-lapbase"><button class="xl-lpower"' + attr('hw:power', '筆電的電源鍵') + '>⏻</button><div class="xl-kbd"></div></div>'
        : '<div class="xl-tower"' + attr('hw:tower', '主機') + '><div class="xl-slot"></div><button class="xl-tpower"' + attr('hw:power', '主機的電源鍵') + '>⏻</button><div class="xl-led"></div></div>') +
      '<div class="xl-desk"></div></div>';
  }
  function renderLock() {
    const d = new Date();
    return '<div class="xl-lock"' + attr('lock', '鎖定畫面') + '><div class="xl-time">' + d.getHours() + ':' + String(d.getMinutes()).padStart(2, '0') + '</div><div class="xl-date">' + (d.getMonth() + 1) + '月' + d.getDate() + '日 星期' + '日一二三四五六'[d.getDay()] + '</div><div class="xl-unlock">按一下滑鼠或按任意鍵登入</div></div>';
  }
  function renderDesk(sim, win, full) {
    const st = sim.st;
    const d = new Date();
    const open = st.scene === 'excel' || st.scene === 'xlstart';
    let h = '<div class="xl-desktop">' + (full ? '' :
      '<div class="xl-icons"><button class="xl-dicon"' + attr('desk:excel', '桌面上的 Excel 圖示') + '><span class="xl-xicon">X</span><span>Excel</span></button>' +
      '<button class="xl-dicon"' + attr('desk:bin', '資源回收筒') + '><span class="xl-ico">🗑️</span><span>資源回收筒</span></button></div>') +
      (win ? '<div class="xl-window' + (full ? ' full' : '') + '">' + win + '</div>' : '') +
      '<div class="xl-taskbar"><button class="xl-start"' + attr('tb:start', '開始按鈕') + '><span class="xl-winlogo sm"><i></i><i></i><i></i><i></i></span></button>' +
      '<button class="xl-tbapp' + (open ? ' on' : '') + '"' + attr('tb:excel', '工作列上的 Excel') + '><span class="xl-xicon sm">X</span></button>' +
      '<span class="xl-tbgrow"></span><span class="xl-clock">' + d.getHours() + ':' + String(d.getMinutes()).padStart(2, '0') + '<br>' + d.getFullYear() + '/' + (d.getMonth() + 1) + '/' + d.getDate() + '</span></div>';
    if (st.ui.start) h += renderStart(sim);
    if (st.ui.dlg && (st.scene === 'desk')) h += renderDlg(sim);
    return h + '</div>';
  }
  function renderStart(sim) {
    const st = sim.st;
    return '<div class="xl-startmenu"><div class="xl-sm-title">已釘選</div><div class="xl-sm-grid">' +
      '<button' + attr('start:excel', '開始功能表裡的 Excel') + '><span class="xl-xicon">X</span>Excel</button>' +
      '<button' + attr('start:word', 'Word') + '><span class="xl-wicon">W</span>Word</button>' +
      '<button' + attr('start:calc', '小算盤') + '><span class="xl-ico">🧮</span>小算盤</button>' +
      '<button' + attr('start:settings', '設定') + '><span class="xl-ico">⚙️</span>設定</button></div>' +
      '<div class="xl-sm-foot"><span>👤 使用者</span><button class="xl-sm-power"' + attr('start:power', '電源按鈕') + '>⏻</button></div>' +
      (st.ui.power ? '<div class="xl-powermenu"><button' + attr('power:sleep', '睡眠') + '>☾ 睡眠</button><button' + attr('power:shutdown', '關機') + '>⏻ 關機</button><button' + attr('power:restart', '重新啟動') + '>↻ 重新啟動</button></div>' : '') +
      '</div>';
  }
  const TEMPLATES = {
    '個人月預算': { sheets: [{ name: '月預算', data: [['個人月預算'], [], ['項目', '預算', '實際', '差額'], ['房租', 12000, 12000, '=B4-C4'], ['伙食', 8000, 8650, '=B5-C5'], ['交通', 2000, 1720, '=B6-C6'], ['娛樂', 3000, 2400, '=B7-C7'], ['合計', '=SUM(B4:B7)', '=SUM(C4:C7)', '=SUM(D4:D7)']], fmt: { A1: { b: true, size: 16, color: 'blue' }, 'A3:D3': { b: true, fill: 'lightblue', border: 'all' }, 'B4:D8': { nf: 'comma' }, 'A8:D8': { b: true } } }] },
    '家庭收支表': { sheets: [{ name: '收支', data: [['日期', '項目', '收入', '支出'], ['2026/1/5', '薪資', 52000, ''], ['2026/1/6', '超市', '', 1850], ['2026/1/9', '水電費', '', 2300], ['2026/1/15', '加油', '', 1200]], fmt: { 'A1:D1': { b: true, fill: 'orange' } } }] },
    '銷售報表': { sheets: [{ name: '銷售', data: [['月份', '北區', '中區', '南區'], ['一月', 320, 210, 280], ['二月', 290, 260, 300], ['三月', 410, 230, 350]], fmt: { 'A1:D1': { b: true, fill: 'lightgreen' } } }] },
  };
  Excel.TEMPLATES = TEMPLATES;
  function renderXLStart(sim) {
    const st = sim.st;
    const rec = (st.recent || []).map((n) => '<button class="xl-rec"' + attr('xl:recent:' + n, '最近的檔案「' + n + '」') + '><span class="xl-xicon sm">X</span>' + esc(n) + '<small>文件</small></button>').join('');
    return '<div class="xl-titlebar"><span class="xl-xicon sm">X</span><b>Excel</b><span class="grow"></span><button class="xl-wb"' + attr('win:min', '最小化') + '>─</button><button class="xl-wb">☐</button><button class="xl-wb close"' + attr('xl:close', '關閉 Excel') + '>✕</button></div>' +
      '<div class="xl-home"><div class="xl-home-side"><b>Excel</b><button class="on">🏠 常用</button><button' + attr('xl:new', '新增') + '>📄 新增</button><button' + attr('xl:open', '開啟') + '>📂 開啟</button></div>' +
      '<div class="xl-home-main"><h2>早安</h2><div class="xl-tpls"><button class="xl-tpl"' + attr('xl:blank', '空白活頁簿') + '><div class="xl-tplimg blank"></div>空白活頁簿</button>' +
      Object.keys(TEMPLATES).map((n) => '<button class="xl-tpl"' + attr('xl:tpl:' + n, '範本「' + n + '」') + '><div class="xl-tplimg"><span>' + esc(n) + '</span></div>' + esc(n) + '</button>').join('') +
      '</div><h3>最近</h3><div class="xl-recs">' + (rec || '<p class="xl-muted">還沒有最近開啟的檔案</p>') + '</div></div></div>';
  }

  // ---------------------------------------------------------------- Excel 視窗
  function renderExcel(sim) {
    const st = sim.st, ui = st.ui, s = M.cur(st.wb);
    let h = '<div class="xl-titlebar"><span class="xl-xicon sm">X</span>' +
      '<button class="xl-qa"' + attr('qa:save', '儲存（快速存取工具列）') + '>💾</button><button class="xl-qa"' + attr('qa:undo', '復原') + '>↶</button><button class="xl-qa"' + attr('qa:redo', '取消復原') + '>↷</button>' +
      '<span class="grow"></span><span class="xl-title">' + esc(st.file.name + (st.file.saved ? '.' + st.file.ext : '')) + ' - Excel' + (ui.rec ? '　⏺ 錄製巨集中' : '') + '</span><span class="grow"></span>' +
      '<button class="xl-wb"' + attr('win:min', '最小化') + '>─</button><button class="xl-wb">☐</button><button class="xl-wb close"' + attr('xl:close', '關閉 Excel') + '>✕</button></div>';
    if (ui.bs) return h + renderBackstage(sim) + (ui.dlg ? renderDlg(sim) : '');   // 後台（檔案）畫面上也要顯示訊息框（例如「巨集會遺失」）
    h += '<div class="xl-tabs">' + TABS.map(([k, n]) => '<button class="' + (k === 'file' ? 'file' : '') + (ui.tab === k ? ' on' : '') + '"' + attr('tab:' + k, '「' + n + '」索引標籤') + '>' + n + '</button>').join('') +
      (ui.chart ? '<button class="ctx' + (ui.tab === 'chart' ? ' on' : '') + '"' + attr('tab:chart', '「圖表設計」索引標籤') + '>圖表設計</button>' : '') + '</div>';
    h += '<div class="xl-ribbon">' + renderRibbon(sim) + '</div>';
    const a = addr(ui.act.r, ui.act.c);
    const selName = ui.sel.r1 === ui.sel.r2 && ui.sel.c1 === ui.sel.c2 ? a : (ui.drag ? (ui.sel.r2 - ui.sel.r1 + 1) + 'R x ' + (ui.sel.c2 - ui.sel.c1 + 1) + 'C' : a);
    const fbarText = ui.edit ? ui.edit.text : M.inputText(s, a);
    h += '<div class="xl-fbar"><input class="xl-namebox"' + attr('namebox', '名稱方塊') + ' value="' + esc(selName) + '" spellcheck="false">' +
      '<span class="xl-fbtns">' + (ui.edit ? '<button' + attr('fbar:cancel', '取消（✕）') + '>✕</button><button' + attr('fbar:ok', '輸入（✓）') + '>✓</button>' : '<span>⋮</span>') + '<button class="xl-fx"' + attr('fx', '插入函數（fx）') + '><i>fx</i></button></span>' +
      '<input class="xl-fbarin"' + attr('fbar', '資料編輯列') + ' value="' + esc(fbarText) + '" spellcheck="false"' + (s.protect ? '' : '') + '></div>';
    h += '<div class="xl-main">' + renderGrid(sim) + (ui.pane ? renderPane(sim) : '') + '</div>';
    h += renderSheetTabs(sim) + renderStatus(sim);
    if (ui.menu) h += renderMenu(sim);
    if (ui.ctx) h += renderCtx(sim);
    if (ui.flt) h += renderFilterMenu(sim);
    if (ui.chartEl) h += renderChartEl(sim);
    if (ui.dvList) h += renderDvList(sim);
    if (ui.dlg) h += renderDlg(sim);
    return h;
  }

  /** 分割按鈕：按主按鈕直接執行，按 ▾ 才打開選單 */
  const SPLIT = { paste: 1, border: 1, fill: 1, fcolor: 1, merge: 1, autosum: 1 };
  Excel.SPLIT = SPLIT;
  function btn(t, label, icon, big, menu, on, dis) {
    const dd = menu ? (SPLIT[menu] ? '<span class="dd"' + attr(t + ':menu', '「' + label + '」旁邊的 ▾') + '>▾</span>' : '<span class="dd">▾</span>') : '';
    return '<button class="xl-rb' + (big ? ' big' : '') + (on ? ' on' : '') + (dis ? ' dis' : '') + '"' + attr(t, '「' + label + '」按鈕') + ' title="' + esc(label) + '">' +
      '<span class="i">' + icon + '</span>' + (big ? '<span class="n">' + esc(label) + '</span>' : '') + dd + '</button>';
  }
  function renderRibbon(sim) {
    const st = sim.st, ui = st.ui, s = M.cur(st.wb);
    const tab = ui.tab === 'file' ? 'home' : ui.tab;
    const groups = RIBBON[tab] || RIBBON.home;
    const cs = M.style(s, addr(ui.act.r, ui.act.c));
    const merged = s.merges.some((m) => m === rangeStr(ui.sel));
    return groups.map(([name, items]) => '<div class="xl-group"><div class="xl-gbody">' + items.map((it) => {
      if (it === '|') return '<i class="xl-sep"></i>';
      const [t, label, icon, big, menu] = it;
      if (t === 'rb:size') return '<button class="xl-combo"' + attr('rb:size', '字型大小') + '>' + (cs.size || 12) + ' ▾</button>';
      if (t === 'rb:nf') return '<button class="xl-combo wide"' + attr('rb:nf', '數值格式') + '>' + (NF_NAME[cs.nf || 'general'] || '通用格式') + ' ▾</button>';
      const on = (t === 'rb:bold' && cs.b) || (t === 'rb:italic' && cs.i) || (t === 'rb:underline' && cs.u) || (t === 'rb:wrap' && cs.wrap) ||
        (t === 'rb:alignL' && cs.align === 'left') || (t === 'rb:alignC' && cs.align === 'center') || (t === 'rb:alignR' && cs.align === 'right') ||
        (t === 'rb:merge' && merged) || (t === 'rb:filter' && !!s.af) || (t === 'rb:gridlines' && s.grid !== false) || (t === 'rb:showf' && ui.showF) ||
        (t === 'rb:painter' && !!ui.painter) || (t === 'rb:protect' && !!s.protect);
      const lab = t === 'rb:protect' && s.protect ? '取消保護工作表' : label;
      const ic = t === 'rb:fill' ? '<span class="xl-fillic" style="border-bottom-color:' + (ui.lastFill || '#FFFF00') + '">🪣</span>' : icon;
      return btn(t, lab, ic, big, menu, on);
    }).join('') + '</div><div class="xl-gname">' + name + '</div></div>').join('');
  }

  // ---------------------------------------------------------------- 表格
  Excel.colW = (s, c) => (s.hc[colName(c)] ? 0 : Math.round((s.cw[colName(c)] != null ? s.cw[colName(c)] : 10) * 8 * (s.zoom || 100) / 100));
  Excel.rowH = (s, r) => (M.rowHidden(s, r) ? 0 : Math.round((s.rh[r] != null ? s.rh[r] : 18) * 4 / 3 * (s.zoom || 100) / 100));
  const GRID = { x: 0, y: 182, w: W, h: 448, rh: 40, ch: 22 };
  Excel.GRID = GRID;
  /** 目前看得到的列、欄（含凍結窗格） */
  function layout(sim) {
    const st = sim.st, ui = st.ui, s = M.cur(st.wb);
    const z = (s.zoom || 100) / 100;
    const fz = s.freeze ? parseAddr(s.freeze) : { r: 1, c: 1 };
    const paneW = ui.pane ? 250 : 0;
    const width = W - GRID.rh - 16 - paneW, height = GRID.h - GRID.ch - 16;
    const cols = [], rows = [];
    let x = 0;
    const addCol = (c) => { const w = Excel.colW(s, c); cols.push({ c, x, w }); x += w; };
    for (let c = 1; c < fz.c; c++) addCol(c);
    const fzW = x;
    for (let c = Math.max(fz.c, ui.left); c <= MAXC && x < width; c++) addCol(c);
    let y = 0;
    const addRow = (r) => { const hh = Excel.rowH(s, r); rows.push({ r, y, h: hh }); y += hh; };
    for (let r = 1; r < fz.r; r++) addRow(r);
    const fzH = y;
    for (let r = Math.max(fz.r, ui.top); r <= MAXR && y < height; r++) addRow(r);
    return { s, z, cols, rows, width, height, fz, fzW, fzH, paneW };
  }
  Excel.layout = layout;
  function cellBox(L, r, c, r2, c2) {
    const cc = L.cols.find((x) => x.c === c), rr = L.rows.find((x) => x.r === r);
    if (!cc || !rr) return null;
    let w = 0, h = 0;
    for (const x of L.cols) if (x.c >= c && x.c <= (c2 || c)) w += x.w;
    for (const y of L.rows) if (y.r >= r && y.r <= (r2 || r)) h += y.h;
    return { x: cc.x, y: rr.y, w, h };
  }
  Excel.cellBox = cellBox;

  function cellCss(st, cf, z) {
    let css = '';
    const fill = (cf && cf.fill) || st.fill;
    if (fill) css += 'background:' + fill + ';';
    const color = (cf && cf.color) || st.color;
    if (color) css += 'color:' + color + ';';
    if (st.b || (cf && cf.b)) css += 'font-weight:700;';
    if (st.i) css += 'font-style:italic;';
    if (st.u) css += 'text-decoration:underline;';
    if (st.size) css += 'font-size:' + Math.round(st.size * 1.15 * z) + 'px;';
    else if (z !== 1) css += 'font-size:' + Math.round(13.5 * z) + 'px;';
    const bd = st.bd;
    if (bd) {
      const line = (w) => (w === 2 ? '2px solid #222' : w === 3 ? '3px double #222' : '1px solid #222');
      if (bd.t) css += 'border-top:' + line(bd.t) + ';';
      if (bd.b) css += 'border-bottom:' + line(bd.b) + ';';
      if (bd.l) css += 'border-left:' + line(bd.l) + ';';
      if (bd.r) css += 'border-right:' + line(bd.r) + ';';
    }
    return css;
  }
  function tableStyle(s, r, c) {
    for (const t of s.tables) {
      const g = parseRange(t.range);
      if (!g || r < g.r1 || r > g.r2 || c < g.c1 || c > g.c2) continue;
      const P = { blue: ['#4472C4', '#D9E1F2'], orange: ['#ED7D31', '#FCE4D6'], green: ['#70AD47', '#E2EFDA'], gray: ['#7F7F7F', '#EDEDED'] }[t.style || 'blue'];
      if (r === g.r1 && t.header !== false) return { fill: P[0], color: '#FFFFFF', b: true };
      return (r - g.r1) % 2 === 1 ? { fill: P[1] } : {};
    }
    return null;
  }

  function renderGrid(sim) {
    const st = sim.st, ui = st.ui;
    const L = layout(sim);
    const s = L.s;
    const z = L.z;
    let h = '<div class="xl-grid' + (s.grid === false ? ' nogrid' : '') + '" style="right:' + L.paneW + 'px">';
    // 欄名、列號
    h += '<div class="xl-corner"' + attr('all', '全選按鈕（左上角三角形）') + '>◢</div>';
    h += '<div class="xl-colhdr">';
    const inSelC = (c) => c >= ui.sel.c1 && c <= ui.sel.c2;
    const inSelR = (r) => r >= ui.sel.r1 && r <= ui.sel.r2;
    for (const x of L.cols) {
      if (!x.w) continue;
      const fbtn = s.af && (() => { const g = parseRange(s.af.range); return x.c >= g.c1 && x.c <= g.c2; })();
      h += '<div class="xl-ch' + (inSelC(x.c) ? ' on' : '') + '" style="left:' + x.x + 'px;width:' + x.w + 'px"' + attr('col:' + colName(x.c), '欄名「' + colName(x.c) + '」') + '>' + colName(x.c) +
        '<i class="xl-edge"' + attr('coledge:' + colName(x.c), colName(x.c) + ' 欄的右邊界線') + '></i></div>';
      if (fbtn) { /* 篩選按鈕畫在標題列儲存格 */ }
    }
    h += '</div><div class="xl-rowhdr">';
    for (const y of L.rows) {
      if (!y.h) continue;
      h += '<div class="xl-rh' + (inSelR(y.r) ? ' on' : '') + '" style="top:' + y.y + 'px;height:' + y.h + 'px"' + attr('row:' + y.r, '列號「' + y.r + '」') + '>' + y.r + '<i class="xl-redge"' + attr('rowedge:' + y.r, '第 ' + y.r + ' 列的下邊界線') + '></i></div>';
    }
    h += '</div>';
    if (s.sub) h += '<div class="xl-outline">' + [1, 2, 3].map((n) => '<button class="' + (s.sub.level === n ? 'on' : '') + '"' + attr('outline:' + n, '大綱層級 ' + n) + '>' + n + '</button>').join('') + '</div>';
    // 儲存格
    h += '<div class="xl-cells" style="width:' + L.width + 'px;height:' + L.height + 'px;font-size:' + Math.round(13.5 * z) + 'px">';
    const covered = new Set();
    const merges = s.merges.map((m) => parseRange(m)).filter(Boolean);
    for (const g of merges) M.eachCell(g, (r, c) => { if (r !== g.r1 || c !== g.c1) covered.add(addr(r, c)); });
    const af = s.af ? parseRange(s.af.range) : null;
    for (const y of L.rows) {
      if (!y.h) continue;
      for (const x of L.cols) {
        if (!x.w) continue;
        const a = addr(y.r, x.c);
        if (covered.has(a)) continue;
        const cell = s.cells[a];
        const mg = merges.find((g) => g.r1 === y.r && g.c1 === x.c);
        const bx = mg ? cellBox(L, mg.r1, mg.c1, mg.r2, mg.c2) : { x: x.x, y: y.y, w: x.w, h: y.h };
        if (!bx) continue;
        const sty = Object.assign({}, tableStyle(s, y.r, x.c) || {}, (cell && cell.s) || {});
        const cf = cell ? M.cfFor(s, y.r, x.c) : null;
        let txt = '';
        let cls = 'xl-c';
        if (cell) {
          if (ui.showF && cell.f) txt = '=' + cell.f;
          else txt = X.format(cell.v, sty);
          const v = cell.v;
          const isNum = typeof v === 'number' && !ui.showF;
          const al = sty.align || (isNum ? 'right' : X.isErr(v) || typeof v === 'boolean' ? 'center' : 'left');
          cls += ' al-' + (mg && sty.align === undefined && st.ui && false ? 'center' : al);
          if (isNum && txt.length * 7.5 * z > bx.w - 4 && !sty.wrap) txt = '#'.repeat(Math.max(1, Math.floor((bx.w - 4) / (7.5 * z))));
          if (txt !== '' && !(cell.s && cell.s.fill) && !(cf && cf.fill)) cls += ' filled';
          if (sty.wrap) cls += ' wrap';
          if (X.isErr(v)) cls += ' err';
        }
        if (s.notes[a]) cls += ' note';
        let inner = esc(txt);
        if (cf && cf.bar != null) inner = '<i class="xl-bar" style="width:' + Math.round(cf.bar * 100) + '%;background:linear-gradient(90deg,' + cf.barColor + ',#fff)"></i><span>' + inner + '</span>';
        if (cf && cf.icon) inner = '<span class="xl-icn">' + cf.icon + '</span>' + inner;
        if (af && y.r === af.r1 && x.c >= af.c1 && x.c <= af.c2) {
          const on = s.af.crit && s.af.crit[x.c];
          inner += '<button class="xl-fbtn' + (on ? ' on' : '') + '"' + attr('flt:' + colName(x.c), '「' + (cell ? X.format(cell.v, sty) : colName(x.c)) + '」欄的篩選按鈕') + '>' + (on ? '⧩' : '▾') + '</button>';
        }
        h += '<div class="' + cls + '" style="left:' + bx.x + 'px;top:' + bx.y + 'px;width:' + bx.w + 'px;height:' + bx.h + 'px;' + cellCss(sty, cf, z) + '"' + attr('cell:' + a, '儲存格 ' + a) + '>' + inner + '</div>';
      }
    }
    // 選取框
    const selBox = cellBox(L, Math.max(ui.sel.r1, L.rows[0] ? L.rows[0].r : 1), Math.max(ui.sel.c1, L.cols[0] ? L.cols[0].c : 1), Math.min(ui.sel.r2, L.rows[L.rows.length - 1].r), Math.min(ui.sel.c2, L.cols[L.cols.length - 1].c));
    const multi = ui.sel.r1 !== ui.sel.r2 || ui.sel.c1 !== ui.sel.c2;
    if (selBox) {
      if (multi) h += '<div class="xl-selfill" style="left:' + selBox.x + 'px;top:' + selBox.y + 'px;width:' + selBox.w + 'px;height:' + selBox.h + 'px"></div>';
      h += '<div class="xl-sel" style="left:' + (selBox.x - 1) + 'px;top:' + (selBox.y - 1) + 'px;width:' + (selBox.w + 1) + 'px;height:' + (selBox.h + 1) + 'px"></div>';
      if (!ui.edit && !s.protect) h += '<div class="xl-fill"' + attr('fill', '填滿控點（選取框右下角的小方塊）') + ' style="left:' + (selBox.x + selBox.w - 4) + 'px;top:' + (selBox.y + selBox.h - 4) + 'px"></div>';
    }
    const ab = cellBox(L, ui.act.r, ui.act.c);
    if (ab && multi) h += '<div class="xl-actcell" style="left:' + ab.x + 'px;top:' + ab.y + 'px;width:' + ab.w + 'px;height:' + ab.h + 'px"></div>';
    if (ui.clip && ui.clip.sheet === s.name) { const cb = cellBox(L, ui.clip.g.r1, ui.clip.g.c1, ui.clip.g.r2, ui.clip.g.c2); if (cb) h += '<div class="xl-ants" style="left:' + (cb.x - 1) + 'px;top:' + (cb.y - 1) + 'px;width:' + cb.w + 'px;height:' + cb.h + 'px"></div>'; }
    if (ui.edit && ui.edit.refs) for (const [k, g] of ui.edit.refs.entries()) { const rb = cellBox(L, g.r1, g.c1, g.r2, g.c2); if (rb) h += '<div class="xl-refbox k' + (k % 4) + '" style="left:' + rb.x + 'px;top:' + rb.y + 'px;width:' + rb.w + 'px;height:' + rb.h + 'px"></div>'; }
    // 資料驗證清單鈕
    const dv = !ui.edit && M.dvFor(s, addr(ui.act.r, ui.act.c));
    if (dv && dv.type === 'list' && ab) h += '<button class="xl-dvbtn"' + attr('dvdrop', '下拉清單按鈕') + ' style="left:' + (ab.x + ab.w + 1) + 'px;top:' + ab.y + 'px;height:' + ab.h + 'px">▾</button>';
    // 追蹤前導參照
    if (ui.trace && ui.trace.sheet === s.name) {
      const to = cellBox(L, ui.trace.r, ui.trace.c);
      if (to) {
        h += '<svg class="xl-trace" width="' + L.width + '" height="' + L.height + '">';
        for (const g of ui.trace.refs) { const fb = cellBox(L, g.r1, g.c1, g.r2, g.c2); if (!fb) continue; h += '<rect x="' + fb.x + '" y="' + fb.y + '" width="' + fb.w + '" height="' + fb.h + '" fill="none" stroke="#2F5597" stroke-width="2"/><line x1="' + (fb.x + 8) + '" y1="' + (fb.y + fb.h / 2) + '" x2="' + (to.x + 8) + '" y2="' + (to.y + to.h / 2) + '" stroke="#2F5597" stroke-width="2" marker-end="url(#xa)"/><circle cx="' + (fb.x + 8) + '" cy="' + (fb.y + fb.h / 2) + '" r="3" fill="#2F5597"/>'; }
        h += '<defs><marker id="xa" markerWidth="8" markerHeight="8" refX="6" refY="3" orient="auto"><path d="M0,0 L6,3 L0,6 z" fill="#2F5597"/></marker></defs></svg>';
      }
    }
    // 附註（選到有附註的儲存格時顯示）
    const na = addr(ui.act.r, ui.act.c);
    if (s.notes[na] && ab && !ui.edit) h += '<div class="xl-notebox" style="left:' + (ab.x + ab.w + 10) + 'px;top:' + ab.y + 'px">' + esc(s.notes[na]) + '</div>';
    // 編輯中的儲存格
    const eb = ui.edit ? cellBox(L, ui.edit.r, ui.edit.c) : ab;
    if (ui.edit && ui.edit.via === 'cell' && eb && ui.edit.sheet === s.name) h += '<input class="xl-editor"' + attr('editor', '正在編輯的儲存格') + ' style="left:' + eb.x + 'px;top:' + eb.y + 'px;width:' + Math.max(eb.w, Math.min(600, 16 + ui.edit.text.length * 9)) + 'px;height:' + eb.h + 'px;' + cellCss(M.style(s, addr(ui.edit.r, ui.edit.c)), null, z).replace(/border[^;]*;/g, '') + '" spellcheck="false" autocomplete="off">';
    else if (!ui.edit && ab && !ui.dlg && !ui.menu && !ui.ctx && !ui.flt) h += '<input class="xl-ime"' + attr('ime', '') + ' style="left:' + ab.x + 'px;top:' + ab.y + 'px;width:' + ab.w + 'px;height:' + ab.h + 'px" spellcheck="false" autocomplete="off">';
    if (ui.edit && ab) {
      const m = /([A-Z][A-Z0-9.]*)\((?:[^()]*)$/i.exec(ui.edit.text);
      const help = m && FN_HELP[m[1].toUpperCase()];
      if (help) h += '<div class="xl-fnhelp" style="left:' + ab.x + 'px;top:' + (ab.y + ab.h + 2) + 'px"><b>' + esc(help[0]) + '</b><br>' + esc(help[1]) + '</div>';
    }
    // 圖表
    for (const ch of s.charts) h += renderChartObj(sim, L, ch);
    // 凍結線
    if (s.freeze) { if (L.fzW) h += '<i class="xl-fzv" style="left:' + L.fzW + 'px"></i>'; if (L.fzH) h += '<i class="xl-fzh" style="top:' + L.fzH + 'px"></i>'; }
    h += '</div>';
    h += '<div class="xl-vscroll"><button' + attr('scroll:up', '往上捲') + '>▲</button><span></span><button' + attr('scroll:down', '往下捲') + '>▼</button></div>';
    h += '<div class="xl-hscroll"><button' + attr('scroll:left', '往左捲') + '>◀</button><span></span><button' + attr('scroll:right', '往右捲') + '>▶</button></div>';
    return h + '</div>';
  }

  function renderSheetTabs(sim) {
    const st = sim.st, ui = st.ui;
    return '<div class="xl-sheets"><button class="xl-snav">◀</button><button class="xl-snav">▶</button>' +
      st.wb.sheets.map((s, i) => {
        if (ui.renaming === i) return '<input class="xl-sname"' + attr('sheetname', '工作表名稱輸入框') + ' value="' + esc(s.name) + '">';
        return '<button class="xl-stab' + (i === st.wb.active ? ' on' : '') + '"' + attr('sheet:' + s.name, '工作表索引標籤「' + s.name + '」') + (s.tab ? ' style="border-bottom:4px solid ' + s.tab + '"' : '') + '>' + esc(s.name) + (s.protect ? ' 🔒' : '') + '</button>';
      }).join('') +
      '<button class="xl-sadd"' + attr('sheet:add', '新增工作表（＋）') + '>＋</button></div>';
  }
  function renderStatus(sim) {
    const st = sim.st, ui = st.ui, s = M.cur(st.wb);
    let info = '';
    const g = ui.sel;
    if (g.r1 !== g.r2 || g.c1 !== g.c2) {
      let cnt = 0, n = 0, sum = 0;
      const r2 = Math.min(g.r2, M.maxRow(s)), c2 = Math.min(g.c2, M.maxCol(s));
      for (let r = g.r1; r <= r2; r++) for (let c = g.c1; c <= c2; c++) { if (M.rowHidden(s, r)) continue; const v = M.val(s, addr(r, c)); if (v != null && v !== '') cnt++; if (typeof v === 'number') { n++; sum += v; } }
      if (cnt > 1) info = (n ? '平均值: ' + X.general(parseFloat((sum / n).toPrecision(10))) + '　' : '') + '項目個數: ' + cnt + (n ? '　加總: ' + X.general(parseFloat(sum.toPrecision(12))) : '');
    }
    const mode = ui.edit ? (ui.edit.via === 'fbar' || ui.edit.f2 ? '編輯' : '輸入') : (ui.painter ? '複製格式' : ui.clip ? '選取目的地，然後按 ENTER 或選擇 [貼上]' : '就緒');
    const vis = s.af ? '　篩選模式' : '';
    return '<div class="xl-status"><span>' + mode + vis + '</span>' + (ui.rec ? '<button class="xl-recstop"' + attr('macro:stop', '停止錄製（狀態列的方塊）') + '>■</button>' : '') +
      '<span class="grow"></span><span class="xl-stat">' + info + '</span>' +
      '<button' + attr('zoom:-', '縮小（－）') + '>－</button><span class="xl-zbar"><i style="width:' + Math.min(100, (s.zoom || 100) / 2) + '%"></i></span><button' + attr('zoom:+', '放大（＋）') + '>＋</button><button class="xl-zpct"' + attr('rb:zoom', '縮放比例') + '>' + (s.zoom || 100) + '%</button></div>';
  }

  // ---------------------------------------------------------------- 選單、右鍵、對話框
  function menuItems(sim, id) {
    const st = sim.st;
    if (id === 'macro') return MENUS.macro.filter(([k]) => (k === 'stop' ? !!st.ui.rec : k === 'record' ? !st.ui.rec : true));
    return MENUS[id] || [];
  }
  function renderMenu(sim) {
    const m = sim.st.ui.menu;
    const items = menuItems(sim, m.id);
    const isColor = ['fill', 'fcolor', 'tabcolor'].includes(m.id);
    return '<div class="xl-menu' + (isColor ? ' colors' : '') + '" style="left:' + m.x + 'px;top:' + m.y + 'px">' + items.map(([k, n]) => {
      if (isColor) { const hex = Excel.colorHex(k); return '<button class="xl-sw' + (k === 'none' ? ' none' : '') + '"' + attr('color:' + k, n) + ' title="' + esc(n) + '" style="background:' + (hex || '#fff') + '">' + (k === 'none' ? '無' : '') + '</button>'; }
      return '<button' + attr('menu:' + m.id + ':' + k, n) + '>' + esc(n) + '</button>';
    }).join('') + '</div>';
  }
  const CTX = {
    cell: [['cut', '剪下'], ['copy', '複製'], ['paste', '貼上'], ['pasteValues', '貼上值'], '|', ['insert', '插入…'], ['delete', '刪除…'], ['clear', '清除內容'], '|', ['sortAsc', '排序：從最小到最大'], ['sortDesc', '排序：從最大到最小'], ['filterVal', '篩選：依選取儲存格的值'], '|', ['note', '新增附註'], ['format', '儲存格格式…'], ['defname', '定義名稱…']],
    col: [['cut', '剪下'], ['copy', '複製'], ['paste', '貼上'], '|', ['insert', '插入'], ['delete', '刪除'], ['clear', '清除內容'], '|', ['format', '儲存格格式…'], ['width', '欄寬…'], ['hide', '隱藏'], ['unhide', '取消隱藏']],
    row: [['cut', '剪下'], ['copy', '複製'], ['paste', '貼上'], '|', ['insert', '插入'], ['delete', '刪除'], ['clear', '清除內容'], '|', ['format', '儲存格格式…'], ['height', '列高…'], ['hide', '隱藏'], ['unhide', '取消隱藏']],
    sheet: [['sheetInsert', '插入工作表'], ['sheetDelete', '刪除'], ['sheetRename', '重新命名'], ['sheetCopy', '移動或複製（建立複本）'], ['sheetColor', '索引標籤色彩'], ['sheetProtect', '保護工作表…'], ['sheetHide', '隱藏']],
    chart: [['chartDelete', '刪除'], ['chartType', '變更圖表類型…'], ['chartTitle', '編輯圖表標題…']],
  };
  Excel.CTX = CTX;
  function renderCtx(sim) {
    const c = sim.st.ui.ctx;
    return '<div class="xl-menu ctx" style="left:' + c.x + 'px;top:' + c.y + 'px">' + (CTX[c.kind] || []).map((it) => (it === '|' ? '<hr>' : '<button' + attr('ctx:' + it[0], '右鍵選單的「' + it[1] + '」') + '>' + esc(it[1]) + '</button>')).join('') + '</div>';
  }
  function renderFilterMenu(sim) {
    const st = sim.st, f = st.ui.flt, s = M.cur(st.wb);
    const c = f.c;
    const vals = M.filterValues(s, c);
    const sel = f.vals;
    return '<div class="xl-menu flt" style="left:' + f.x + 'px;top:' + f.y + 'px">' +
      '<button' + attr('flt:sortAsc', '從最小到最大排序') + '>A↓Z 從最小到最大排序</button><button' + attr('flt:sortDesc', '從最大到最小排序') + '>Z↓A 從最大到最小排序</button><hr>' +
      '<button' + attr('flt:clear', '清除篩選') + '>⊘ 清除「' + esc(f.name) + '」的篩選</button>' +
      '<button' + attr('flt:num', '數字／文字篩選') + '>' + (f.numeric ? '數字篩選' : '文字篩選') + ' ▸</button>' +
      (f.sub ? '<div class="xl-fsub">' + (f.numeric ? [['gt', '大於…'], ['lt', '小於…'], ['ge', '大於或等於…'], ['between', '介於…'], ['top10', '前 10 項…'], ['aboveAvg', '高於平均']] : [['eq', '等於…'], ['contains', '包含…'], ['begins', '開頭是…']]).map(([k, n]) => '<button' + attr('flt:op:' + k, n) + '>' + n + '</button>').join('') + '</div>' : '') +
      '<div class="xl-flist"><label' + attr('flt:all', '（全選）') + '><input type="checkbox"' + (sel.length === vals.length ? ' checked' : '') + '> (全選)</label>' +
      vals.map((v) => '<label' + attr('flt:v:' + v, '「' + v + '」') + '><input type="checkbox"' + (sel.includes(v) ? ' checked' : '') + '> ' + esc(v) + '</label>').join('') + '</div>' +
      '<div class="xl-fbtns2"><button class="pri"' + attr('flt:ok', '篩選選單的「確定」') + '>確定</button><button' + attr('flt:cancel', '篩選選單的「取消」') + '>取消</button></div></div>';
  }
  function renderChartEl(sim) {
    const st = sim.st, s = M.cur(st.wb);
    const ch = s.charts.find((x) => x.id === st.ui.chart);
    if (!ch) return '';
    const p = st.ui.chartEl;
    return '<div class="xl-menu chel" style="left:' + p.x + 'px;top:' + p.y + 'px"><b>圖表項目</b>' + MENUS.chartel.map(([k, n]) => '<label' + attr('chartel:' + k, '圖表項目「' + n + '」') + '><input type="checkbox"' + (ch[k] ? ' checked' : '') + '> ' + n + '</label>').join('') + '</div>';
  }
  function renderDvList(sim) {
    const st = sim.st, s = M.cur(st.wb), p = st.ui.dvList;
    const rule = M.dvFor(s, addr(st.ui.act.r, st.ui.act.c));
    if (!rule) return '';
    return '<div class="xl-menu dvl" style="left:' + p.x + 'px;top:' + p.y + 'px">' + M.dvList(st.wb, s, rule).map((v) => '<button' + attr('dvopt:' + v, '清單項目「' + v + '」') + '>' + esc(v) + '</button>').join('') + '</div>';
  }

  function fieldHtml(sim, id, f, v) {
    const [k, name, kind] = f;
    const t = 'dlg:' + id + ':' + k;
    const lab = '對話框的「' + (name || k) + '」';
    if (kind === 'check') return '<label class="xl-dchk"><input type="checkbox"' + attr(t, lab) + (v ? ' checked' : '') + '> ' + esc(name) + '</label>';
    let input;
    if (kind.startsWith('sel:') || kind === 'cols' || kind === 'macros' || kind === 'fns') {
      let opts = kind === 'cols' ? colOptions(sim, id) : kind === 'macros' ? Object.keys(sim.st.wb.macros).map((n) => [n, n]) : kind === 'fns' ? Object.keys(FN_HELP).map((n) => [n, n + '　' + FN_HELP[n][1]]) : SELECTS[kind.slice(4)] || [];
      if (kind === 'cols' && (k === 'col2')) opts = [['', '（無）']].concat(opts);
      input = '<select' + attr(t, lab) + (kind === 'fns' ? ' size="8"' : '') + '>' + opts.map(([a, b]) => '<option value="' + esc(a) + '"' + (String(v) === String(a) ? ' selected' : '') + '>' + esc(b) + '</option>').join('') + '</select>';
    } else input = '<input' + attr(t, lab) + ' type="' + (kind === 'num' ? 'number' : 'text') + '" value="' + esc(v == null ? '' : v) + '" spellcheck="false" autocomplete="off">';
    return '<label class="xl-dfield"><span>' + esc(name) + '</span>' + input + '</label>';
  }
  function colOptions(sim, id) {
    const st = sim.st, s = M.cur(st.wb);
    const g = st.ui.dlg && st.ui.dlg.g ? st.ui.dlg.g : st.ui.sel;
    const out = [];
    for (let c = g.c1; c <= g.c2; c++) { const head = st.ui.dlg && st.ui.dlg.v.header === false ? null : M.display(s, addr(g.r1, c)); out.push([colName(c), head ? head : '欄 ' + colName(c)]); }
    return out;
  }
  Excel.colOptions = colOptions;
  function renderDlg(sim) {
    const st = sim.st, d = st.ui.dlg;
    if (d.id === 'msg') return '<div class="xl-modal"><div class="xl-dlg msg"><div class="xl-dtitle">' + esc(d.title || 'Microsoft Excel') + '</div><div class="xl-dbody"><p>' + esc(d.text).replace(/\n/g, '<br>') + '</p></div><div class="xl-dbtns">' +
      (d.buttons || [['ok', '確定']]).map(([k, n], i) => '<button class="' + (i === 0 ? 'pri' : '') + '"' + attr('dlg:msg:' + k, '訊息的「' + n + '」') + '>' + esc(n) + '</button>').join('') + '</div></div></div>';
    if (d.id === 'close') return '<div class="xl-modal"><div class="xl-dlg msg"><div class="xl-dtitle">Microsoft Excel</div><div class="xl-dbody"><p>要儲存對「' + esc(st.file.name) + '」的變更嗎？</p><p class="xl-muted">如果您不儲存，您的變更將會遺失。</p></div><div class="xl-dbtns">' +
      '<button class="pri"' + attr('dlg:close:save', '「儲存」') + '>儲存</button><button' + attr('dlg:close:nosave', '「不要儲存」') + '>不要儲存</button><button' + attr('dlg:close:cancel', '「取消」') + '>取消</button></div></div></div>';
    if (d.id === 'dvfail') return '<div class="xl-modal"><div class="xl-dlg msg"><div class="xl-dtitle">Microsoft Excel</div><div class="xl-dbody"><p class="xl-err">✖ ' + esc(d.text || '此值不符合此儲存格定義的資料驗證限制。') + '</p></div><div class="xl-dbtns">' +
      '<button class="pri"' + attr('dlg:dvfail:retry', '「重試」') + '>重試</button><button' + attr('dlg:dvfail:cancel', '「取消」') + '>取消</button></div></div></div>';
    const spec = DIALOGS[d.id];
    if (!spec) return '';
    let body = spec[1].filter((f) => showField(d, f)).map((f) => fieldHtml(sim, d.id, f, d.v[f[0]])).join('');
    if (d.id === 'namemgr') body = '<table class="xl-ntable"><tr><th>名稱</th><th>參照到</th></tr>' + (Object.keys(st.wb.names).map((n) => '<tr><td>' + esc(n) + '</td><td>' + esc(st.wb.names[n]) + '</td></tr>').join('') || '<tr><td colspan="2">（還沒有定義名稱）</td></tr>') + '</table>';
    if (d.id === 'cf') body = '<p class="xl-muted">' + esc(cfDesc(d.kind)) + '</p>' + body;
    if (d.id === 'fx' && d.v.fn && FN_HELP[d.v.fn]) body += '<p class="xl-fxhelp"><b>' + esc(FN_HELP[d.v.fn][0]) + '</b><br>' + esc(FN_HELP[d.v.fn][1]) + '</p>';
    const extra = d.id === 'sort' ? '<button' + attr('dlg:sort:add', '「新增層級」') + '>＋ 新增層級</button>' : d.id === 'find' ? '<button class="pri"' + attr('dlg:find:next', '「找下一個」') + '>找下一個</button>' : d.id === 'replace' ? '<button class="pri"' + attr('dlg:replace:all', '「全部取代」') + '>全部取代</button>' : d.id === 'macrorun' ? '<button class="pri"' + attr('dlg:macrorun:run', '「執行」') + '>執行</button>' : '';
    const okName = d.id === 'find' || d.id === 'replace' || d.id === 'namemgr' ? '關閉' : '確定';
    return '<div class="xl-modal"><div class="xl-dlg"><div class="xl-dtitle">' + esc(d.title || spec[0]) + '<button' + attr('dlg:' + d.id + ':cancel', '對話框的關閉 ✕') + '>✕</button></div><div class="xl-dbody">' + body + '</div><div class="xl-dbtns">' + extra +
      (d.id === 'macrorun' ? '' : '<button class="' + (extra ? '' : 'pri') + '"' + attr('dlg:' + d.id + ':ok', '對話框的「' + okName + '」') + '>' + okName + '</button>') +
      '<button' + attr('dlg:' + d.id + ':cancel', '對話框的「取消」') + '>取消</button></div></div></div>';
  }
  function showField(d, f) {
    const k = f[0];
    if (d.id === 'cf') return k !== 'v2' || d.kind === 'between' ? !(['dup', 'aboveAvg', 'belowAvg'].includes(d.kind) && k !== 'fmt') : false;
    if (d.id === 'dv') {
      const t = d.v.type;
      if (k === 'op') return ['whole', 'decimal', 'date', 'textLength'].includes(t);
      if (k === 'v1') return ['whole', 'decimal', 'date', 'textLength'].includes(t);
      if (k === 'v2') return ['whole', 'decimal', 'date', 'textLength'].includes(t) && ['between', 'notBetween'].includes(d.v.op || 'between');
      if (k === 'list') return t === 'list';
      return true;
    }
    if (d.id === 'sort' && (k === 'col2' || k === 'ord2')) return !!d.levels2;
    if (d.id === 'fltnum' && ['andor', 'op2', 'v2'].includes(k)) return !!d.two;
    return true;
  }
  function cfDesc(kind) {
    return { gt: '格式化大於下列的儲存格：', lt: '格式化小於下列的儲存格：', between: '格式化介於下列的儲存格：', eq: '格式化等於下列的儲存格：', text: '格式化包含下列文字的儲存格：', dup: '格式化包含下列的儲存格：重複的值', top: '格式化排在最前面的儲存格（填幾項）：', bottom: '格式化排在最後面的儲存格（填幾項）：', aboveAvg: '格式化高於平均的儲存格', belowAvg: '格式化低於平均的儲存格' }[kind] || '';
  }

  // ---------------------------------------------------------------- 後台（檔案）
  function renderBackstage(sim) {
    const st = sim.st, ui = st.ui, bs = ui.bs;
    const s = M.cur(st.wb);
    const side = [['info', '資訊'], ['new', '新增'], ['open', '開啟'], ['save', '儲存檔案'], ['saveas', '另存新檔'], ['print', '列印'], ['close', '關閉']];
    let main = '';
    if (bs.page === 'saveas') {
      main = '<h2>另存新檔</h2><div class="xl-bsform"><p>📁 本機 › ' + esc(st.file.folder) + '</p>' +
        '<label>檔案名稱<input' + attr('bs:name', '檔案名稱輸入框') + ' value="' + esc(bs.name != null ? bs.name : st.file.name) + '" spellcheck="false"></label>' +
        '<label>檔案類型<select' + attr('bs:type', '檔案類型') + '>' + SELECTS.ftype.map(([k, n]) => '<option value="' + k + '"' + ((bs.type || st.file.ext) === k ? ' selected' : '') + '>' + n + '</option>').join('') + '</select></label>' +
        '<button class="xl-bsbtn"' + attr('bs:dosave', '另存新檔的「儲存」按鈕') + '>💾 儲存</button></div>';
    } else if (bs.page === 'print') {
      main = '<h2>列印</h2><div class="xl-bsprint"><div class="xl-bsform"><button class="xl-bsbtn big"' + attr('bs:doprint', '「列印」按鈕') + '>🖨 列印</button>' +
        '<label>份數<input' + attr('bs:copies', '份數') + ' type="number" value="' + (bs.copies || 1) + '"></label><p>印表機：<b>Microsoft Print to PDF</b></p>' +
        '<label>方向<select' + attr('bs:orient', '列印方向') + '>' + MENUS.orient.map(([k, n]) => '<option value="' + k + '"' + (s.print.orient === k ? ' selected' : '') + '>' + n + '</option>').join('') + '</select></label>' +
        '<label>邊界<select' + attr('bs:margins', '列印邊界') + '>' + MENUS.margins.map(([k, n]) => '<option value="' + k + '"' + (s.print.margins === k ? ' selected' : '') + '>' + n + '邊界</option>').join('') + '</select></label>' +
        '<label>縮放<select' + attr('bs:fit', '列印縮放') + '>' + MENUS.fit.map(([k, n]) => '<option value="' + k + '"' + (s.print.fit === k ? ' selected' : '') + '>' + n + '</option>').join('') + '</select></label></div>' +
        '<div class="xl-preview ' + s.print.orient + '">' + previewHtml(sim, s) + '</div></div>';
    } else if (bs.page === 'open') {
      main = '<h2>開啟</h2><div class="xl-recs">' + (Object.keys(st.files).map((n) => '<button class="xl-rec"' + attr('bs:file:' + n, '檔案「' + n + '」') + '><span class="xl-xicon sm">X</span>' + esc(n) + '</button>').join('') || '<p class="xl-muted">文件資料夾裡沒有 Excel 檔案</p>') + '</div>';
    } else if (bs.page === 'new') {
      main = '<h2>新增</h2><div class="xl-tpls"><button class="xl-tpl"' + attr('bs:blank', '空白活頁簿') + '><div class="xl-tplimg blank"></div>空白活頁簿</button>' +
        Object.keys(TEMPLATES).map((n) => '<button class="xl-tpl"' + attr('bs:tpl:' + n, '範本「' + n + '」') + '><div class="xl-tplimg"><span>' + esc(n) + '</span></div>' + esc(n) + '</button>').join('') + '</div>';
    } else {
      main = '<h2>資訊</h2><p>' + esc(st.file.name) + (st.file.saved ? '.' + st.file.ext + '　（已儲存在「' + esc(st.file.folder) + '」）' : '　（尚未儲存）') + '</p><p>工作表：' + st.wb.sheets.length + ' 張</p>' + (s.protect ? '<p>🔒 這張工作表已受保護</p>' : '');
    }
    return '<div class="xl-bs"><div class="xl-bsside"><button class="back"' + attr('bs:back', '返回（←）') + '>←</button>' + side.map(([k, n]) => '<button class="' + (bs.page === k ? 'on' : '') + '"' + attr('bs:' + k, '「' + n + '」') + '>' + n + '</button>').join('') + '</div><div class="xl-bsmain">' + main + '</div></div>';
  }
  function previewHtml(sim, s) {
    const mr = Math.min(M.maxRow(s), 30), mc = Math.min(M.maxCol(s), 12);
    let t = s.print.header ? '<div class="xl-ph">' + esc(s.print.header) + '</div>' : '';
    t += '<table class="' + (s.print.fit === 'page' ? 'fit' : '') + '">';
    for (let r = 1; r <= mr; r++) { if (M.rowHidden(s, r)) continue; t += '<tr>'; for (let c = 1; c <= mc; c++) { if (s.hc[colName(c)]) continue; const st2 = M.style(s, addr(r, c)); t += '<td style="' + (st2.b ? 'font-weight:700;' : '') + (st2.fill ? 'background:' + st2.fill : '') + '">' + esc(M.display(s, addr(r, c))) + '</td>'; } t += '</tr>'; }
    t += '</table>';
    if (s.print.footer) t += '<div class="xl-pf">' + esc(s.print.footer.replace('&[頁碼]', '1')) + '</div>';
    for (const ch of s.charts) t += '<div class="xl-pchart">📊 ' + esc(ch.title || CHART_NAME[ch.type]) + '</div>';
    return t;
  }

  // ---------------------------------------------------------------- 樞紐分析表欄位
  function renderPane(sim) {
    const st = sim.st, ui = st.ui;
    const pv = st.wb.pivots.find((p) => p.id === ui.pane);
    if (!pv) return '';
    const fields = M.pivotFields(st.wb, pv);
    const where = (f) => ((pv.rows || []).includes(f) ? 'rows' : (pv.cols || []).includes(f) ? 'cols' : (pv.vals || []).some((v) => v.f === f) ? 'vals' : Object.prototype.hasOwnProperty.call(pv.filter || {}, f) ? 'filter' : 'off');
    const AREA = [['rows', '列'], ['cols', '欄'], ['vals', 'Σ 值'], ['filter', '篩選']];
    return '<div class="xl-pane"><div class="xl-ptitle">樞紐分析表欄位<button' + attr('pv:close', '關閉欄位清單') + '>✕</button></div><p class="xl-muted">選擇要新增到報表的欄位，再按它要放的區域：</p>' +
      fields.map((f) => {
        const w = where(f);
        return '<div class="xl-pfield' + (w !== 'off' ? ' on' : '') + '"><b>' + (w !== 'off' ? '☑ ' : '☐ ') + esc(f) + '</b><span>' + AREA.map(([k, n]) => '<button class="' + (w === k ? 'on' : '') + '"' + attr('pv:' + f + ':' + k, '「' + f + '」放到「' + n + '」區域') + '>' + n + '</button>').join('') +
          (w !== 'off' ? '<button' + attr('pv:' + f + ':off', '移除「' + f + '」') + '>✕</button>' : '') + '</span></div>';
      }).join('') +
      '<label class="xl-dfield"><span>值的計算方式</span><select' + attr('pv:fn', '值欄位的計算方式') + '>' + Object.keys(M.FN_NAME).map((k) => '<option value="' + k + '"' + (((pv.vals || [])[0] || {}).fn === k ? ' selected' : '') + '>' + M.FN_NAME[k] + '</option>').join('') + '</select></label>' +
      '<div class="xl-pareas">' + AREA.map(([k, n]) => '<div><small>' + n + '</small>' + (k === 'vals' ? (pv.vals || []).map((v) => '<i>' + M.FN_NAME[v.fn || 'sum'] + ' - ' + esc(v.f) + '</i>') : k === 'filter' ? Object.keys(pv.filter || {}).map((x) => '<i>' + esc(x) + '</i>') : (pv[k] || []).map((x) => '<i>' + esc(x) + '</i>')).join('') + '</div>').join('') + '</div></div>';
  }

  // ---------------------------------------------------------------- 圖表
  const PALETTES = { 1: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'], 2: ['#2E75B6', '#9DC3E6', '#1F4E79', '#BDD7EE', '#5B9BD5', '#DEEBF7'], 3: ['#70AD47', '#FFC000', '#C00000', '#7030A0', '#00B0F0', '#ED7D31'] };
  function renderChartObj(sim, L, ch) {
    const st = sim.st, s = L.s;
    let ox = 0, oy = 0;
    for (let c = (L.fz.c || 1); c < Math.max(L.fz.c, st.ui.left); c++) ox += Excel.colW(s, c);
    for (let r = (L.fz.r || 1); r < Math.max(L.fz.r, st.ui.top); r++) oy += Excel.rowH(s, r);
    const x = ch.x - ox, y = ch.y - oy;
    if (x + ch.w < 0 || y + ch.h < 0 || x > L.width || y > L.height) return '';
    const on = st.ui.chart === ch.id;
    return '<div class="xl-chart' + (on ? ' on' : '') + '" style="left:' + x + 'px;top:' + y + 'px;width:' + ch.w + 'px;height:' + ch.h + 'px"' + attr('chart:' + ch.id, '圖表「' + (ch.title || CHART_NAME[ch.type]) + '」') + '>' +
      chartSvg(st.wb, ch) + (on ? '<button class="xl-chbtn"' + attr('chartbtn:el', '圖表右上角的「＋」（圖表項目）') + '>＋</button>' : '') + '</div>';
  }
  function chartSvg(wb, ch) {
    const D = M.chartData(wb, ch);
    const Wd = ch.w, Ht = ch.h;
    const pal = PALETTES[ch.style] || PALETTES[1];
    const hasTitle = ch.title !== false && ch.title !== null && ch.titleOn !== false;
    const titleText = typeof ch.title === 'string' && ch.title ? ch.title : (D.series.length === 1 ? D.series[0].name : '圖表標題');
    let svg = '<svg width="' + Wd + '" height="' + Ht + '" viewBox="0 0 ' + Wd + ' ' + Ht + '"><rect width="100%" height="100%" fill="#fff"/>';
    let top = 12;
    if (hasTitle && ch.titleOn !== false) { svg += '<text' + attr('chart:' + ch.id + ':title', '圖表標題') + ' x="' + Wd / 2 + '" y="26" text-anchor="middle" font-size="16" fill="#404040">' + esc(titleText) + '</text>'; top = 40; }
    const legendRight = ch.legend && (ch.type === 'pie' || ch.type === 'doughnut');
    const legH = ch.legend && !legendRight ? 24 : 0;
    const legW = legendRight ? 110 : 0;
    const left = ch.type === 'pie' || ch.type === 'doughnut' ? 10 : 48 + (ch.axis ? 16 : 0), right = 14 + legW, bottom = (ch.type === 'pie' || ch.type === 'doughnut' ? 10 : 28 + (ch.axis ? 16 : 0)) + legH;
    const pw = Wd - left - right, ph = Ht - top - bottom;
    const n = D.cats.length;
    const series = D.series;
    if (!n || !series.length) return svg + '<text x="20" y="60" fill="#999">（沒有資料）</text></svg>';
    if (ch.type === 'pie' || ch.type === 'doughnut') {
      const vals = series[0].vals.map((v) => Math.max(0, v));
      const tot = vals.reduce((a, b) => a + b, 0) || 1;
      const cx = left + pw / 2, cy = top + ph / 2, R = Math.max(10, Math.min(pw, ph) / 2 - 4);
      let a0 = -Math.PI / 2;
      vals.forEach((v, i) => {
        const a1 = a0 + v / tot * Math.PI * 2;
        const large = a1 - a0 > Math.PI ? 1 : 0;
        const p = (a) => (cx + R * Math.cos(a)).toFixed(1) + ',' + (cy + R * Math.sin(a)).toFixed(1);
        svg += v >= tot ? '<circle cx="' + cx + '" cy="' + cy + '" r="' + R + '" fill="' + pal[i % pal.length] + '"/>' : '<path d="M' + cx + ',' + cy + ' L' + p(a0) + ' A' + R + ',' + R + ' 0 ' + large + ' 1 ' + p(a1) + ' Z" fill="' + pal[i % pal.length] + '" stroke="#fff"/>';
        if (ch.labels) { const am = (a0 + a1) / 2; svg += '<text x="' + (cx + R * 0.65 * Math.cos(am)).toFixed(1) + '" y="' + (cy + R * 0.65 * Math.sin(am)).toFixed(1) + '" text-anchor="middle" font-size="12" fill="#fff" font-weight="700">' + (ch.pct !== false ? Math.round(v / tot * 100) + '%' : X.general(v)) + '</text>'; }
        a0 = a1;
      });
      if (ch.type === 'doughnut') svg += '<circle cx="' + cx + '" cy="' + cy + '" r="' + R * 0.5 + '" fill="#fff"/>';
      if (ch.legend) D.cats.forEach((c, i) => { svg += '<rect x="' + (Wd - legW + 4) + '" y="' + (top + 6 + i * 18) + '" width="10" height="10" fill="' + pal[i % pal.length] + '"/><text x="' + (Wd - legW + 18) + '" y="' + (top + 15 + i * 18) + '" font-size="11" fill="#404040">' + esc(c) + '</text>'; });
      return svg + '</svg>';
    }
    const all = series.flatMap((x) => x.vals);
    let mx = Math.max(0, ...all), mn = Math.min(0, ...all);
    if (mx === mn) mx = mn + 1;
    const step = niceStep((mx - mn) / 5);
    mx = Math.ceil(mx / step) * step; mn = Math.floor(mn / step) * step;
    const horiz = ch.type === 'bar';
    const valPos = (v) => (horiz ? left + (v - mn) / (mx - mn) * pw : top + ph - (v - mn) / (mx - mn) * ph);
    for (let v = mn; v <= mx + 1e-9; v += step) {
      const p = valPos(v);
      if (ch.grid !== false) svg += horiz ? '<line x1="' + p + '" y1="' + top + '" x2="' + p + '" y2="' + (top + ph) + '" stroke="#e3e3e3"/>' : '<line x1="' + left + '" y1="' + p + '" x2="' + (left + pw) + '" y2="' + p + '" stroke="#e3e3e3"/>';
      svg += horiz ? '<text x="' + p + '" y="' + (top + ph + 16) + '" text-anchor="middle" font-size="10" fill="#595959">' + shortNum(v) + '</text>' : '<text x="' + (left - 6) + '" y="' + (p + 4) + '" text-anchor="end" font-size="10" fill="#595959">' + shortNum(v) + '</text>';
    }
    const band = (horiz ? ph : pw) / n;
    D.cats.forEach((c, i) => {
      const p = (horiz ? top : left) + band * (i + 0.5);
      svg += horiz ? '<text x="' + (left - 6) + '" y="' + (p + 4) + '" text-anchor="end" font-size="11" fill="#595959">' + esc(c) + '</text>' : '<text x="' + p + '" y="' + (top + ph + 16) + '" text-anchor="middle" font-size="11" fill="#595959">' + esc(c) + '</text>';
    });
    const zero = valPos(0);
    if (ch.type === 'column' || ch.type === 'bar') {
      const bw = band * 0.7 / series.length;
      series.forEach((se, k) => se.vals.forEach((v, i) => {
        const off = (horiz ? top : left) + band * i + band * 0.15 + bw * k;
        const p = valPos(v);
        if (horiz) svg += '<rect x="' + Math.min(zero, p) + '" y="' + off + '" width="' + Math.abs(p - zero) + '" height="' + bw + '" fill="' + pal[k % pal.length] + '"/>';
        else svg += '<rect x="' + off + '" y="' + Math.min(zero, p) + '" width="' + bw + '" height="' + Math.abs(p - zero) + '" fill="' + pal[k % pal.length] + '"/>';
        if (ch.labels) svg += horiz ? '<text x="' + (p + 4) + '" y="' + (off + bw / 2 + 4) + '" font-size="10" fill="#404040">' + X.general(v) + '</text>' : '<text x="' + (off + bw / 2) + '" y="' + (p - 4) + '" text-anchor="middle" font-size="10" fill="#404040">' + X.general(v) + '</text>';
      }));
    } else {
      series.forEach((se, k) => {
        const pts = se.vals.map((v, i) => [(ch.type === 'scatter' ? left + band * (i + 0.5) : left + band * (i + 0.5)), valPos(v)]);
        if (ch.type === 'area') svg += '<path d="M' + pts[0][0] + ',' + zero + ' ' + pts.map((p) => 'L' + p[0] + ',' + p[1]).join(' ') + ' L' + pts[pts.length - 1][0] + ',' + zero + ' Z" fill="' + pal[k % pal.length] + '" opacity=".75"/>';
        else if (ch.type === 'line') svg += '<polyline points="' + pts.map((p) => p.join(',')).join(' ') + '" fill="none" stroke="' + pal[k % pal.length] + '" stroke-width="2.5"/>';
        for (const p of pts) svg += '<circle cx="' + p[0] + '" cy="' + p[1] + '" r="' + (ch.type === 'scatter' ? 4 : 3) + '" fill="' + pal[k % pal.length] + '"/>';
        if (ch.labels) se.vals.forEach((v, i) => { svg += '<text x="' + pts[i][0] + '" y="' + (pts[i][1] - 7) + '" text-anchor="middle" font-size="10" fill="#404040">' + X.general(v) + '</text>'; });
      });
    }
    if (ch.trend && !horiz) {
      const v = series[0].vals; const m = v.length;
      const xs = v.map((_, i) => i), xm = (m - 1) / 2, ym = v.reduce((a, b) => a + b, 0) / m;
      const b = xs.reduce((t, x, i) => t + (x - xm) * (v[i] - ym), 0) / (xs.reduce((t, x) => t + (x - xm) ** 2, 0) || 1);
      const a0 = ym - b * xm;
      svg += '<line x1="' + (left + band * 0.5) + '" y1="' + valPos(a0) + '" x2="' + (left + band * (m - 0.5)) + '" y2="' + valPos(a0 + b * (m - 1)) + '" stroke="#C00000" stroke-dasharray="6 4" stroke-width="2"/>';
    }
    svg += horiz ? '<line x1="' + zero + '" y1="' + top + '" x2="' + zero + '" y2="' + (top + ph) + '" stroke="#bfbfbf"/>' : '<line x1="' + left + '" y1="' + zero + '" x2="' + (left + pw) + '" y2="' + zero + '" stroke="#bfbfbf"/>';
    if (ch.axis) svg += '<text x="' + (left + pw / 2) + '" y="' + (Ht - legH - 6) + '" text-anchor="middle" font-size="11" fill="#595959">' + esc(ch.xTitle || '座標軸標題') + '</text><text x="12" y="' + (top + ph / 2) + '" font-size="11" fill="#595959" transform="rotate(-90 12 ' + (top + ph / 2) + ')" text-anchor="middle">' + esc(ch.yTitle || '座標軸標題') + '</text>';
    if (ch.legend) {
      const items = series.map((se, k) => [se.name, pal[k % pal.length]]);
      let lx = Wd / 2 - items.reduce((t, [nm]) => t + 26 + nm.length * 12, 0) / 2;
      for (const [nm, col] of items) { svg += '<rect x="' + lx + '" y="' + (Ht - 18) + '" width="10" height="10" fill="' + col + '"/><text x="' + (lx + 14) + '" y="' + (Ht - 9) + '" font-size="11" fill="#404040">' + esc(nm) + '</text>'; lx += 26 + nm.length * 12; }
    }
    return svg + '</svg>';
  }
  Excel.chartSvg = chartSvg;
  function niceStep(x) { const p = Math.pow(10, Math.floor(Math.log10(x || 1))); const f = x / p; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * p; }
  function shortNum(v) { return Math.abs(v) >= 10000 ? X.general(v / 1000) + 'K' : X.general(parseFloat(v.toPrecision(6))); }

  // ================================================================ 標記、字幕
  Excel.say = function (sim, text, ms) {
    clearTimeout(sim.sayT);
    if (!text) { sim.sayEl.classList.remove('on'); return; }
    sim.sayEl.textContent = text;
    sim.sayEl.classList.add('on');
    if (ms) sim.sayT = setTimeout(() => sim.sayEl.classList.remove('on'), ms);
  };
  Excel.findEl = function (sim, t) {
    if (!t) return null;
    const list = sim.box.querySelectorAll('[data-t]');
    for (const el of list) if (el.dataset.t === t) return el;
    if (t.endsWith('*')) for (const el of list) if (el.dataset.t.startsWith(t.slice(0, -1))) return el;
    return null;
  };
  function placeMark(sim, t) {
    const el = Excel.findEl(sim, t);
    if (!el || el.offsetParent === null) { sim.markEl.classList.remove('on'); return false; }
    const r = el.getBoundingClientRect(), b = sim.box.getBoundingClientRect();
    const s = sim.scale;
    Object.assign(sim.markEl.style, { left: ((r.left - b.left) / s - 6) + 'px', top: ((r.top - b.top) / s - 6) + 'px', width: (r.width / s + 12) + 'px', height: (r.height / s + 12) + 'px' });
    sim.markEl.classList.add('on');
    return true;
  }
  Excel.mark = function (sim, t) {
    if (!t) { sim.markTarget = null; sim.markT = false; sim.markEl.classList.remove('on'); return true; }
    const tt = Array.isArray(t) ? t[0] : t;
    sim.markTarget = tt; sim.markT = true;
    return placeMark(sim, tt);
  };

  global.Excel = Excel;
})(window);
