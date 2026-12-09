/** 電源符號「⏻」(U+23FB)：手機（Android、部分 iOS）字型沒有這個字會顯示成方框，
 *  所以把畫面上所有文字裡的 ⏻ 自動換成自己畫的圖示（講解、字幕、虛擬畫面按鈕、提示都適用）。 */
(function () {
  const CH = '\u23FB';
  const SKIP = { TEXTAREA: 1, INPUT: 1, SCRIPT: 1, STYLE: 1 };
  function fix(node) {
    if (node.nodeType === 3) {
      if (node.nodeValue.indexOf(CH) < 0) return;
      const p = node.parentNode;
      if (!p || SKIP[p.nodeName]) return;
      const parts = node.nodeValue.split(CH);
      const frag = document.createDocumentFragment();
      parts.forEach((t, i) => {
        if (i) { const s = document.createElement('span'); s.className = 'pw-ico'; s.setAttribute('aria-label', '電源'); frag.appendChild(s); }
        if (t) frag.appendChild(document.createTextNode(t));
      });
      p.replaceChild(frag, node);
    } else if (node.nodeType === 1 && !SKIP[node.nodeName]) {
      if ((node.textContent || '').indexOf(CH) < 0) return;
      Array.from(node.childNodes).forEach(fix);
    }
  }
  function start() {
    fix(document.body);
    new MutationObserver((ms) => ms.forEach((m) => {
      if (m.type === 'characterData') fix(m.target);
      else m.addedNodes.forEach(fix);
    })).observe(document.body, { childList: true, subtree: true, characterData: true });
  }
  if (document.body) start(); else document.addEventListener('DOMContentLoaded', start);
})();
