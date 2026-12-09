/* 課程資料（assets/course/*.json）與出題規則（和 pc/course.py 相同：題目範本 × 參數組合，挑還沒做過的變化）。 */
(function (global) {
  'use strict';
  const C = { parts: [], lessons: [], byId: {} };
  let loading = null;

  C.load = function () {
    if (!loading) {
      loading = (async () => {
        const idx = await fetch('assets/course/index.json', { cache: 'no-cache' }).then((r) => r.json());
        const parts = [];
        for (const p of idx.parts) {
          let data = null;
          try { data = await fetch('assets/course/' + p.file, { cache: 'no-cache' }).then((r) => (r.ok ? r.json() : null)); } catch (e) { data = null; }
          if (!data) continue;
          const ls = data.lessons.map((L) => Object.assign(L, { part: p.id }));
          parts.push(Object.assign({}, p, { lessons: ls }));
          C.lessons.push(...ls);
        }
        C.parts = parts;
        for (const L of C.lessons) C.byId[L.id] = L;
        return C;
      })();
    }
    return loading;
  };

  C.lesson = (id) => C.byId[id];
  C.index = (id) => C.lessons.findIndex((L) => L.id === id);
  C.next = (id) => C.lessons[C.index(id) + 1] || null;
  C.prev = (id) => C.lessons[C.index(id) - 1] || null;

  // 參數代入：{{x}}、{{x.k}}（物件參數的欄位）；整個字串剛好是 "{{x}}" 時代入原本的值（物件、數字、布林）
  function look(v, path, alias) {
    const segs = path.split('.');
    if (alias && alias[segs[0]]) segs.splice(0, 1, ...alias[segs[0]].split('.'));
    let cur = v;
    for (const s of segs) { if (cur == null || typeof cur !== 'object' || !(s in cur)) return undefined; cur = cur[s]; }
    return cur;
  }
  function fill(t, v, alias) {
    if (typeof t === 'string') {
      const whole = t.match(/^\{\{([\w.]+)\}\}$/);
      if (whole) { const r = look(v, whole[1], alias); return r === undefined ? t : JSON.parse(JSON.stringify(r)); }
      return t.replace(/\{\{([\w.]+)\}\}/g, (m, k) => { const r = look(v, k, alias); return r === undefined ? m : (typeof r === 'object' ? JSON.stringify(r) : String(r)); });
    }
    if (Array.isArray(t)) return t.map((x) => fill(x, v, alias));
    if (t && typeof t === 'object') { const o = {}; for (const k of Object.keys(t)) o[fill(k, v, alias)] = fill(t[k], v, alias); return o; }
    return t;
  }
  C.fill = fill;

  function combos(tpl, limit = 200) {
    const params = tpl.params || {};
    const keys = Object.keys(params).sort();
    let out = [{}];
    for (const k of keys) {
      const nx = [];
      for (const o of out) for (const val of params[k]) { nx.push(Object.assign({}, o, { [k]: val })); if (nx.length >= limit) break; }
      out = nx;
    }
    return out;
  }
  function hash(s) {
    let a = 2166136261, b = 5381;
    for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); a = Math.imul(a ^ c, 16777619); b = (Math.imul(b, 33) + c) | 0; }
    return (a >>> 0).toString(16).padStart(8, '0') + (b >>> 0).toString(16).padStart(8, '0');
  }
  C.variantKey = (lid, tid, v) => hash(JSON.stringify([lid, tid, Object.keys(v).sort().map((k) => [k, v[k]])]));

  C.instantiate = function (L, tpl, v) {
    const al = tpl.alias || {};
    const f = (x) => fill(x, v, al);
    return {
      lesson: L.id, template: tpl.id, source: 'builtin',
      title: f(tpl.title), prompt: f(tpl.prompt), setup: f(tpl.setup || {}), steps: f(tpl.steps || []),
      hints: f(tpl.hints || []).filter(Boolean), strict: !!(tpl.strict || L.strict), allowDelete: !!tpl.allowDelete,
      values: v, variant: C.variantKey(L.id, tpl.id, v),
    };
  };

  /** 挑一道這位學員還沒做過的題目變化（全部做過就隨機） */
  C.pick = function (L, used) {
    const u = new Set(used || []);
    const pool = [];
    for (const tpl of L.exercises || []) for (const v of combos(tpl)) pool.push([u.has(C.variantKey(L.id, tpl.id, v)) ? 1 : 0, Math.random(), tpl, v]);
    if (!pool.length) return null;
    pool.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    return C.instantiate(L, pool[0][2], pool[0][3]);
  };
  C.variantCount = (L) => (L.exercises || []).reduce((n, t) => n + combos(t).length, 0);

  /** 講解文字：`反引號` → <code>，其餘跳脫 */
  C.rich = function (text) {
    const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    return esc(String(text || '')).replace(/`([^`]+)`/g, '<code>$1</code>').replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>');
  };

  global.Course = C;
})(window);
