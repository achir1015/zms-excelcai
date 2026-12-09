/* 課程題目自動檢查（無頭瀏覽器）：在看不見的虛擬 Excel 上把每一課、每一種題目變化自動做一遍。
 * 用法：node tests/run_verify.js [課號前綴，例如 A 或 C03] [--max 每個範本最多幾種變化（預設 12）]
 * 需要 playwright-core（環境變數 PW_CORE 指定路徑，或專案 node_modules）與已下載的 Chromium。 */
'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..');
const pwPath = process.env.PW_CORE || ['playwright-core', 'E:/AI Agent/Claude Code/xiaoke-chess/node_modules/playwright-core'].find((p) => { try { require.resolve(p); return true; } catch (e) { return false; } });
const { chromium } = require(pwPath);
const args = process.argv.slice(2);
const maxI = args.indexOf('--max');
const filter = args.find((a, i) => !a.startsWith('--') && !(maxI >= 0 && i === maxI + 1)) || '';
const MAX = maxI >= 0 ? +args[maxI + 1] : 12;

const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png', '.svg': 'image/svg+xml' };
const server = http.createServer((req, res) => {
  const p = path.join(ROOT, decodeURIComponent(req.url.split('?')[0]));
  if (!p.startsWith(ROOT) || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { res.writeHead(404); res.end(); return; }
  res.writeHead(200, { 'Content-Type': (TYPES[path.extname(p)] || 'application/octet-stream') + '; charset=utf-8' });
  fs.createReadStream(p).pipe(res);
});

(async () => {
  await new Promise((r) => server.listen(0, '127.0.0.1', r));
  const port = server.address().port;
  const local = process.env.LOCALAPPDATA ? path.join(process.env.LOCALAPPDATA, 'ms-playwright') : '';
  const exe = process.env.CHROME_EXE || (local && fs.existsSync(local) ? fs.readdirSync(local).filter((d) => /^chromium_headless_shell-|^chromium-\d/.test(d)).sort().reverse()
    .map((d) => [path.join(local, d, 'chrome-headless-shell-win64', 'chrome-headless-shell.exe'), path.join(local, d, 'chrome-win64', 'chrome.exe')]).flat().find((p) => fs.existsSync(p)) : undefined);
  const browser = await chromium.launch(Object.assign({ headless: true }, exe ? { executablePath: exe } : {}));
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } });
  const errs = [];
  page.on('pageerror', (e) => errs.push(e.message));
  await page.goto('http://127.0.0.1:' + port + '/tests/verify.html');
  const t0 = Date.now();
  const res = await page.evaluate(([f, m]) => window.runAll(f, m), [filter, MAX]);
  const bad = res.filter((r) => !r.ok);
  for (const r of bad) console.log('✗ ' + r.id + ' ' + r.title + ' → ' + r.problem);
  console.log('通過 ' + (res.length - bad.length) + ' / ' + res.length + '（' + ((Date.now() - t0) / 1000).toFixed(1) + ' 秒）');
  if (errs.length) console.log('頁面錯誤：\n' + [...new Set(errs)].join('\n'));
  await browser.close();
  server.close();
  process.exit(bad.length || errs.length ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(2); });
