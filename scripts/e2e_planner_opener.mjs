// e2e: Block Planner pop-out <-> opener, CROSS-ORIGIN, in headless Edge.
//
//   node scripts/e2e_planner_opener.mjs
//
// Serves the repo on two local origins - :8701 plays comewith.org (the planner),
// :8702 plays JSD Ops (docs/planner/jsdops-test-page.html) - and a third, :8703,
// plays a stranger. Checks:
//   1. the JSD page's "Plan ↗" button opens a named pop-out at <planner>/planner
//   2. the dashboard-style button (same origin) does the same
//   3. the planner's postMessage reaches the cross-origin opener (allowlisted)
//   4. a forged "changed" message from a non-planner origin is IGNORED
// Needs Playwright: resolved from this repo or ../Comewith-consulting/jsd-ops.
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const req = createRequire(import.meta.url);
let chromium;
for (const base of [ROOT, path.resolve(ROOT, '../Comewith-consulting/jsd-ops')]) {
  try { ({ chromium } = req(req.resolve('playwright', { paths: [base] }))); break; } catch { /* next */ }
}
if (!chromium) { console.error('Playwright not found'); process.exit(2); }

const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css', '.png': 'image/png' };
function serve(port) {
  return new Promise((res) => {
    const s = http.createServer((rq, rs) => {
      let p = decodeURIComponent(new URL(rq.url, 'http://x').pathname);
      if (p === '/planner') p = '/planner.html';            // mirrors _redirects
      const f = path.join(ROOT, p);
      if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { rs.writeHead(404); rs.end('nf'); return; }
      rs.writeHead(200, { 'Content-Type': TYPES[path.extname(f)] || 'application/octet-stream' });
      fs.createReadStream(f).pipe(rs);
    });
    s.listen(port, '127.0.0.1', () => res(s));
  });
}

const PLANNER = 'http://localhost:8701', JSD = 'http://localhost:8702', STRANGER = 'http://localhost:8703';
const servers = await Promise.all([8701, 8702, 8703].map(serve));
const browser = await chromium.launch({ channel: 'msedge', headless: true });
let fails = 0;
const check = (ok, msg) => { console.log(`${ok ? 'PASS' : 'FAIL'}  ${msg}`); if (!ok) fails++; };
try {
  const ctx = await browser.newContext();
  const page = await ctx.newPage();
  await page.goto(`${JSD}/docs/planner/jsdops-test-page.html?planner=${encodeURIComponent(PLANNER)}`);
  await page.waitForFunction(() => !!window.cwPlanner);

  // 1. the button opens the pop-out
  const [pop] = await Promise.all([ctx.waitForEvent('page'), page.click('#plan')]);
  await pop.waitForLoadState('domcontentloaded');
  check(pop.url() === `${PLANNER}/planner`, `JSD button opens the planner pop-out (${pop.url()})`);
  const title = await pop.title();
  check(/Block Planner/.test(title), `pop-out is the planner page ("${title}")`);
  await pop.close();

  // 3. planner -> cross-origin opener, via the real notifyOpener()
  const [pop2] = await Promise.all([
    ctx.waitForEvent('page'),
    page.evaluate((o) => window.open(o + '/planner?selftest=postmessage', 'cw-planner', 'width=520,height=860'), PLANNER),
  ]);
  await pop2.waitForLoadState('domcontentloaded');
  await page.waitForFunction(() => Number(document.getElementById('n').textContent) >= 1, null, { timeout: 8000 }).catch(() => {});
  const n1 = Number(await page.textContent('#n'));
  check(n1 === 1, `opener on another origin received the planner's "changed" message (count ${n1})`);
  await pop2.close();

  // 4. a forged message from a stranger is ignored
  const [pop3] = await Promise.all([
    ctx.waitForEvent('page'),
    page.evaluate((o) => window.open(o + '/docs/planner/jsdops-test-page.html', 'stranger'), STRANGER),
  ]);
  await pop3.waitForLoadState('domcontentloaded');
  await pop3.evaluate(() => window.opener.postMessage({ type: 'cw-planner:changed', what: 'forged' }, '*'));
  await page.waitForTimeout(600);
  const n2 = Number(await page.textContent('#n'));
  check(n2 === 1, `forged message from ${STRANGER} ignored (count still ${n2})`);
  await pop3.close();

  // 2. same-origin opener (the dashboard's path) gets it too
  const dash = await ctx.newPage();
  await dash.goto(`${PLANNER}/docs/planner/jsdops-test-page.html?planner=${encodeURIComponent(PLANNER)}`);
  await dash.waitForFunction(() => !!window.cwPlanner);
  const [pop4] = await Promise.all([ctx.waitForEvent('page'), dash.evaluate(() => window.cwPlanner.open('abc_20261208T200000Z'))]);
  await pop4.waitForLoadState('domcontentloaded');
  check(pop4.url() === `${PLANNER}/planner?block=abc_20261208T200000Z`, 'deep link carries ?block=');
  await pop4.close();
  const [pop5] = await Promise.all([ctx.waitForEvent('page'), dash.evaluate((o) => window.open(o + '/planner?selftest=postmessage', 'cw-planner'), PLANNER)]);
  await pop5.waitForLoadState('domcontentloaded');
  await dash.waitForFunction(() => Number(document.getElementById('n').textContent) >= 1, null, { timeout: 8000 }).catch(() => {});
  check(Number(await dash.textContent('#n')) === 1, 'same-origin opener received it too');
} finally {
  await browser.close();
  servers.forEach((s) => s.close());
}
console.log(fails ? `\n${fails} FAILED` : '\nAll opener checks passed.');
process.exit(fails ? 1 : 0);
