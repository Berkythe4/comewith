// e2e: the Block Planner page itself, in headless Edge, against a FAKE backend.
//
//   node scripts/e2e_planner_ui.mjs
//
// The real planner.html + assets/planner-core.js run unmodified. Two things are
// swapped by request interception: the supabase-js CDN module (-> a stub that
// reads tables from this script's in-memory state) and the block-planner edge
// function (-> a stateful fake that records every call). So this proves the
// PAGE: what it renders and exactly what it asks the server to do. The server
// side is covered by supabase/functions/block-planner/core.test.ts and the
// live checks in the sprint report.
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

// ---- fixture, relative to now so carryover is always "yesterday" -------------
const H = 3600e3, D = 24 * H;
const iso = (t) => new Date(t).toISOString();
const now = Date.now();
const CWC = '46aa89f63f031880a8f7913033cf2f19d90d9fea72fd262bceeaf1f8ab88191f@group.calendar.google.com';
const KEITH = 'berky@comewith.org';
const mk = (id, key, title, startOff, hours, cal = CWC, extra = {}) => ({
  gcal_event_id: id, calendar_id: cal, planner_key: key, title, description_base: key ? `Time block. planner_key: ${key}` : 'dinner',
  html_link: 'https://calendar.google.com/x', start_at: iso(now + startOff), end_at: iso(now + startOff + hours * H), all_day: false,
  deleted_in_gcal: false, moved_from_start_at: null, written_at: null, write_error: null, synced_at: iso(now), ...extra,
});
const state = {
  blocks: [
    mk('adm_past', 'cw-admin', 'CW Admin', -1 * D, 2.5),          // ended yesterday, open task -> carryover
    mk('adm_next', 'cw-admin', 'CW Admin', 6 * D, 2.5),
    mk('dev_1', 'dev', 'Dev', 2 * H, 2),                            // later today
    mk('flex_1', 'flex', 'Flex', 1 * D, 1, KEITH),
    mk('ctx_1', null, 'Dinner w/ Sam', 1 * D + 3 * H, 2, KEITH),    // context only
    mk('gone_1', 'relax', 'Relax', 2 * D, 1, KEITH, { deleted_in_gcal: true }),
  ],
  links: [
    { id: 'L1', block_gcal_event_id: 'adm_past', task_source: 'comewith', task_id: 't1', position: 0, est_minutes: null, completed_at: null, task_title_cache: 'Book Signal' },
    { id: 'L2', block_gcal_event_id: 'dev_1', task_source: 'comewith', task_id: 't2', position: 0, est_minutes: 60, completed_at: null, task_title_cache: 'Planner tests' },
    { id: 'L3', block_gcal_event_id: 'dev_1', task_source: 'comewith', task_id: 't3', position: 1, est_minutes: 90, completed_at: null, task_title_cache: 'Fix nav' },
    { id: 'L4', block_gcal_event_id: 'gone_1', task_source: 'comewith', task_id: 't4', position: 0, est_minutes: null, completed_at: null, task_title_cache: 'Read' },
  ],
  tasks: [
    { source: 'comewith', id: 't1', title: 'Book Signal', notes: null, due: null, priority: 'high', status: 'todo', done: false, project: 'DI', owners: ['Keith'], context: 'DI #4', url: null },
    { source: 'comewith', id: 't2', title: 'Planner tests', notes: null, due: null, priority: null, status: 'todo', done: false, project: 'CW', owners: [], context: null, url: null },
    { source: 'comewith', id: 't3', title: 'Fix nav', notes: null, due: null, priority: null, status: 'todo', done: false, project: 'CW', owners: [], context: null, url: null },
    { source: 'comewith', id: 't4', title: 'Read', notes: null, due: null, priority: null, status: 'todo', done: false, project: 'CW', owners: [], context: null, url: null },
    { source: 'comewith', id: 't5', title: 'Pick 30 tracks', notes: null, due: null, priority: 'medium', status: 'todo', done: false, project: 'CWR', owners: ['Keith'], context: 'SHOW 14', url: null },
    { source: 'comewith', id: 't6', title: 'Email Kim', notes: null, due: null, priority: null, status: 'todo', done: false, project: 'DI', owners: [], context: null, url: null },
    { source: 'comewith', id: 't8', title: 'JSD Sew Fall Multiples', notes: null, due: '2026-12-31', priority: null, status: 'todo', done: false, project: 'JSD', owners: ['Juice'], context: null, url: null },
    { source: 'comewith', id: 't7', title: 'Old thing', notes: null, due: null, priority: null, status: 'done', done: true, project: 'CW', owners: [], context: null, url: null },
  ],
  calls: [], failNext: null, series: [],
};
let seq = 100;
function fn(body) {
  state.calls.push(body);
  if (state.failNext && state.failNext === body.action) { state.failNext = null; return [400, { ok: false, error: 'Simulated server failure' }]; }
  const gcal = { written: 1, unchanged: 0, pending: 0, errors: [] };
  switch (body.action) {
    case 'status': return [200, { ok: true, me_name: state.teammate ? 'Martin' : 'Keith', me_email: state.teammate ? 'martin@comewith.org' : KEITH, is_site_owner: !state.teammate,
      setup_step: state.setupStep || 'done', series: state.series, google_configured: !state.notConnected, oauth_client_ready: true, state: { last_sync_status: 'ok', last_sync_at: iso(now) },
      calendars: [{ calendar_id: CWC, label: 'Come With', color: '#E84A86' }, { calendar_id: KEITH, label: 'Keith', color: '#7DB8FF' }],
      adapters: { comewith: { label: 'Come With', available: true }, jsdops: { label: 'JSD Ops', available: false, reason: 'JSD Ops has no task list yet' } } }];
    case 'sync': return [200, { ok: true, status: 'ok', moved: [], deleted: [] }];
    case 'tasks': return body.source === 'jsdops' ? [200, { ok: true, available: false, reason: 'JSD Ops has no task list yet (stub)', tasks: [] }] : [200, { ok: true, available: true, tasks: state.tasks }];
    case 'assign': {
      const pos = state.links.filter(l => l.block_gcal_event_id === body.block_id).length;
      body.items.forEach((it, i) => state.links.push({ id: 'L' + (seq++), block_gcal_event_id: body.block_id, task_source: it.source, task_id: it.task_id, position: pos + i, est_minutes: null, completed_at: null }));
      return [200, { ok: true, added: body.items, gcal }];
    }
    case 'unassign': state.links = state.links.filter(l => l.id !== body.link_id); return [200, { ok: true, gcal }];
    case 'reorder': body.link_ids.forEach((id, i) => { state.links.find(l => l.id === id).position = i; }); return [200, { ok: true, gcal }];
    case 'move': state.links.forEach(l => { if (body.link_ids.includes(l.id)) l.block_gcal_event_id = body.to_block_id; }); return [200, { ok: true, moved: body.link_ids.length, gcal }];
    case 'complete': { const t = state.tasks.find(x => x.id === body.task_id); t.done = body.done; t.status = body.done ? 'done' : 'todo'; return [200, { ok: true, task: t, gcal }]; }
    case 'update_task': { const t = state.tasks.find(x => x.id === body.task_id); if ('title' in body.patch) t.title = body.patch.title; return [200, { ok: true, task: t, gcal }]; }
    case 'setup_step': state.setupStep = body.step; return [200, { ok: true, setup_step: body.step }];
    case 'series_save': {
      const sid = 'S' + (seq++);
      state.series.push({ id: sid, title: body.series.title, weekdays: body.series.weekdays, start_time: body.series.start_time, end_time: body.series.end_time, color: body.series.color, google_event_id: null });
      state.blocks.push(mk('loc-' + sid + '-1', 'admin', body.series.title, 3 * H, 2, 'planner:me', { source: 'local', series_id: sid }));
      return [200, { ok: true }];
    }
    case 'set_outcome': { const l = state.links.find(x => x.id === body.link_id); l.outcome = body.outcome; if (body.minutes != null) l.est_minutes = body.minutes; return [200, { ok: true, link: l, gcal }]; }
    case 'set_estimate': { const l = state.links.find(x => x.id === body.link_id); l.est_minutes = body.minutes; return [200, { ok: true, link: l }]; }
    default: return [400, { ok: false, error: 'unknown' }];
  }
}
const FAKE_SB = `
export function createClient() {
  return {
    auth: { getSession: async () => ({ data: { session: { access_token: 'fake' } } }), signInWithPassword: async () => ({}) },
    from(table) {
      const q = { select() { return q; }, gte() { return q; }, order() { return q; },
        range: async () => { const r = await fetch('/__fake/' + table); return { data: await r.json(), error: null }; } };
      return q;
    },
  };
}`;

const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript' };
const server = await new Promise((res) => {
  const s = http.createServer((rq, rs) => {
    let p = decodeURIComponent(new URL(rq.url, 'http://x').pathname);
    if (p === '/planner') p = '/planner.html';
    if (p.startsWith('/__fake/')) {
      const t = p.slice(8);
      rs.writeHead(200, { 'Content-Type': 'application/json' });
      rs.end(JSON.stringify(t === 'planner_blocks' ? state.blocks : t === 'planner_block_tasks' ? state.links : []));
      return;
    }
    const f = path.join(ROOT, p);
    if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { rs.writeHead(404); rs.end(); return; }
    rs.writeHead(200, { 'Content-Type': TYPES[path.extname(f)] || 'application/octet-stream' });
    fs.createReadStream(f).pipe(rs);
  });
  s.listen(8711, '127.0.0.1', () => res(s));
});

const browser = await chromium.launch({ channel: 'msedge', headless: true });
let fails = 0;
const check = (ok, msg) => { console.log(`${ok ? 'PASS' : 'FAIL'}  ${msg}`); if (!ok) fails++; };
const last = (action) => [...state.calls].reverse().find(c => c.action === action);
const errors = [];
async function newPage(width, height, query = '') {
  const ctx = await browser.newContext({ viewport: { width, height } });
  await ctx.route('https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2/+esm', (r) => r.fulfill({ contentType: 'text/javascript', body: FAKE_SB }));
  await ctx.route('https://fonts.googleapis.com/**', (r) => r.fulfill({ contentType: 'text/css', body: '' }));
  await ctx.route('**/functions/v1/block-planner', async (r) => {
    if (r.request().method() === 'OPTIONS') return r.fulfill({ status: 200, headers: { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Headers': '*' } });
    const [status, body] = fn(JSON.parse(r.request().postData() || '{}'));
    await r.fulfill({ status, contentType: 'application/json', headers: { 'Access-Control-Allow-Origin': '*' }, body: JSON.stringify(body) });
  });
  const page = await ctx.newPage();
  page.setDefaultTimeout(8000); // everything is local: a longer wait is a failure
  page.on("pageerror", (e) => { errors.push(e.message); console.log("PAGEERROR", e.message); });
  page.on('console', (m) => { if (m.type() === 'error' && !/favicon|404|status of 400/.test(m.text())) errors.push(m.text()); }); // 400 = the simulated failure
  await page.goto('http://localhost:8711/planner' + query);
  await page.waitForSelector('.blk[data-blk]');
  await page.waitForSelector('.trow');
  return page;
}
const settle = (page) => page.waitForTimeout(350);

try {
  // ===== narrow pop-out (520 x 860): list view ==================================
  const page = await newPage(520, 860);
  check(await page.isVisible('#app'), 'pop-out renders signed in');
  check((await page.getAttribute('[data-view=list]', 'class')).includes('on'), 'narrow window defaults to the compact list view');
  // the context event is a day out; if that is next week, step forward to it
  if (!(await page.locator('.blk.ctx').count())) { await page.click('[data-wk="1"]'); }
  check(await page.locator('.blk.ctx:has-text("Dinner w/ Sam")').count() === 1, 'context event (no planner_key) renders greyed (class ctx)');
  await page.click('[data-wk="0"]');
  const ctxClickable = await page.locator('.blk.ctx[data-blk]').count();
  check(ctxClickable === 0, 'context events are not assignable (no drop target / no sheet)');
  check(await page.locator('text=ended with 1 open task').count() === 1, 'carryover prompt shows for the ended CW Admin block');
  check(await page.locator('text=was deleted in Google Calendar and still holds 1 task').count() === 1, 'deleted-in-GCal block with tasks is flagged, tasks kept');
  check(await page.locator('.trow').count() === 3, 'tasks already in a block are hidden by default (3 of 7 open shown)');
  check(await page.locator('.tlist >> text=4 already in a block').count() === 1, 'the list says how many are hidden for being in a block');
  // the two panes split the window in half, both on screen
  const th = (await page.locator('#tasksPane').boundingBox()), bh = (await page.locator('#blocksPane').boundingBox());
  check(Math.abs(th.height - bh.height) < 4 && bh.y + bh.height <= 860 + 1, `pop-out: tasks and blocks each take half (${Math.round(th.height)} / ${Math.round(bh.height)} px)`);
  await page.selectOption('#fPlan', 'planned');
  check(await page.locator('.trow').count() === 4, 'blocks filter "in a block": only the 4 planned tasks');
  check(await page.locator('.tlist >> text=3 not in any block').count() === 1, 'and it says how many unplanned it hid');
  await page.selectOption('#fPlan', 'unplanned');
  await page.click('[data-showplanned]');
  check(await page.locator('.trow').count() === 7, '"show" brings the planned ones back (7 open)');
  check((await page.inputValue('#fPlan')) === '', 'and resets the blocks filter to any');
  // owner filter is a multi-select
  await page.click('#fOwnerSum');
  await page.check('#fOwnerPop [data-owner="Keith"]');
  await page.check('#fOwnerPop [data-owner="Juice"]');
  check(await page.isVisible('#fOwnerPop') && (await page.textContent('#fOwnerSum')).includes('2 owners'), 'owner dropdown stays open while ticking; says "2 owners"');
  const shownTitles = await page.locator('.trow .tt').allTextContents();
  check(shownTitles.length === 3 && shownTitles.every(x => /Book Signal|Pick 30 tracks|JSD Sew/.test(x)), `two owners ticked -> only their tasks (${shownTitles.join(', ')})`);
  await page.click('[data-ownerclear]');
  await page.click('#blocksPane .pane-h h2');
  check(await page.locator('.trow').count() === 7 && !(await page.isVisible('#fOwnerPop')), 'clear restores all; clicking elsewhere closes the dropdown');
  // complete straight from the task list
  await page.click('.trow:has-text("Fix nav") [data-tdone]');
  await settle(page);
  const dn = last('complete');
  check(dn && dn.task_id === 't3' && dn.done === true && !dn.link_id, 'task list: ✓ done completes the source task');
  check(await page.locator('.trow:has-text("Fix nav")').count() === 0, 'a done task leaves the list (hide done is on)');
  await page.uncheck('#fHideDone');
  await page.click('.trow:has-text("Fix nav") [data-tdone]');
  await settle(page);
  check(last('complete').done === false, '↺ reopen re-opens it');
  await page.check('#fHideDone');
  // edit a due date + details straight from the task list
  await page.click('.trow:has-text("Email Kim") [data-tedit]');
  await page.fill('[data-tform] [data-tf=due]', '2026-12-20');
  await page.fill('[data-tform] [data-tf=notes]', 'Ask about the March minimum');
  await page.click('[data-tform] [data-tsave]');
  await settle(page);
  const ed = last('update_task');
  check(ed && ed.task_id === 't6' && ed.patch.due === '2026-12-20' && ed.patch.notes === 'Ask about the March minimum' && !('title' in ed.patch), 'task list: edit writes the due date + details to the task (only changed fields)');
  check(await page.locator('.trow:has-text("Email Kim") >> text=due Dec 20').count() === 1, 'the new due date shows on the row');
  check(await page.locator('.trow:has-text("Planner tests") .chip.inblk').count() === 1, 'task shows which block it is already in');

  // keyboard picker assign
  await page.click('.trow:has-text("Pick 30 tracks") [data-pick]');
  await page.waitForSelector('#pkQ');
  await page.keyboard.type('dev');
  await page.keyboard.press('Enter');
  await settle(page);
  let a = last('assign');
  check(a && a.block_id === 'dev_1' && a.items.length === 1 && a.items[0].task_id === 't5', 'keyboard picker: filter "dev" + Enter assigns to the Dev block');
  check(state.links.some(l => l.block_gcal_event_id === 'dev_1' && l.task_id === 't5'), 'assignment stored');

  // bulk select -> one block
  await page.check('.trow:has-text("Email Kim") input[type=checkbox]');
  await page.check('.trow:has-text("Read") input[type=checkbox]');
  check(await page.isVisible('#bulkBar'), 'bulk bar appears with 2 selected');
  await page.click('#bulkAdd');
  await page.waitForSelector('#pkQ');
  await page.click('[data-pkb="flex_1"]');
  await settle(page);
  a = last('assign');
  check(a && a.block_id === 'flex_1' && a.items.map(i => i.task_id).sort().join() === 't4,t6', 'bulk: 2 tasks -> Flex in one call');
  check(state.links.filter(l => l.task_id === 't4').length === 2, 'a task can sit in more than one block (Read: Relax + Flex)');

  // someone else's task: asks first; No = nothing written, Yes = assigned
  let nAssign = state.calls.filter(x => x.action === 'assign').length;
  page.once('dialog', (d) => d.dismiss());
  await page.click('.trow:has-text("JSD Sew Fall Multiples") [data-pick]');
  await page.waitForSelector('#pkQ'); await page.click('[data-pkb="dev_1"]'); await settle(page);
  check(state.calls.filter(x => x.action === 'assign').length === nAssign, "Juice's task: declining the prompt assigns nothing");
  let asked = '';
  page.once('dialog', (d) => { asked = d.message(); d.accept(); });
  await page.click('.trow:has-text("JSD Sew Fall Multiples") [data-pick]');
  await page.waitForSelector('#pkQ'); await page.click('[data-pkb="dev_1"]'); await settle(page);
  check(/assigned to Juice, not you/.test(asked) && last('assign').items[0].task_id === 't8', "Juice's task: prompt names the owner; accepting assigns it");

  // carryover: explicit Move only
  const movesBefore = state.calls.filter(c => c.action === 'move').length;
  check(movesBefore === 0, 'nothing auto-moved on load');
  await page.click('.banner [data-carry="adm_past"]');
  await settle(page);
  const mv = last('move');
  check(mv && mv.to_block_id === 'adm_next' && mv.link_ids.join() === 'L1', 'carryover Move sends the open task to the next CW Admin block');

  // re-home the orphaned block's task
  await page.click('.banner [data-rehome="gone_1"]');
  await page.waitForSelector('#pkQ');
  await page.click('[data-pkb="adm_next"]');
  await settle(page);
  check(last('move').link_ids.join() === 'L4' && last('move').to_block_id === 'adm_next', 're-home moves the deleted block\'s task');

  // ☰ tasks on a block card filters the task list to that block, overriding the other filters
  await page.selectOption('#fPlan', 'unplanned');
  await page.click('.blk[data-blk="dev_1"] [data-fblk]');
  check(await page.isHidden('#sheet'), '☰ tasks does not open the block sheet');
  check(await page.isVisible('#bFilter') && (await page.textContent('#bFilter')).includes('Dev'), 'a bar names the block being shown');
  const devN = state.links.filter(l => l.block_gcal_event_id === "dev_1").length;
  const dTitles = await page.locator('.trow .tt').allTextContents();
  check(dTitles.length > 0 && dTitles.length <= devN, `only that block's tasks show, even with "not in a block" set (${dTitles.join(', ')})`);
  await page.click('[data-bfclear]');
  check(await page.isHidden('#bFilter'), '✕ all tasks clears the block filter');
  await page.selectOption('#fPlan', '');

  // block sheet: complete, reorder, estimate, inline edit, remove
  await page.click('.blk[data-blk="dev_1"]');
  await page.waitForSelector('#sheet:not(.hidden) .lrow');
  check(await page.locator('#sheet .lrow').count() === 4, 'block sheet lists its 4 tasks');
  check(await page.locator('#sheet >> text=150 of 120 min estimated').count() === 1, 'load bar: 150 of 120 min (overbooked), 1 unestimated noted');
  await page.click('#sheet [data-done="L2"]');
  await settle(page);
  const c = last('complete');
  check(c && c.task_id === 't2' && c.done === true && c.link_id === 'L2', 'complete sends source task + link');
  check(await page.locator('#sheet .lrow.d:has-text("Planner tests")').count() === 1, 'completed task shows struck through (☑)');
  await page.click('#sheet [data-down="L2"]');
  await settle(page);
  const ro = last('reorder');
  check(ro && ro.block_id === 'dev_1' && ro.link_ids[0] === 'L3' && ro.link_ids[1] === 'L2', 'reorder ↓ sends the new order');
  await page.fill('#sheet [data-est="L3"]', '45');
  await page.press('#sheet [data-est="L3"]', 'Tab');
  await settle(page);
  check(last('set_estimate')?.minutes === 45, 'estimate saved (45 min)');
  await page.click('#sheet [data-edit="L3"]');
  await page.fill('#sheet [data-ef=title]', 'Fix nav (mobile)');
  await page.selectOption('#sheet [data-ef=priority]', 'high');
  await page.click('#sheet [data-esave="L3"]');
  await settle(page);
  const up = last('update_task');
  check(up && up.task_id === 't3' && up.patch.title === 'Fix nav (mobile)' && up.patch.priority === 'high' && !('due' in up.patch), 'inline edit writes only changed fields to the source task');

  // optimistic rollback on failure
  state.failNext = 'unassign';
  const before = await page.locator('#sheet .lrow').count();
  await page.click('#sheet [data-rm="L3"]');
  await page.waitForSelector('.toast.err');
  await settle(page);
  check(await page.locator('#sheet .lrow').count() === before, 'failed remove rolls back (task back in the block) with an error toast');
  await page.click('#sheet [data-rm="L3"]');
  await settle(page);
  check(await page.locator('#sheet .lrow').count() === before - 1 && last('unassign').link_id === 'L3', 'remove works when the server accepts it');
  await page.keyboard.press('Escape');

  // JSD tab
  await page.click('[data-src=jsdops]');
  await page.waitForSelector('.flag');
  check(/Not linked/.test(await page.textContent('.flag')), 'JSD tab is clearly flagged as not linked');
  await page.screenshot({ path: path.join(ROOT, 'scripts/control_harness/_build/planner_narrow.png'), fullPage: true });

  // ===== wide window: week grid + drag & drop =====================================
  const wide = await newPage(1300, 900);
  check((await wide.getAttribute('[data-view=list]', 'class')).includes('on'), 'list (top to bottom) is the default, wide windows too');
  check(await wide.locator('.lday .blk[data-blk="dev_1"] li').count() === 3, 'list view shows every task in a block as a sub-bullet');
  // done straight from the block's sub-bullet, without opening the block
  const box = wide.locator('.lday .blk[data-blk="dev_1"] li:not(.d) [data-ldone]').first();
  const lid = await box.getAttribute('data-ldone');
  await box.click();
  await settle(wide);
  const bd = last('complete');
  check(bd && bd.link_id === lid && bd.done === true, 'block sub-bullet ☐ marks that task done');
  check(await wide.isHidden('#sheet'), 'ticking a sub-bullet does not open the block');
  check(await wide.locator(`.lday .blk[data-blk="dev_1"] li.d [data-ldone="${lid}"]`).count() === 1, 'it shows ☑ and struck through');
  await wide.click(`[data-ldone="${lid}"]`);
  await settle(wide);
  check(last('complete').done === false && await wide.locator(`.lday .blk[data-blk="dev_1"] li:not(.d) [data-ldone="${lid}"]`).count() === 1, 'clicking ☑ re-opens it');
  await wide.click('[data-view=grid]');
  check(await wide.locator('.week .daycol').count() === 5, '5 days (today + 4) is the default span');
  check(await wide.locator('.day-h.today').count() === 1, 'today is the first visible day');
  const tw = (await wide.locator('#tasksPane').boundingBox()), bw = (await wide.locator('#blocksPane').boundingBox());
  check(Math.abs(tw.width - bw.width) < 4, `wide: tasks and blocks side by side, half each (${Math.round(tw.width)} / ${Math.round(bw.width)} px)`);
  await wide.click('[data-span=week]');
  check(await wide.locator('.week .daycol').count() === 7, 'Week shows Mon–Sun (7 columns)');
  await wide.click('[data-span="5day"]');
  await wide.click('[data-showplanned]').catch(() => {});
  const target = state.blocks.find(b => b.gcal_event_id === 'flex_1');
  // make sure the flex block's week is shown
  const inView = await wide.locator('.blk[data-blk="flex_1"]').count();
  if (!inView) await wide.click('[data-wk="1"]');
  const callsBefore = state.calls.filter(x => x.action === 'assign').length;
  await wide.dragAndDrop('.trow:has-text("Pick 30 tracks")', '.blk[data-blk="flex_1"]');
  await settle(wide);
  a = last('assign');
  check(state.calls.filter(x => x.action === 'assign').length === callsBefore + 1 && a.block_id === target.gcal_event_id && a.items[0].task_id === 't5', 'drag a task onto a block assigns it');
  await wide.keyboard.press('t');
  await wide.screenshot({ path: path.join(ROOT, 'scripts/control_harness/_build/planner_week.png'), fullPage: true });

  // ===== not connected: Connect Google button; failed sign-in explained ==============
  state.notConnected = true;
  const nc = await newPage(520, 860, '?google=error&why=' + encodeURIComponent('You signed in as keith.berkman@gmail.com. The planner has to be connected as berky@comewith.org.'));
  check(await nc.locator('.banner [data-gconnect]').count() >= 1, 'not connected: banner offers Connect Google');
  check(await nc.locator('.banner.bad:has-text("signed in as keith.berkman@gmail.com")').count() === 1, 'a refused sign-in comes back as a readable error banner');
  check(!(await nc.evaluate(() => location.search)), 'the ?google= result is cleared from the address bar');
  state.notConnected = false;

  // ===== a teammate's first open: setup walkthrough, Google optional (264) ==========
  state.teammate = true; state.setupStep = 'blocks'; state.notConnected = true;
  state.links = state.links.filter(l => l.task_id !== 't6'); // the bulk test left it in Flex
  state.links.push({ id: 'LT', block_gcal_event_id: 'dev_1', task_source: 'comewith', task_id: 't6', position: 9, est_minutes: null, completed_at: null, task_title_cache: 'Email Kim' });
  state.tasks.find(x => x.id === 't6').done = false;
  const tm = await newPage(520, 860);
  check(await tm.isVisible('#setup') && (await tm.textContent('#setup')).includes('Set up your time blocks'), 'first open: the walkthrough starts at "set up your time blocks"');
  check(await tm.isDisabled('[data-su-next="tasks"]'), 'Next is disabled until there is a block');
  check(await tm.locator('[data-src=jsdops]').count() === 0, 'a teammate sees no JSD tab');
  check(await tm.locator('.banner [data-gconnect]').count() === 0, 'a teammate is not nagged to connect Google');
  await tm.fill('#suTitle', 'Admin');
  await tm.click('[data-su-day="5"]');
  await tm.click('[data-su-save]');
  await settle(tm);
  const ss = last('series_save');
  check(ss && ss.series.title === 'Admin' && ss.series.weekdays.join() === '1,3,5' && ss.series.start_time === '09:00', `the block is saved with its days and times (${JSON.stringify(ss && ss.series)})`);
  check((await tm.textContent('#setup .slist')).includes('Admin'), 'it is listed in the walkthrough');
  await tm.click('[data-su-next="tasks"]');
  await settle(tm);
  check(last('setup_step').step === 'tasks' && (await tm.textContent('#setup')).includes('worked on it but didn'), 'step 2 teaches adding tasks, done and ◐ worked on');
  await tm.click('[data-su-next="google"]');
  await settle(tm);
  check(await tm.locator('#setup [data-gconnect]').count() === 1 && (await tm.textContent('#setup')).includes('martin@comewith.org'), 'step 3 offers Google for their own calendar');
  await tm.click('[data-su-skip="1"]');
  await settle(tm);
  check(last('setup_step').step === 'done' && last('setup_step').skipped_google === true && await tm.isHidden('#setup'), 'Skip for now finishes setup without Google');
  check(await tm.locator('.blk[data-blk^="loc-"]').count() >= 1, 'their planner-only block shows in the blocks list');
  // ◐ closes the task out of the block, logs the time, and puts it back in open tasks
  const kim = '.trow:has-text("Email Kim")', card = '.blk[data-blk="dev_1"]';
  check(await tm.locator(kim).count() === 0, 'planned task is not in the open (unplanned) list');
  await tm.click(card);
  await tm.waitForSelector('#sheet:not(.hidden) .lrow');
  const n0 = state.calls.filter(c => c.action === 'set_outcome').length;
  await tm.click('#sheet [data-worked="LT"]');
  check(await tm.isVisible('#logDlg') && state.calls.filter(c => c.action === 'set_outcome').length === n0, '◐ with no minutes asks how long first, and saves nothing yet');
  await tm.screenshot({ path: path.join(ROOT, 'scripts/control_harness/_build/planner_log.png') });
  await tm.keyboard.press('Escape');
  check(await tm.isHidden('#logDlg') && await tm.isVisible('#sheet'), 'Esc cancels the question only');
  await tm.click('#sheet [data-worked="LT"]');
  await tm.click('[data-logset="60"]');
  await tm.click('[data-logsave]');
  await settle(tm);
  check(last('set_outcome').link_id === 'LT' && last('set_outcome').outcome === 'worked' && last('set_outcome').minutes === 60, 'Log and close sends the minutes with it');
  check((await tm.textContent('#sheet .lrow.w[data-link="LT"]')).includes('1h logged') && await tm.inputValue('#sheet [data-est="LT"]') === '60', 'the closed row keeps its time');
  await tm.click('#sheet [data-close]');
  check((await tm.textContent(card + ' li.w')).includes('1h'), 'the block card shows ◐ and the time');
  check((await tm.textContent(kim + ' .chip.worked')).includes('1 block · 1h logged') && await tm.locator(kim + ' .chip.inblk').count() === 0, 'it is back in open tasks at once, with its time');
  check(await tm.locator(kim + ' [data-worked]').count() === 0, 'and has no ◐ button until it is in a block again');
  // the next block: a fresh log, the total carries
  await tm.click(kim + ' [data-pick]');
  await tm.fill('#pkQ', 'flex');
  await tm.keyboard.press('Enter');
  await settle(tm);
  const l2 = state.links.find(l => l.task_id === 't6' && l.block_gcal_event_id === last('assign').block_id);
  check(l2 && l2.id !== 'LT' && l2.est_minutes === null && state.links.find(l => l.id === 'LT').est_minutes === 60, 'a new block starts with empty minutes; the first log is untouched');
  await tm.evaluate(() => window.scrollTo(0, 0));
  if (!(await tm.locator(`.blk[data-blk="${l2.block_gcal_event_id}"]`).count())) await tm.click('[data-wk="1"]');
  await tm.click(`.blk[data-blk="${l2.block_gcal_event_id}"] .bt`);
  await tm.waitForSelector(`#sheet [data-est="${l2.id}"]`);
  // type the minutes and press ◐ straight after: one click is enough, no question
  await tm.fill(`#sheet [data-est="${l2.id}"]`, '90');
  await tm.click(`#sheet [data-worked="${l2.id}"]`);
  await settle(tm); await settle(tm);
  check(await tm.isHidden('#logDlg') && last('set_outcome').link_id === l2.id && last('set_outcome').minutes === 90, 'minutes already typed: ◐ closes it in one click');
  check((await tm.textContent(`#sheet .lrow[data-link="${l2.id}"]`)).includes('2 blocks · 2h 30m logged'), 'time adds up across blocks');
  await tm.screenshot({ path: path.join(ROOT, 'scripts/control_harness/_build/planner_closed.png') });
  await tm.click(`#sheet [data-worked="${l2.id}"]`);
  await settle(tm);
  check(last('set_outcome').outcome === null && await tm.locator('#sheet .lrow.w').count() === 0, '◐ again re-opens it in the block');
  await tm.click('#sheet [data-close]');
  await tm.click('#setupBtn');
  check((await tm.textContent('#setup')).includes('My blocks') && (await tm.textContent('#setup')).includes('Admin'), '⚙ opens My blocks with their blocks and the Google step');
  await tm.click('#setup [data-close]');
  state.teammate = false; state.setupStep = 'done'; state.notConnected = false;

  check(errors.length === 0, `no page errors${errors.length ? ': ' + errors.join(' | ') : ''}`);
} finally {
  await browser.close();
  server.close();
}
console.log(fails ? `\n${fails} FAILED` : '\nAll planner UI checks passed.');
process.exit(fails ? 1 : 0);
