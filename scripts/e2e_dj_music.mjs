// e2e: the Music tab, the real page in headless Edge against PROD, as two throwaway artists, then the owner's view.
//   node scripts/e2e_dj_music.mjs [--live] [--shots <dir>]
// Proves the promise the page makes: nobody but the DJ sees their sets, picks and follows - not another DJ, not us.
// The test show is added pending, approved and removed inside begin/rollback, so no real DJ ever sees it.
import http from 'node:http'; import fs from 'node:fs'; import path from 'node:path'; import crypto from 'node:crypto';
import { createRequire } from 'node:module'; import { fileURLToPath } from 'node:url';
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..'), REF = 'yaytdosxfhcqatmhctzk', LIVE = process.argv.includes('--live'), si = process.argv.indexOf('--shots'), SHOTS = si > 0 ? process.argv[si + 1] : null;
const req = createRequire(import.meta.url); let chromium;
for (const base of [ROOT, path.resolve(ROOT, '../Comewith-consulting/jsd-ops')]) { try { ({ chromium } = req(req.resolve('playwright', { paths: [base] }))); break; } catch { /* next */ } }
if (!chromium) { console.error('Playwright not found'); process.exit(2); }
const env = Object.fromEntries(fs.readFileSync(path.join(ROOT, '.env'), 'utf8').split(/\r?\n/).filter((l) => /^[A-Z_]+=/.test(l)).map((l) => [l.slice(0, l.indexOf('=')), l.slice(l.indexOf('=') + 1).trim().replace(/^["']|["']$/g, '')]));
const UA = { 'User-Agent': 'comewith-e2e' }, mgmt = { Authorization: 'Bearer ' + env.SBP_PAT, 'Content-Type': 'application/json', ...UA };
const sql = async (query) => { const r = await fetch(`https://api.supabase.com/v1/projects/${REF}/database/query`, { method: 'POST', headers: mgmt, body: JSON.stringify({ query }) }), j = await r.json(); if (!r.ok) throw new Error(JSON.stringify(j).slice(0, 300)); return j; };
const keys = await (await fetch(`https://api.supabase.com/v1/projects/${REF}/api-keys?reveal=true`, { headers: mgmt })).json(), KEY = (keys.find((k) => k.type === 'secret') || keys.find((k) => k.name === 'service_role')).api_key;
const auth = (method, p, body) => fetch(`https://${REF}.supabase.co/auth/v1/admin/${p}`, { method, headers: { apikey: KEY, Authorization: 'Bearer ' + KEY, 'Content-Type': 'application/json', ...UA }, body: body && JSON.stringify(body) }).then((r) => r.json().catch(() => ({})));
let pass = 0, fail = 0; const ok = (c, name, got) => { c ? pass++ : fail++; console.log(`${c ? 'PASS' : 'FAIL'}  ${name}${c || got === undefined ? '' : '  got: ' + JSON.stringify(got)}`); };
const server = http.createServer((q, s) => { const p = path.join(ROOT, decodeURIComponent(new URL(q.url, 'http://x').pathname)); if (!p.startsWith(ROOT) || path.basename(p).startsWith('.') || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { s.writeHead(404); return s.end(); }
  s.writeHead(200, { 'Content-Type': { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8' }[path.extname(p)] || 'application/octet-stream' }); q.method === 'HEAD' ? s.end() : fs.createReadStream(p).pipe(s); });
await new Promise((r) => server.listen(0, '127.0.0.1', r));
const URL0 = LIVE ? 'https://comewith.org/bookings.html' : `http://127.0.0.1:${server.address().port}/bookings.html`;
const TAG = crypto.randomBytes(4).toString('hex'), PW = crypto.randomBytes(18).toString('base64url'), ZZ = 'ZZ E2E ' + TAG, U = []; let browser;
const as = (uid, body) => sql(`begin; select set_config('request.jwt.claims', '{"sub":"${uid}","role":"authenticated"}', true); set local role authenticated; ${body}; rollback;`);
try {
  for (const n of ['A', 'B']) { const u = await auth('POST', 'users', { email: `e2e-mu-${n}-${TAG}@example.com`.toLowerCase(), password: PW, email_confirm: true }); if (!u.id) throw new Error('no test login'); const x = { id: u.id, email: u.email }; U.push(x);
    x.actor = (await sql(`insert into public.actors (kind, display_name, user_id, public_profile) values ('person', 'E2E Music ${n} ${TAG}', '${u.id}', false) returning id`))[0].id; }
  browser = await chromium.launch({ channel: 'msedge', headless: true }); const errs = [];
  const open = async (u) => { const page = await (await browser.newContext({ viewport: { width: 1280, height: 950 }, timezoneId: 'America/New_York' })).newPage(); page.setDefaultTimeout(15000);
    page.on('pageerror', (e) => errs.push(e.message)); page.on('console', (m) => { if (m.type() === 'error' && !/favicon|status of 40[46]|soundcloud|sndcdn/i.test(m.text() + m.location().url)) errs.push(m.text()); });
    page.on('dialog', (d) => d.accept(d.type() === 'prompt' ? 'E2E set' : undefined)); await page.goto(URL0); await page.fill('#siEmail', u.email); await page.fill('#siPass', PW); await page.click('#siGo'); await page.click('#tabs [data-tab="music"]'); await page.locator('#muCount').waitFor({ timeout: 25000 }); return page; };
  const [a, b] = await Promise.all(U.map(open)), shot = async (p, n) => { if (SHOTS) await p.screenshot({ path: path.join(SHOTS, n + '.png'), fullPage: n !== 'mu-phone' }); };
  ok(/can be missing or wrong/.test(await a.locator('.munote').innerText()) && /Updated/.test(await a.locator('.munote').innerText()), 'says the data is public, incomplete, and when it was updated'); await shot(a, 'mu-find');
  const find = async (p, q) => { await p.fill('#muQ', q); await p.waitForTimeout(500); return p.locator('.murow'); };
  await a.selectOption('#muWeeks', '12'); await a.locator('#muCount').waitFor();
  const name = (await sql(`select x->>'n' n from (select public.dj_music_pool(current_date, 12) p from (select set_config('request.jwt.claims', '{"sub":"${U[0].id}","role":"authenticated"}', true)) c) q, jsonb_array_elements(p->'artists') x where (x->>'cnt')::int > 3 and x->>'ok' = 'true' and length(x->>'n') > 6 order by (x->>'fol')::int desc nulls last limit 1`))[0].n;
  let r = await find(a, name); ok(await r.count() >= 1, 'search finds an artist by name', name);
  await r.first().locator('[data-mfollow]').click(); await a.locator('[data-mfollow][aria-pressed="true"]').waitFor(); await r.first().locator('[data-mopen]').click(); await a.locator('[data-mpick]').first().waitFor();
  await a.locator('[data-mpick]').first().click(); await a.locator('.musong .ok').waitFor(); await a.locator('[data-mpick]').first().click(); await a.waitForFunction(() => document.querySelectorAll('.musong .ok').length === 2); await a.locator('[data-mpass]').first().click(); await a.locator('text=Passed').first().waitFor(); await shot(a, 'mu-songs');
  let d = await sql(`select (select count(*)::int from public.dj_sets where owner_user_id = '${U[0].id}') s, (select count(*)::int from public.dj_set_tracks where owner_user_id = '${U[0].id}' and not passed) t, (select count(*)::int from public.dj_set_tracks where owner_user_id = '${U[0].id}' and passed) p, (select count(*)::int from public.dj_watch where owner_user_id = '${U[0].id}') w`);
  ok(d[0].s === 1 && d[0].t === 2 && d[0].p === 1 && d[0].w === 1, 'a set, two songs, one pass and one follow are saved', d[0]);
  await a.click('[data-mview="sets"]'); await a.click('[data-mset]'); const first = await a.locator('.musong .mumain div').first().innerText(); await a.locator('[data-mmove="1"]').first().click(); await a.waitForFunction((t) => document.querySelector('.musong .mumain div').innerText !== t, first);
  ok(true, 'songs can be put in order'); await a.click('[data-mexp]'); ok(/Songs in your sets/.test(await a.locator('#xLists').innerText()), 'a set exports through the one export box'); await a.keyboard.press('Escape'); await shot(a, 'mu-set');
  await a.click('[data-mview="history"]'); ok(await a.locator('#muBody .musong').count() === 3, 'history lists all three songs');
  // ---- adding a show
  const day = new Date(Date.now() + 9 * 864e5).toISOString().slice(0, 10), add = async (p, who, venue) => { await p.click('#muAdd'); await p.fill('#ma_artists', who); await p.fill('#ma_date', day); await p.fill('#ma_venue', venue); await p.click('#maGo'); };
  await a.click('[data-mview="find"]'); await add(a, ZZ, 'Elsewhere'); await a.locator('#maModal').waitFor({ state: 'hidden' }); await a.locator('#muCount').waitFor(); await a.uncheck('#muSongs').catch(() => {}); await (await find(a, ZZ)).first().waitFor();
  ok(/added by you/i.test(await a.locator('.murow').first().innerText()), 'the DJ who added a show sees it at once'); await shot(a, 'mu-added');
  await add(a, ZZ, 'Elsewhere'); await a.locator('#maMsg', { hasText: 'Already listed' }).waitFor(); ok(true, 'adding it twice is caught'); await a.keyboard.press('Escape');
  // ---- the other DJ, and us
  await b.click('#tabs [data-tab="home"]'); await b.click('#tabs [data-tab="music"]'); await b.selectOption('#muWeeks', '4'); await b.locator('#muCount').waitFor(); ok(await (await find(b, ZZ)).count() === 0, 'another DJ does not see it before approval');
  await b.click('[data-mview="sets"]'); ok(/No sets yet/.test(await b.locator('#muBody').innerText()), 'another DJ sees none of the first one’s sets');
  const q = `select (select count(*)::int from public.dj_sets where owner_user_id = '${U[0].id}') s, (select count(*)::int from public.dj_set_tracks where owner_user_id = '${U[0].id}') t, (select count(*)::int from public.dj_watch where owner_user_id = '${U[0].id}') w, (select count(*)::int from public.dj_listing_adds where owner_user_id = '${U[0].id}') l`;
  const own = (await sql(`select id from public.profiles where is_owner`))[0].id, seenB = (await as(U[1].id, q))[0], seenO = (await as(own, q))[0];
  ok(!seenB.s && !seenB.t && !seenB.w && !seenB.l, 'asked directly, the database gives another DJ nothing', seenB); ok(!seenO.s && !seenO.t && !seenO.w && seenO.l === 1, 'the site owner gets nothing but the show sent for approval', seenO);
  const steal = await as(U[1].id, `with x as (update public.dj_sets set name = 'taken' where owner_user_id = '${U[0].id}' returning 1) select count(*)::int n from x`); ok(steal[0].n === 0, 'another DJ cannot change them');
  let refused = false; try { await as(U[1].id, `select public.decide_listing((select id from public.dj_listing_adds limit 1), true)`); } catch (e) { refused = /master admin/.test(e.message); } ok(refused, 'a DJ cannot approve listings');
  const lid = (await sql(`select id from public.dj_listing_adds where owner_user_id = '${U[0].id}'`))[0].id;
  const ap = await sql(`begin; select set_config('request.jwt.claims', '{"sub":"${own}","role":"authenticated"}', true); select public.decide_listing('${lid}', true); select set_config('request.jwt.claims', '{"sub":"${U[1].id}","role":"authenticated"}', true);
    select count(*)::int n, (select source from public.ra_events where ra_id = 'man:dj-${lid}') src from jsonb_array_elements(public.dj_music_pool(current_date, 4)->'artists') x where x->>'n' = '${ZZ}'; rollback;`); ok(ap[0].n === 1 && ap[0].src === 'manual', 'once approved every DJ sees it, as a listing no refresh deletes', ap[0]);
  // ---- report something missing
  await a.click('#muReport'); ok(await a.inputValue('#n_page') === 'Music', 'a report goes to Notes, filed under Music'); await a.fill('#n_note', 'E2E missing show ' + TAG); await a.click('#nSave'); await a.locator('#nModal').waitFor({ state: 'hidden' });
  ok((await sql(`select count(*)::int n from public.feedback_log where created_by = '${U[0].id}' and page = 'DJ tool: Music' and origin = 'user'`))[0].n === 1, 'the report reached the team’s Notes');
  await a.setViewportSize({ width: 390, height: 844 }); await a.fill('#muQ', ''); await a.waitForTimeout(500); ok(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'fits a phone'); await shot(a, 'mu-phone');
  ok(!errs.length, 'no page errors', errs.slice(0, 4));
} catch (e) { fail++; console.log('FAIL  stopped: ' + (e.stack || e).toString().slice(0, 900)); if (SHOTS) for (const [i, c] of (browser?.contexts() || []).entries()) await c.pages()[0]?.screenshot({ path: path.join(SHOTS, `zz-fail${i}.png`), fullPage: true }).catch(() => {}); }
finally {
  await browser?.close().catch(() => {}); server.close();
  for (const u of U) { await sql(`delete from public.notifications where from_user_id = '${u.id}'; delete from public.feedback_log where created_by = '${u.id}'; delete from public.dj_listing_adds where owner_user_id = '${u.id}'; delete from public.actors where user_id = '${u.id}'`).catch((e) => console.log('CLEANUP ' + e.message)); await auth('DELETE', 'users/' + u.id); }
  if (U.length) { await sql(`select public.dj_listing_bell(null)`); const l = U.map((u) => `'${u.id}'`).join(','), left = await sql(['dj_sets', 'dj_set_tracks', 'dj_watch', 'dj_listing_adds'].map((t) => `select '${t}' t, count(*)::int n from public.${t} where owner_user_id in (${l})`).join(' union all ') + ` union all select 'auth', count(*)::int from auth.users where id in (${l}) union all select 'listing', count(*)::int from public.ra_events where title = '${ZZ}'`); ok(left.every((x) => !x.n), 'cleaned up: nothing left behind', left); }
  console.log(`\n${pass} passed, ${fail} failed`); process.exitCode = fail ? 1 : 0;
}
