// e2e: the DJ booking tool, the real page in headless Edge against PROD, as a throwaway artist.
//
//   node scripts/e2e_dj_bookings.mjs            the working tree, served locally
//   node scripts/e2e_dj_bookings.mjs --live     https://comewith.org/bookings.html
//   node scripts/e2e_dj_bookings.mjs --shots <dir>   also save screenshots there
//
// It creates one login (example.com address, no email sent) linked to one private actor, drives the page the way an
// artist would, checks what landed in the database, then deletes both. Every dj_* row belongs to that login and goes
// with it; the last check counts the leftovers. No other artist's data is read. Keys stay in memory, never printed.
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..'), REF = 'yaytdosxfhcqatmhctzk';
const LIVE = process.argv.includes('--live'), si = process.argv.indexOf('--shots'), SHOTS = si > 0 ? process.argv[si + 1] : null;
const req = createRequire(import.meta.url); let chromium;
for (const base of [ROOT, path.resolve(ROOT, '../Comewith-consulting/jsd-ops')]) { try { ({ chromium } = req(req.resolve('playwright', { paths: [base] }))); break; } catch { /* next */ } }
if (!chromium) { console.error('Playwright not found'); process.exit(2); }
const env = Object.fromEntries(fs.readFileSync(path.join(ROOT, '.env'), 'utf8').split(/\r?\n/).filter((l) => /^[A-Z_]+=/.test(l)).map((l) => [l.slice(0, l.indexOf('=')), l.slice(l.indexOf('=') + 1).trim().replace(/^['"]|['"]$/g, '')]));
const UA = { 'User-Agent': 'comewith-e2e' };
// A dropped connection never reached the database, so it is safe to try again; anything else fails at once.
const sql = async (query, tries = 3) => { const r = await fetch(`https://api.supabase.com/v1/projects/${REF}/database/query`, { method: 'POST', headers: { Authorization: 'Bearer ' + env.SBP_PAT, 'Content-Type': 'application/json', ...UA }, body: JSON.stringify({ query }) }); const j = await r.json(); if (!r.ok && tries > 1 && /connection timeout/i.test(j.message || '')) { await new Promise((k) => setTimeout(k, 3000)); return sql(query, tries - 1); } if (!r.ok) throw new Error('SQL: ' + JSON.stringify(j).slice(0, 300)); return j; };
const keys = await (await fetch(`https://api.supabase.com/v1/projects/${REF}/api-keys?reveal=true`, { headers: { Authorization: 'Bearer ' + env.SBP_PAT, ...UA } })).json();
const KEY = (keys.find((k) => k.type === 'secret') || keys.find((k) => k.name === 'service_role')).api_key;
const auth = (method, p, body) => fetch(`https://${REF}.supabase.co/auth/v1/admin/${p}`, { method, headers: { apikey: KEY, Authorization: 'Bearer ' + KEY, 'Content-Type': 'application/json', ...UA }, body: body && JSON.stringify(body) }).then((r) => r.json().catch(() => ({})));

let pass = 0, fail = 0;
const ok = (c, name, got) => { c ? pass++ : fail++; console.log(`${c ? 'PASS' : 'FAIL'}  ${name}${c || got === undefined ? '' : '  got: ' + JSON.stringify(got)}`); };
const TAG = crypto.randomBytes(4).toString('hex'), EMAIL = `e2e-dj-${TAG}@example.com`, PW = crypto.randomBytes(18).toString('base64url');
let elsRooms = null, uid = null, actor = null, browser = null, etag = '"v1"';
const server = http.createServer((q, s) => {
  const p = path.join(ROOT, decodeURIComponent(new URL(q.url, 'http://x').pathname)); if (!p.startsWith(ROOT) || path.basename(p).startsWith('.') || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { s.writeHead(404); return s.end(); }
  s.writeHead(200, { 'Content-Type': { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css', '.svg': 'image/svg+xml' }[path.extname(p)] || 'application/octet-stream', ETag: etag, 'Cache-Control': 'no-cache' });
  q.method === 'HEAD' ? s.end() : fs.createReadStream(p).pipe(s);
});
await new Promise((r) => server.listen(0, '127.0.0.1', r));
const URL0 = LIVE ? 'https://comewith.org/bookings.html' : `http://127.0.0.1:${server.address().port}/bookings.html`;
const Y = new Date().getFullYear(), iso = (d) => d.toISOString().slice(0, 10), ago = (n) => iso(new Date(Date.now() - n * 864e5));
const mine = (cols, extra = '') => sql(`select ${cols} from public.dj_bookings where owner_user_id = '${uid}' and deleted_at is null ${extra} order by event_date, event_name`);
const contacts = () => sql(`select id, kind, display_name, org_id, company, venue_type, rooms, contact_function, email from public.dj_contacts where owner_user_id = '${uid}' and deleted_at is null order by kind, display_name`);

try {
  const u = await auth('POST', 'users', { email: EMAIL, password: PW, email_confirm: true }); uid = u.id; if (!uid) throw new Error('could not create the test login: ' + JSON.stringify(u).slice(0, 200));
  actor = (await sql(`insert into public.actors (kind, display_name, user_id, public_profile) values ('person', 'E2E Test DJ ${TAG}', '${uid}', false) returning id`))[0].id;
  elsRooms = (await sql(`select rooms from public.venues where id = public.resolve_venue_name('Elsewhere')`))[0].rooms; // our real venue: put back at the end
  // Gigs the way an early import left them: names only, nothing linked.
  const G = [['Loft Night', 'Elsewhere Loft', 'Ari Test', 'Elsewhere', 200, 'dj_set', '22:00', '00:00', 100], ['Chat Night', 'Elsewhere Chatroom', 'Ari Test', 'Elsewhere', 0, 'dj_set', null, null, 90],
    ['Garden Party', 'Elsewhere', null, 'Sock Hop Test', 0, 'dj_set', null, null, 80], ['Sock Hop Test', 'Sock Hop Test', null, 'Sock Hop Test', 0, 'dj_set', null, null, 70],
    ['Noon Thing', 'Plum Room Test', null, 'Earthly Things Test', 130, 'dj_set', '12:00', '01:00', 60], ['Plum Two', 'Plum Room Test', null, 'Earthy Things Test', 0, 'dj_set', null, null, 50]];
  await sql(G.map(([e, v, p, c, f, k, a, z, d]) => `insert into public.dj_bookings (owner_user_id, status, source, engagement, event_date, event_name, venue_name, promoter_name, promoter_company, fee, set_start, set_end, external_ref) values ('${uid}','played','import','${k}','${ago(d)}','${e}','${v}',${p ? `'${p}'` : 'null'},'${c}',${f},${a ? `'${a}'` : 'null'},${z ? `'${z}'` : 'null'},'imp:e2e-${TAG}-${d}');`).join('\n'));

  browser = await chromium.launch({ channel: 'msedge', headless: true });
  const page = await (await browser.newContext({ viewport: { width: 1280, height: 950 }, timezoneId: 'America/New_York' })).newPage(), errs = [];
  page.setDefaultTimeout(8000);
  page.on('pageerror', (e) => errs.push(e.message)); page.on('console', (m) => { if (m.type() === 'error' && !/favicon|status of 40[46]/.test(m.text())) errs.push(m.text()); }); page.on('dialog', (d) => d.accept());
  const shot = async (n) => { if (SHOTS) await page.screenshot({ path: path.join(SHOTS, n + '.png'), fullPage: true }); };
  const toast = (t) => page.locator('#toast', { hasText: t }).waitFor({ timeout: 20000 }), tab = async (t) => { await page.click(`#tabs [data-tab="${t}"]`); await page.waitForTimeout(150); };
  const reason = async (c, note) => { await page.selectOption('#r_code', c); if (note) await page.fill('#r_note', note); await page.click('#rOk'); };

  await page.goto(URL0); await page.fill('#siEmail', EMAIL); await page.fill('#siPass', PW); await page.click('#siGo');
  await page.locator('#stats .stat').first().waitFor({ timeout: 25000 });
  ok(/thing/.test(await page.locator('#needs').innerText()), 'home: says there are things to tidy'); await shot('01-home');

  // ---- To tidy
  await page.click('[data-tidygo]'); await page.locator('#tdLink').waitFor(); await page.waitForFunction(() => [...document.querySelectorAll('#ctTidy .mrow')].some((r) => /stage: Loft/.test(r.innerText)), null, { timeout: 15000 });
  const row = (name, sec) => page.locator(`#ctTidy details[data-md="${sec}"] .mrow`, { has: page.locator(`b:text-is("${name}")`) });
  ok(/stage: Loft/.test(await row('Elsewhere Loft', 'venues').innerText()), 'tidy: "Elsewhere Loft" reads as Elsewhere, stage Loft');
  ok(/check: a venue/.test((await row('Sock Hop Test', 'venues').innerText()).toLowerCase()), 'tidy: a venue named like its event is asked, not added');
  ok(/check/i.test(await row('Earthy Things Test', 'orgs').innerText()), 'tidy: two spellings of a company are asked, not merged'); await shot('02-tidy');
  await row('Sock Hop Test', 'venues').locator('select').selectOption('clear');
  await row('Earthy Things Test', 'orgs').locator('select').selectOption({ label: 'Same as “Earthly Things Test” above' });
  await page.click('#tdLink'); await toast('Linked');
  let C = await contacts(); const els = C.filter((c) => /^elsewhere/i.test(c.display_name)), ari = C.find((c) => c.display_name === 'Ari Test');
  ok(els.length === 1 && els[0].kind === 'venue', 'one Elsewhere contact, not one per stage', els.map((c) => [c.kind, c.display_name]));
  ok(['Loft', 'Chatroom'].every((r) => els[0]?.rooms.includes(r)) && els[0].venue_type === 'club', 'Elsewhere carries its stages and type', els[0]);
  ok(ari?.org_id === els[0].id && ari.company === 'Elsewhere', 'the person works at Elsewhere', ari);
  let B = await mine('event_name, venue_name, venue_room, contact_id, booker_person_id, venue_contact_id, promoter_name, promoter_company, city'); const by = (n) => B.find((b) => b.event_name === n);
  ok(by('Chat Night').venue_name === 'Elsewhere Chatroom' && by('Chat Night').venue_room === 'Chatroom' && by('Chat Night').venue_contact_id === els[0].id && by('Chat Night').contact_id === els[0].id && by('Chat Night').booker_person_id === ari.id, 'gig: Elsewhere booked it, Ari there, stage Chatroom', by('Chat Night'));
  ok(by('Sock Hop Test').venue_name === null && by('Sock Hop Test').contact_id === by('Garden Party').contact_id, 'collective is the booker, cleared as a venue', by('Sock Hop Test'));
  ok(by('Noon Thing').contact_id === by('Plum Two').contact_id && C.filter((c) => /Things Test/.test(c.display_name)).length === 1, 'the second spelling joined the first');
  // $0 gigs and the 13 hour set
  await page.locator('[data-zall]').waitFor(); ok(await page.locator('[data-z]').count() === 4, 'tidy: four $0 gigs to explain', await page.locator('[data-z]').count());
  const zero = (n) => page.locator('#ctTidy label.trow', { hasText: new RegExp('^[ ]*' + n) }).locator('input');
  await zero('Garden Party').check(); await zero('Sock Hop Test').check(); await page.click('[data-zgo="comp"]'); await reason('own_event'); await toast('Done');
  await page.waitForFunction(() => document.querySelectorAll('[data-z]').length === 2); await zero('Plum Two').check(); await page.click('[data-zgo="missing"]'); await page.waitForFunction(() => document.querySelectorAll('[data-z]').length === 1);
  await page.click('[data-hoursok]'); await page.waitForFunction(() => !document.querySelector('[data-hoursok]'));
  B = await mine('event_name, fee, no_fee, no_fee_reason, set_hours');
  ok(by('Sock Hop Test').no_fee && by('Sock Hop Test').no_fee_reason === 'own_event' && by('Garden Party').no_fee, 'comp saved with its reason'); ok(by('Plum Two').fee === null && !by('Plum Two').no_fee, 'missing pay is blank, not $0', by('Plum Two')); ok(Number(by('Noon Thing').set_hours) === 13, '"that\'s right" keeps the hours');

  // ---- import: the page's own template, plus our rows
  await tab('import'); const D = await import('../assets/dj-bookings.js'), H = D.IMPORT_TEMPLATE[0];
  const mk = (o) => H.map((h) => o[h] ?? ''), csv = (rows) => [H, ...rows].map((r) => r.map((c) => `"${c}"`).join(',')).join('\n');
  const paste = async (rows) => { await page.fill('#impPaste', csv(rows)); await page.click('#impRead'); await page.locator('#impGo').waitFor(); await page.waitForTimeout(1200); };
  const r1 = mk({ Date: ago(40), Event: 'Radio Hour', Type: 'Radio show', Venue: 'Tower Radio Test', 'Venue type': 'Radio station', Company: 'Tower Radio Test', 'Payment type': 'Free gig', Hours: '1', Status: 'Played' });
  const r2 = mk({ Date: ago(30), Event: 'Zone Night', Type: 'DJ set', Venue: 'Elsewhere', Stage: 'Zone 1', Company: 'Elsewhere', Promoter: 'Ari Test', 'Payment type': 'Flat fee', 'Set total': '400', DJs: '2', Hours: '2', Paid: '200', 'Paid on': ago(20), Status: 'Played' });
  const r3 = mk({ Date: ago(25), Event: 'Bar Night', Type: 'DJ set', Venue: 'Corner Pub Test', 'Venue type': 'Bar', Company: 'Corner Pub Test', Promoter: 'Bo Test', Email: 'bo@example.com', Fee: '150', 'Payment type': '% of bar', Percent: '10', Status: 'Played' });
  const r4 = mk({ Date: ago(100), Event: 'Loft Night', Type: 'DJ set', Venue: 'Elsewhere', Stage: 'Loft', City: 'Brooklyn', Fee: '999', 'Payment type': 'Flat fee', Hours: '3', Paid: '200', 'Paid on': ago(90) });
  await paste([r1, r2, r3, r4]);
  ok(/3 ready to import/.test((await page.locator('#impPreview').innerText()).replace(/\s+/g, ' ')), 'import: three new'); ok(/Fill in 1 gig/.test(await page.locator('#impPreview').innerText()), 'import: and one to fill in'); await shot('03-import');
  await page.click('#impGo'); await page.locator('#impMsg.ok').waitFor({ timeout: 25000 });
  C = await contacts(); B = await mine('id, event_name, event_date::text, engagement, venue_name, venue_room, venue_contact_id, contact_id, booker_person_id, fee, pay_type, pay_percent, set_total, dj_count, set_hours, no_fee');
  const zn = by('Zone Night'), bn = by('Bar Night'), rh = by('Radio Hour'), ln = by('Loft Night'), pub = C.filter((c) => c.display_name === 'Corner Pub Test');
  ok(pub.length === 1 && pub[0].kind === 'venue' && pub[0].venue_type === 'bar' && bn.venue_contact_id === pub[0].id && bn.contact_id === pub[0].id, 'BUG FIXED: an imported venue lands in Contacts, once', pub);
  ok(C.find((c) => c.display_name === 'Bo Test')?.org_id === pub[0].id, 'the person from the sheet works there');
  ok(zn.venue_room === 'Zone One' && zn.venue_name === 'Elsewhere Zone One' && Number(zn.fee) === 200 && Number(zn.set_hours) === 2, '"Zone 1" files as Zone One; $400 / 2 DJs = $200', zn);
  ok(bn.pay_type === 'percent_bar' && Number(bn.pay_percent) === 10, '10% of bar'); ok(rh.engagement === 'radio' && rh.no_fee && C.find((c) => c.id === rh.venue_contact_id)?.venue_type === 'radio', 'radio show, comp', rh);
  const P = await sql(`select b.event_name, p.amount, p.paid_on::text from public.dj_booking_payments p join public.dj_bookings b on b.id = p.booking_id where p.owner_user_id = '${uid}' order by 1`);
  ok(P.length === 2 && P.find((p) => p.event_name === 'Zone Night')?.paid_on === ago(20) && P.find((p) => p.event_name === 'Loft Night')?.paid_on === ago(90), 'payment dates come from the sheet', P);
  ok(Number(ln.fee) === 200 && Number(ln.set_hours) === 3 && ln.pay_type === 'flat', 'fill-in: blanks filled, the $200 fee not overwritten by 999', ln);
  await paste([r1, r2, r3, r4]); const again = await page.locator('#impPreview').innerText(); ok(/^0 ready/.test(again.trim()) && !/Fill in \d/.test(again), 'the same sheet again does nothing', again.slice(0, 700));

  // ---- a booking by hand
  await page.click('#newBk'); await page.locator('#modal:not(.hidden)').waitFor();
  await page.fill('#f_event_date', ago(10)); await page.fill('#f_event_name', 'Hand Made');
  await page.fill('#bkVenue input', 'elsew'); await page.locator('#bkVenue .opt', { hasText: 'Elsewhere' }).first().click(); ok(await page.locator('#rowStage').isVisible(), 'a venue shows its stage box'); await page.fill('#f_venue_room', 'Patio Test');
  await page.fill('#bkContact input', 'ari t'); await page.locator('#bkContact .opt', { hasText: 'Ari Test' }).first().click();
  ok(/Elsewhere/.test(await page.locator('#bkContact').innerText()) && (await page.locator('#bkWho option:checked').innerText()).startsWith('Ari Test'), 'picking Ari fills "Elsewhere" and "who there: Ari"');
  await page.selectOption('#f_pay_type', 'flat'); await page.fill('#f_set_total', '300'); await page.fill('#f_dj_count', '3'); await page.fill('#f_set_hours', '1:30');
  ok(await page.inputValue('#f_fee') === '100' && /\$66\.67 an hour/.test(await page.locator('#payLine').innerText()), 'pay per hour: 300 / 3 DJs / 1.5 h = $66.67', await page.locator('#payLine').innerText()); await shot('04-booking');
  await page.click('#mSave'); await page.locator('#modal').waitFor({ state: 'hidden' });
  C = await contacts(); B = await mine('*'); ok(by('Hand Made').venue_name === 'Elsewhere Patio Test' && by('Hand Made').promoter_name === 'Ari Test' && by('Hand Made').promoter_company === 'Elsewhere', 'saved with both names', by('Hand Made').venue_name); ok(C.find((c) => c.id === els[0].id).rooms.includes('Patio Test'), 'the new stage was added to Elsewhere');
  const backEnd = async () => (await sql(`select rooms from public.venues where id = public.resolve_venue_name('Elsewhere')`))[0].rooms; const asks = async () => (await sql(`select a.room, a.status, (select count(*)::int from public.notifications n where n.kind = 'stage_approval' and n.from_user_id = a.added_by and n.status = 'unread' and n.body ilike '%' || a.room || '%') bells from public.venue_room_adds a where a.added_by = '${uid}' and a.venue_id = public.resolve_venue_name('Elsewhere')`));
  let ask = await asks(); ok(JSON.stringify(await backEnd()) === JSON.stringify(elsRooms) && ask.length === 1 && ask[0].room === 'Patio Test' && ask[0].status === 'pending' && ask[0].bells > 0, 'the back end’s Elsewhere is untouched: the stage waits for approval, with a bell', [await backEnd(), ask]);

  // ---- contact page: people + stages
  await tab('contacts'); if (await page.locator('[data-ctv="list"]').count()) await page.click('[data-ctv="list"]'); await shot('05-contacts');
  await page.locator('#ctList .item', { hasText: 'Stages: ' }).filter({ hasText: 'Elsewhere' }).first().click(); await page.locator('#cStages').waitFor();
  const rooms = page.locator('#cRooms input'); for (let i = 0; i < await rooms.count(); i++) if (await rooms.nth(i).inputValue() === 'Patio Test') await rooms.nth(i).fill('Backyard Test');
  await page.fill('#cpName', 'Cal Test'); await page.selectOption('#cpFn', 'sound'); await page.click('#cpAdd'); await shot('06-company'); await page.click('#cSave'); await toast('Contact saved'); await page.locator('#cModal').waitFor({ state: 'hidden' });
  C = await contacts(); B = await mine('*'); ok(by('Hand Made').venue_name === 'Elsewhere Backyard Test', 'renaming a stage renames it on its gigs', by('Hand Made').venue_name);
  ask = await asks(); ok(ask.length === 1 && ask[0].room === 'Backyard Test' && ask[0].status === 'pending' && JSON.stringify(await backEnd()) === JSON.stringify(elsRooms), 'the rename changes what is waiting, still not our venue', ask);
  // the decision itself, thrown away each time so the real Elsewhere never changes
  const as = (who) => `select set_config('request.jwt.claims', json_build_object('sub', ${who}, 'role', 'authenticated')::text, true); set local role authenticated;`, owner = "(select id from public.profiles where is_owner)";
  const decide = (yes, name) => sql(`begin; ${as(owner)} select public.decide_venue_room(public.resolve_venue_name('Elsewhere'), 'Backyard Test', ${yes}, ${name}); reset role; ${as(`'${uid}'`)} select v.rooms from public.dj_public_venues(p_names => array['Elsewhere']) v; rollback;`);
  const yes = (await decide(true, "'The Backyard Test'"))[0].rooms, no = (await decide(false, 'null'))[0].rooms;
  ok(yes.includes('The Backyard Test') && elsRooms.every((r) => yes.includes(r)) && JSON.stringify(no) === JSON.stringify(elsRooms), 'approved: every artist is offered it, spelling fixed; declined: nobody is', [yes, no]);
  const refused = await sql(`begin; ${as(`'${uid}'`)} select public.decide_venue_room(public.resolve_venue_name('Elsewhere'), 'Backyard Test', true); rollback;`).then(() => '', (e) => e.message); ok(/Only the team/.test(refused), 'an artist cannot approve their own stage', refused);
  const peek = await sql(`begin; ${as(`'${uid}'`)} select count(*)::int n from public.venue_room_adds; rollback;`); ok(peek[0].n === 0, 'nor read what is waiting', peek);
  const cal = C.find((c) => c.display_name === 'Cal Test'); ok(cal?.org_id === els[0].id && cal.contact_function === 'sound', 'second person at Elsewhere, doing sound', cal);

  // ---- 307: one person at several venues, role boxes, merge
  const openC = async (n) => { await tab('contacts'); if (await page.locator('[data-ctv="list"]').count()) await page.click('[data-ctv="list"]'); await page.fill('#ctSearch', n); await page.locator('#ctList .item', { has: page.locator('.t', { hasText: new RegExp(`^\\s*${n}\\s*(·|$)`) }) }).first().click(); await page.locator('#cModal:not(.hidden)').waitFor(); await page.waitForFunction(() => document.activeElement?.id === 'c_display_name'); };
  const boxes = () => page.locator('#c_roles input').evaluateAll((l) => l.map((i) => i.value)), links = () => sql(`select v.display_name v, c.display_name c, l.contact_function f from public.dj_venue_contacts l join public.dj_contacts v on v.id = l.venue_contact_id join public.dj_contacts c on c.id = l.contact_id where l.owner_user_id = '${uid}' order by 1, 2`);
  await openC('Ari Test'); let bx = await boxes(); ok(bx.includes('vendor') && !bx.includes('my collective') && !bx.includes('venue'), 'roles: a person gets a person’s boxes', bx);
  await page.fill('#cvName', 'Corner Pub Test'); await page.selectOption('#cvFn', 'vendors'); await page.click('#cvAdd'); await page.fill('#cvName', 'Second Room Test'); await shot('10-person');
  await page.click('#cSave'); await toast('Contact saved'); await page.locator('#cModal').waitFor({ state: 'hidden' });
  let L = await links(); ok(L.length === 2 && L.find((l) => l.v === 'Corner Pub Test')?.f === 'vendors' && L.find((l) => l.v === 'Second Room Test'), 'one person at three venues: main one plus two, a new one created', L);
  C = await contacts(); ok(C.find((c) => c.display_name === 'Ari Test').org_id === els[0].id, 'the main place is unchanged');
  await openC('Corner Pub Test'); ok(/Ari Test/.test(await page.locator('#cPeopleRows').innerText()) && /Vendor coordinator/.test(await page.locator('#cPeopleRows').innerText()), 'the venue lists them, with the job'); bx = await boxes(); ok(bx.join() === 'promoter,customer', 'roles: a venue gets a venue’s boxes', bx);
  await page.fill('#cpName', 'Sock Hop Test'); await page.click('#cpAdd'); await page.click('#cSave'); await toast('Contact saved'); await page.locator('#cModal').waitFor({ state: 'hidden' });
  await openC('Second Room Test'); await page.fill('#cpName', 'Sock Hop Test'); await page.click('#cpAdd'); await page.click('#cSave'); await toast('Contact saved'); await page.locator('#cModal').waitFor({ state: 'hidden' });
  L = await links(); C = await contacts(); ok(L.filter((l) => l.c === 'Sock Hop Test').length === 2 && C.filter((c) => c.display_name === 'Sock Hop Test').length === 1, 'a collective tied to two venues, still one contact', L);
  await page.click('#newBk'); await page.fill('#bkVenue input', 'corner pub'); await page.locator('#bkVenue .opt', { hasText: 'Corner Pub Test' }).first().click(); ok(/Sock Hop Test/.test(await page.locator('#bkVenueIs').innerText()), 'booking: the venue offers the people tied to it'); await page.locator('#modal [data-close="modal"]').first().click();
  // the public venue list, in the boxes where a venue is typed: facts only, no people
  await page.click('#ctNew').catch(() => {}); if (!(await page.locator('#cModal:not(.hidden)').count())) { await tab('contacts'); await page.click('#ctNew'); } await page.waitForFunction(() => document.activeElement?.id === 'c_display_name');
  await page.fill('#c_display_name', 'Dee Test'); const pubR = page.waitForResponse((r) => /dj_public_venues/.test(r.url()) && /Knockdown/.test(r.request().postData() || '')); await page.locator('#c_company').pressSequentially('Knockdown Center'); const seen = await (await pubR).json(); await page.locator('#cCoHint', { hasText: 'adds the venue Knockdown Center' }).waitFor();
  ok(seen.length && !Object.keys(seen[0]).some((k) => /contact|note|email/.test(k)), 'venue list: public facts only, never a contact', Object.keys(seen[0] || {}));
  await page.locator('#cvName').pressSequentially('Signa'); await page.locator('#venList option[value="Signal"]').waitFor({ state: 'attached' }); await page.fill('#cvName', 'Signal'); await page.click('#cvAdd'); await shot('12-venue-list'); await page.click('#cSave'); await toast('Contact added');
  C = await contacts(); const kdc = C.find((c) => c.display_name === 'Knockdown Center'), sig = C.filter((c) => c.display_name === 'Signal'); L = await links();
  ok(kdc?.kind === 'venue' && kdc.rooms.includes('Ruins') && C.find((c) => c.display_name === 'Dee Test').org_id === kdc.id && sig.length === 1 && sig[0].kind === 'venue' && L.some((l) => l.v === 'Signal' && l.c === 'Dee Test'), 'picked from the list: a venue with its stages, and Dee is their own contact there', [kdc, sig]);
  ok(!C.some((c) => /Gavin|Sara/.test(c.display_name)), 'nobody from Come With’s contacts came along');
  // a stage saved as its own venue, and a person entered twice
  await sql(`with v as (insert into public.dj_contacts (owner_user_id, kind, display_name, roles, email) values ('${uid}', 'venue', 'Elsewhere Balcony', '{venue}', 'balcony@example.com') returning id), p as (insert into public.dj_contacts (owner_user_id, kind, display_name, phone, roles) values ('${uid}', 'person', 'Bo Tester', '555-010-0199', '{artist}') returning id)
    insert into public.dj_bookings (owner_user_id, status, source, engagement, event_date, event_name, venue_name, venue_contact_id, contact_id) select '${uid}', 'played', 'manual', 'dj_set', '${ago(400)}', 'Balcony Night', 'Elsewhere Balcony', v.id, p.id from v, p`);
  await sql(`insert into public.dj_booking_people (owner_user_id, booking_id, contact_id, role) select '${uid}', b.id, c.id, 'promoter' from public.dj_bookings b, public.dj_contacts c where b.owner_user_id = '${uid}' and c.owner_user_id = '${uid}' and b.event_name = 'Balcony Night' and c.display_name in ('Bo Test', 'Bo Tester')`);
  await page.reload(); await page.locator('#stats .stat').first().waitFor({ timeout: 25000 }); await tab('contacts'); await page.click('[data-ctv="tidy"]');
  const dupe = page.locator('#ctTidy .trow', { hasText: 'Elsewhere Balcony' }); ok(/a stage of the other/.test(await dupe.innerText()), 'tidy: "Elsewhere Balcony" is asked about'); await dupe.locator('[data-dupe]').click();
  ok(await page.inputValue('#g_room') === 'Balcony' && /into Elsewhere/.test(await page.locator('#gGo').innerText()), 'merge: keeps Elsewhere, offers Balcony as the stage'); await shot('11-merge'); await page.click('#gGo'); await toast('Merged into Elsewhere');
  C = await contacts(); B = await mine('*'); const el2 = C.find((c) => c.id === els[0].id); ok(el2.rooms.includes('Balcony') && el2.email === 'balcony@example.com' && !C.some((c) => c.display_name === 'Elsewhere Balcony'), 'merge: stage added, blank email filled, the old one gone', el2);
  ok(by('Balcony Night').venue_contact_id === els[0].id && by('Balcony Night').venue_room === 'Balcony' && by('Balcony Night').venue_name === 'Elsewhere Balcony', 'merge: its gig moved and still says Elsewhere Balcony', by('Balcony Night').venue_name);
  await openC('Bo Tester'); await page.click('#cMerge'); await page.selectOption('#g_other', { label: await page.locator('#g_other option', { hasText: 'Bo Test ·' }).first().innerText() }); await page.locator('#gBody label', { hasText: 'Bo Test ·' }).locator('input').check(); await page.click('#gGo'); await toast('Merged into Bo Test');
  C = await contacts(); B = await mine('*'); const bo = C.filter((c) => /^Bo Test/.test(c.display_name)), tags = await sql(`select contact_id from public.dj_booking_people where owner_user_id = '${uid}'`);
  ok(bo.length === 1 && bo[0].email === 'bo@example.com' && by('Balcony Night').contact_id === bo[0].id && by('Balcony Night').promoter_name === 'Bo Test' && tags.length === 1 && tags[0].contact_id === bo[0].id, 'merge people: one Bo, gig and tag follow, no double tag', [bo, tags]);
  const bad = await page.evaluate(async ([a, b]) => { const k = Object.keys(localStorage).find((x) => /auth-token/.test(x)), tk = JSON.parse(localStorage[k]).access_token, src = document.documentElement.innerHTML; const url = src.match(/https:[/][/][a-z0-9]+[.]supabase[.]co/)[0], key = src.match(/sb_publishable_[A-Za-z0-9_-]+/)?.[0] || src.match(/eyJ[A-Za-z0-9._-]{60,}/)[0]; const r = await fetch(url + '/rest/v1/rpc/dj_merge_contacts', { method: 'POST', headers: { apikey: key, Authorization: 'Bearer ' + tk, 'Content-Type': 'application/json' }, body: JSON.stringify({ p_keep: a, p_drop: b }) }); return [r.status, await r.text()]; }, [bo[0].id, els[0].id]);
  for (let i = errs.length - 1; i >= 0; i--) if (/status of 400/.test(errs[i])) errs.splice(i, 1); // that refusal is the point
  ok(bad[0] === 400 && /One is a person/.test(bad[1]), 'merge: a person and a venue are refused', bad);
  await sql(`delete from public.dj_bookings where owner_user_id = '${uid}' and event_name = 'Balcony Night'`); await page.reload(); await page.locator('#stats .stat').first().waitFor({ timeout: 25000 });

  // ---- graph
  await tab('bookings'); const total = async () => (await page.locator('#bkChart .tn').allInnerTexts()).reduce((t, n) => t + +n, 0);
  ok(await total() === 10, 'graph: ten shows', await total()); ok(await page.locator('#bkLeg .lg').count() === 3, 'graph: DJ sets, radio, other'); await shot('07-graph');
  await page.selectOption('#bkEng', 'radio'); ok(await total() === 1 && await page.locator('#bkList .srow').count() === 1, 'graph follows the type filter'); await page.selectOption('#bkEng', '');
  await page.selectOption('#bkVt', 'bar'); ok(await total() === 1, 'graph follows the venue type filter'); await page.selectOption('#bkVt', '');
  await page.selectOption('#bkPay', 'comp'); ok(await total() === 3, 'comp filter', await total()); await page.selectOption('#bkPay', '');
  await page.locator('#bkChart .mo:has(.tn)').last().click(); const n1 = +(await page.locator('#bkChart .mo.on .tn').innerText()); ok(await page.locator('#bkList .srow').count() === n1, 'click a month: the list shows that month', n1); await page.click('[data-showall]');

  // ---- money
  await tab('money'); await page.selectOption('#mPreset', 'all'); const tile = (await page.locator('#tiles .tile', { hasText: /pay per hour/i }).innerText()).replace(/\s+/g, ' ');
  // Loft 200/3h, Noon 130/13h, Zone 200/2h, Hand 100/1.5h = 630 / 19.5h; Bar Night has no hours
  ok(/\$32\.31/.test(tile) && /over 4 of 5 paid gigs/.test(tile), 'money: pay per hour with its coverage', tile); await shot('08-money');

  // ---- export: every screen hands over what it shows
  const dl = async (go) => { const [d] = await Promise.all([page.waitForEvent('download', { timeout: 20000 }), go()]); return { name: d.suggestedFilename(), text: fs.readFileSync(await d.path(), 'utf8'), buf: fs.readFileSync(await d.path()) }; };
  const fmt = (f) => page.check(`#xFmts input[value="${f}"]`), lines = (t) => t.trim().split('\r\n').length - 1, closeX = () => page.click('[data-close="xModal"]');
  await tab('bookings'); await page.selectOption('#bkEng', 'radio'); await page.click('#bkExp'); await fmt('csv'); let f1 = await dl(() => page.click('#xGo')); ok(/^bookings-.*csv$/.test(f1.name) && lines(f1.text) === 1, 'export: bookings follow the filter', [f1.name, lines(f1.text)]); await closeX(); await page.selectOption('#bkEng', '');
  await page.click('#bkExp'); await shot('20-export'); f1 = await dl(() => page.click('#xGo')); ok(/xlsx$/.test(f1.name) && f1.buf.slice(0, 2).toString() === 'PK', 'export: Excel is a real workbook', f1.name); await closeX();
  await tab('contacts'); await page.fill('#ctSearch', 'Bo Test'); await page.click('#ctExp'); await fmt('csv'); f1 = await dl(() => page.click('#xGo')); ok(lines(f1.text) === 1 && /bo@example\.com/.test(f1.text), 'export: contacts follow the search', f1.text.slice(0, 200)); await fmt('vcf'); f1 = await dl(() => page.click('#xGo')); ok(/BEGIN:VCARD[\s\S]*FN:Bo Test/.test(f1.text), 'export: contact card'); await closeX();
  await tab('calendar'); await page.click('#calExp'); await page.check('#xChoice input[value="month"]'); ok(await page.isChecked('#xFmts input[value="ics"]'), 'calendar starts on the calendar file'); await closeX();
  await tab('money'); await page.selectOption('#mPreset', 'all'); await page.click('#expOpen'); await fmt('csv'); await page.uncheck('[data-xl="payments"] [data-xlist]').catch(() => {}); await page.uncheck('[data-xl="invoices"] [data-xlist]').catch(() => {}); await page.uncheck('[data-xl="costs"] [data-xlist]').catch(() => {});
  f1 = await dl(() => page.click('#xGo')); ok(/^gigs-/.test(f1.name) && /Loft Night/.test(f1.text), 'export: money', f1.name); await closeX();
  await tab('bookings'); await page.locator('#bkList .srow', { hasText: 'Loft Night' }).locator('.t').click(); await page.click('#mExp'); await shot('21-export-booking');
  const [pr] = await Promise.all([page.waitForEvent('popup'), (async () => { await fmt('pdf'); await page.click('#xGo'); })()]); await pr.locator('h1').waitFor(); ok(/Loft Night/.test(await pr.locator('h1').innerText()) && /Elsewhere Loft/.test(await pr.locator('body').innerText()), 'export: one booking as a page to print'); if (SHOTS) await pr.screenshot({ path: path.join(SHOTS, '22-print.png') }); await pr.close(); await closeX();
  // ---- email: asked once, opens their own mail filled in (the mail sites are faked: nothing leaves this machine)
  await page.context().route(/mail\.google\.com|outlook\.|mail\.yahoo\.com/, (r) => r.fulfill({ contentType: 'text/html', body: '<h1>mail</h1>' }));
  const popMail = async (go) => { const [w] = await Promise.all([page.waitForEvent('popup'), go()]); await w.waitForURL(/mail|outlook/); const u = new URL(w.url()); await w.close(); return u; };
  await sql(`update public.dj_contacts set email = 'ari@example.com' where owner_user_id = '${uid}' and display_name = 'Ari Test'`); await page.waitForTimeout(2500); await page.click('[data-close="modal"]'); await page.reload(); await page.locator('#stats .stat').first().waitFor({ timeout: 25000 }); await tab('bookings');
  await page.locator('#bkList .srow', { hasText: 'Loft Night' }).locator('.t').click(); await page.click('#mMail'); await page.locator('#eModal:not(.hidden)').waitFor(); await shot('23-which-mail'); await page.check('#eForm input[value="gmail"]');
  let u1 = await popMail(() => page.click('#eGo')); ok(u1.host === 'mail.google.com' && u1.searchParams.get('to') === 'ari@example.com' && /^Loft Night · /.test(u1.searchParams.get('su')) && /^Hi Ari,/.test(u1.searchParams.get('body')), 'email: first ✉ asks, then opens Gmail to the person who booked it', u1.href);
  let ea = null; for (let i = 0; i < 8 && ea !== 'gmail'; i++) { if (i) await page.waitForTimeout(700); ea = (await sql(`select email_app from public.dj_settings where owner_user_id = '${uid}'`))[0].email_app; } ok(ea === 'gmail', 'email: the choice is saved', ea);
  u1 = await popMail(() => page.click('#mMail')); ok(u1.host === 'mail.google.com', 'email: not asked again'); await page.click('[data-close="modal"]');
  await tab('contacts'); await page.fill('#ctSearch', 'Ari Test'); u1 = await popMail(() => page.locator('#ctList [data-mailc]').first().click()); ok(u1.searchParams.get('to') === 'ari@example.com' && await page.locator('#cModal').isHidden(), 'email: from the contact list, without opening the contact'); await shot('24-contacts-mail');
  await tab('settings'); await page.click('[data-stab="email"]'); await page.check('#mailForm input[value="outlook"]'); u1 = await popMail(() => page.click('#mailTry')); ok(u1.host === 'outlook.live.com' && u1.searchParams.get('to') === EMAIL, 'settings: try it uses what is ticked'); await page.click('#mailSave'); await page.locator('#mailMsg', { hasText: 'Saved' }).waitFor(); await shot('25-settings-mail');
  // an invoice from their own mail: PDF downloads, link works, draft becomes sent, and our server mailed nobody
  await tab('money'); await page.click('#invNew'); await page.fill('#i_bill_to_name', 'Ari Test'); await page.fill('#i_bill_to_email', 'ari@example.com'); await page.locator('#iLines input[data-f="unit_price"]').fill('150'); f1 = await dl(() => page.click('#iDl')); ok(/^Invoice .*pdf$/.test(f1.name) && f1.buf.slice(0, 4).toString() === '%PDF', 'invoice: PDF downloads', f1.name);
  ok((await sql(`select status from public.dj_invoices where owner_user_id = '${uid}'`))[0].status === 'draft', 'invoice: downloading leaves it a draft'); await page.click('#iSend'); await shot('26-invoice-own-mail');
  const pd = page.waitForEvent('download', { timeout: 20000 }); u1 = await popMail(() => page.click('#iSendOwn')); await pd; const iv = (await sql(`select status, sent_to, public_token, (select count(*)::int from public.dj_invoice_sends s where s.invoice_id = i.id) n from public.dj_invoices i where owner_user_id = '${uid}'`))[0];
  ok(u1.host === 'outlook.live.com' && u1.searchParams.get('to') === 'ari@example.com' && u1.searchParams.get('body').includes(iv.public_token) && /\$150/.test(u1.searchParams.get('body')) && iv.status === 'sent' && iv.n === 0, 'invoice: opens in their own mail with the link, marked sent, nothing sent by us', [u1.href, iv]);
  await tab('settings'); await page.click('[data-stab="account"]'); await page.click('#allExp'); f1 = await dl(() => page.click('#xGo')); ok(/^everything-.*xlsx$/.test(f1.name), 'download everything', [f1.name, await page.locator('#xMsg').innerText()]); await closeX();

  // ---- phone width, then an old tab
  await page.setViewportSize({ width: 390, height: 844 }); for (const t of ['bookings', 'contacts', 'money', 'calendar', 'notes']) { await tab(t); const w = await page.evaluate(() => document.documentElement.scrollWidth); const wide = w <= 392 ? w : await page.evaluate(() => [document.documentElement.scrollWidth, ...[...document.querySelectorAll('section:not(.hidden) *')].filter((e) => e.offsetParent && e.getBoundingClientRect().right > 392 && !e.closest('table')).slice(0, 6).map((e) => `${e.tagName}#${e.id}.${e.className} ${Math.round(e.getBoundingClientRect().right)}`)]); ok(w <= 392, `phone: ${t} fits`, wide); } await tab('bookings'); await shot('09-phone');
  ok(await page.evaluate(() => { const c = document.getElementById('bkShows').getBoundingClientRect(); return [...document.querySelectorAll('#bkChart .ml')].every((e) => e.getBoundingClientRect().left >= c.left); }), 'phone: every month stays inside the graph'); await page.setViewportSize({ width: 1280, height: 950 });
  if (!LIVE) { ok(await page.locator('#stale').isHidden(), 'current page: no refresh bar'); etag = '"v2"'; await tab('import'); await paste([mk({ Date: ago(5), Event: 'Late One', Venue: 'X Test' })]); await page.click('#impGo'); await page.locator('#stale:not(.hidden)').waitFor({ timeout: 8000 }); ok(/out of date/.test(await page.locator('#impMsg').innerText()) && !(await mine('id', `and event_name = 'Late One'`)).length, 'an old tab refuses to import and asks for a refresh'); }
  // ---- info icons (311): one per field, they explain and never touch the field
  await tab('bookings'); await page.click('#newBk'); await page.locator('#modal').waitFor(); const icons = await page.locator('.inf').count(); ok(icons >= 45, 'info icons are in place', icons);
  const tip = page.locator('label:has(#f_fee) .inf'), pay = await page.inputValue('#f_pay_type'); await page.locator('label:has(#f_pay_type) .inf').click(); ok(/Free gig/.test(await page.locator('#infPop').innerText()) && await page.inputValue('#f_pay_type') === pay && await page.evaluate(() => document.activeElement?.id !== 'f_pay_type'), 'an icon explains, and leaves its field alone');
  await page.keyboard.press('Escape'); ok(!(await page.locator('#infPop').count()) && await page.locator('#modal').isVisible(), 'Escape closes the tip, not the form');
  await page.fill('#f_event_name', 'Half typed'); await tip.focus(); await page.keyboard.press('Enter'); const box = await page.locator('#infPop').boundingBox(); ok(box.x >= 0 && box.x + box.width <= 1280 && box.y >= 0, 'opens from the keyboard, inside the screen', box); await shot('14-tip');
  await page.click('#infPop [data-how]'); ok(await page.locator('#how-money').getAttribute('open') !== null && await page.locator('.hstep[open]').count() === 1, 'its link opens the map at that step'); await page.keyboard.press('Escape'); ok(await page.inputValue('#f_event_name') === 'Half typed', 'and the half-typed booking is still there'); await page.click('[data-close="modal"]');
  // ---- the process map
  await page.click('#howBtn'); ok(await page.locator('.hph').count() === 4 && await page.locator('.hnode').count() === 10 && !(await page.locator('.hstep[open]').count()), 'the map: 4 phases, 10 steps, all closed'); await shot('15-map');
  await page.click('[data-hnode="invoice"]'); await page.locator('#how-invoice li').first().waitFor(); ok(/Preview PDF/.test(await page.locator('#how-invoice').innerText()), 'a step expands into its instructions'); await shot('16-map-open');
  const lands = []; for (const [step, seen] of [['profile', '#pName'], ['import', '#impTpl'], ['contacts', '#ctSeg'], ['log', '#modal'], ['money', '#bkSearch'], ['ready', '#cal'], ['invoice', '#iModal'], ['review', '#tiles'], ['help', '#nModal']]) {
    if (!(await page.locator('#hModal').isVisible())) await page.click('#howBtn'); await page.locator(`#how-${step} summary`).click(); await page.click(`#how-${step} [data-hgo]`); await page.locator(seen).waitFor({ timeout: 6000 }).catch(() => lands.push(step)); await page.keyboard.press('Escape'); }
  ok(!lands.length, 'every step’s button opens the right screen', lands);
  await page.setViewportSize({ width: 390, height: 844 }); await page.click('#howBtn'); await shot('17-map-phone'); const wide = await page.evaluate(() => document.querySelector('#hModal .card').scrollWidth - document.querySelector('#hModal .card').clientWidth); ok(wide <= 1, 'the map fits a phone', wide); await page.keyboard.press('Escape'); await page.setViewportSize({ width: 1280, height: 950 });
  // ---- notes: what you sent, and what came of it - also a note the team logged for you
  await page.click('#logNote'); await page.fill('#n_note', 'E2E note from the artist'); await page.click('#nSave'); await toast('Sent to Come With');
  await sql(`insert into public.feedback_replies (note_id, by_team, body) select id, true, 'E2E result one' from public.feedback_log where created_by = '${uid}'; update public.feedback_log set status = 'done' where created_by = '${uid}';
    with n as (insert into public.feedback_log (created_by, type, note, page, origin, status, author_seen_at) values ('${uid}', 'bug', 'E2E logged for them', 'DJ tool: Import', 'team', 'done', now()) returning id) insert into public.feedback_replies (note_id, by_team, body) select id, true, 'E2E result two' from n;
    insert into public.feedback_log (created_by, type, note, page, origin) values ('${uid}', 'bug', 'E2E other page', 'Come With Radio', 'team')`);
  await page.reload(); await page.locator('#stats .stat').first().waitFor({ timeout: 25000 }); await tab('notes'); await page.click('[data-nf="done"]'); await page.locator('#nList .nt').nth(1).waitFor(); const nl = await page.locator('#nList').innerText();
  ok(/E2E note from the artist[\s\S]*E2E result one/.test(nl) && /E2E logged for them[\s\S]*E2E result two/.test(nl) && !/other page/.test(nl) && !/Come With at Come With/.test(nl), 'their notes and the results, whoever logged them', nl.slice(0, 300)); await shot('18-notes');
  // ---- a stage on one of our events reaches the lineup's booking (thrown away: no event is kept)
  const lv = await sql(`begin; insert into public.events (name, slug, series, type, event_date, status, venue_id, venue_room, is_public) values ('E2E stage ${TAG}', 'e2e-stage-${TAG}', 'Bookings', 'gig', current_date + 40, 'planning', public.resolve_venue_name('Elsewhere'), 'the chatroom', true);
    insert into public.event_participants (event_id, actor_id, role) select id, '${actor}', 'dj' from public.events where slug = 'e2e-stage-${TAG}';
    create temp table r as select 1 n, b.venue_name, b.venue_room, (select venue_name from public.v_public_events where name = 'E2E stage ${TAG}') site from public.dj_bookings b where b.owner_user_id = '${uid}' and b.event_name = 'E2E stage ${TAG}';
    update public.events set venue_room = 'Loft' where slug = 'e2e-stage-${TAG}'; insert into r select 2, b.venue_name, b.venue_room, (select venue_name from public.v_public_events where name = 'E2E stage ${TAG}') from public.dj_bookings b where b.owner_user_id = '${uid}' and b.event_name = 'E2E stage ${TAG}';
    select * from r order by n; rollback;`);
  ok(lv[0]?.venue_name === 'Elsewhere Chatroom' && lv[0].site === 'Elsewhere Chatroom' && lv[0].venue_room === 'Chatroom' && lv[1]?.venue_name === 'Elsewhere Loft', 'our event’s stage: on the DJ’s booking and the site, and a change follows', lv);
  ok(!errs.length, 'no page errors', errs.slice(0, 4));
} catch (e) { fail++; console.log('FAIL  stopped: ' + (e.stack || e).toString().slice(0, 900)); if (SHOTS) await browser?.contexts()[0]?.pages()[0]?.screenshot({ path: path.join(SHOTS, 'zz-fail.png'), fullPage: true }).catch(() => {}); }
finally {
  await browser?.close().catch(() => {}); server.close();
  if (actor) await sql(`delete from public.actors where id = '${actor}'`).catch((e) => console.log('CLEANUP actor: ' + e.message));
  if (uid && elsRooms) { // our suggestions and their bells; the venues themselves were never changed
    await sql(`delete from public.feedback_log where created_by = '${uid}'; delete from public.notifications where from_user_id = '${uid}'`);
    await sql(`delete from public.venue_room_adds where added_by = '${uid}'`);
    const now = (await sql(`select rooms from public.venues where id = public.resolve_venue_name('Elsewhere')`))[0].rooms; ok(JSON.stringify(now) === JSON.stringify(elsRooms), 'the real Elsewhere is exactly as it was', now);
  }
  if (uid) {
    await auth('DELETE', 'users/' + uid);
    const T = ['dj_bookings', 'dj_contacts', 'dj_venue_contacts', 'dj_booking_people', 'dj_booking_payments', 'dj_activity', 'dj_settings', 'dj_costs', 'dj_invoices'];
    const left = await sql(T.map((t) => `select '${t}' t, count(*)::int n from public.${t} where owner_user_id = '${uid}'`).join(' union all ') + ` union all select 'auth', count(*)::int from auth.users where id = '${uid}' union all select 'profile', count(*)::int from public.profiles where id = '${uid}' union all select 'actor', count(*)::int from public.actors where id = '${actor}'`);
    ok(left.every((r) => r.n === 0), 'cleaned up: nothing left behind', left.filter((r) => r.n));
  }
  console.log(`\n${pass} passed, ${fail} failed`); process.exitCode = fail ? 1 : 0;
}
