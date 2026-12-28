// The equipment rental flow end to end, on a throwaway Postgres (PGlite) and a phone-size browser. Touches nothing real.
//
//   node scripts/test_rental_flow.mjs [--shots <dir>]
//
// REAL: migrations 313 + 314, supabase/functions/rental/*.ts (all but index.ts), rental-agreement.html, sign.html, dashboard.html, equipment-list.html.
// FAKE: the tables 313 sits on (columns copied from prod 2026-12-28), Resend (emails are captured), the dashboard's Supabase client.
// Needs @electric-sql/pglite and playwright-core (looked up in the repo, then in RENTAL_TEST_DEPS), and Microsoft Edge.
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const dep = async (n) => {
  for (const base of [ROOT, process.env.RENTAL_TEST_DEPS].filter(Boolean)) {
    try { return await import(pathToFileURL(createRequire(path.join(base, 'x.js')).resolve(n)).href); } catch { /* next */ }
  }
  console.error(`${n} not found: npm i it somewhere and set RENTAL_TEST_DEPS to that folder`); process.exit(2);
};
const { PGlite } = await dep('@electric-sql/pglite');
const pw = await dep('playwright-core'); const chromium = pw.chromium || pw.default.chromium;
// Laid out the way scripts/deploy_edge_function.py ships it: the function's own files plus everything in shared.txt, side by side.
const FN = path.join(ROOT, 'supabase/functions/rental'), STAGE = fs.mkdtempSync(path.join(os.tmpdir(), 'rental-fn-'));
for (const f of fs.readdirSync(FN).filter((x) => x.endsWith('.ts'))) fs.copyFileSync(path.join(FN, f), path.join(STAGE, f));
for (const l of fs.readFileSync(path.join(FN, 'shared.txt'), 'utf8').split(/\r?\n/).filter((x) => x && !x.startsWith('#'))) fs.copyFileSync(path.join(FN, '..', l), path.join(STAGE, path.basename(l)));
fs.writeFileSync(path.join(STAGE, 'package.json'), '{"type":"module"}');
const mod = (f) => import(pathToFileURL(path.join(STAGE, f)).href);
const { handle } = await mod('handler.ts'); const M = await mod('math.ts'); const R = await mod('rental-rules.js'); const D = await mod('doc.ts');
const shots = process.argv.includes('--shots') ? process.argv[process.argv.indexOf('--shots') + 1] : null;
if (shots) fs.mkdirSync(shots, { recursive: true });

let failed = 0, n = 0;
const is = (name, ok, extra = '') => { n++; if (!ok) failed++; console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${ok || extra === '' ? '' : '  -> ' + (typeof extra === 'string' ? extra : JSON.stringify(extra))}`); };
const throws = async (f) => { try { await f(); return ''; } catch (e) { return e.message; } };

// ------------------------------------------------------------------ database
const db = new PGlite();
const OWNER = '00000000-0000-4000-8000-000000000001', JANELLE = '00000000-0000-4000-8000-000000000002';
await db.exec(`
create role anon; create role authenticated; create role service_role bypassrls;
create schema auth; grant usage on schema auth, public to anon, authenticated, service_role;
create function auth.uid() returns uuid language sql stable as $$ select nullif(current_setting('request.uid', true), '')::uuid $$;
create function gen_random_bytes(int) returns bytea language sql volatile as $$ select decode(substr(replace(gen_random_uuid()::text||gen_random_uuid()::text||gen_random_uuid()::text||gen_random_uuid()::text,'-',''),1,$1*2),'hex') $$;
alter default privileges in schema public grant all on tables to anon, authenticated, service_role;
create table profiles (id uuid primary key, email text, full_name text, role text, is_owner boolean default false, deleted_at timestamptz);
create function is_admin() returns boolean language sql stable security definer set search_path=public as $$ select coalesce((select role in ('master_admin','sub_admin') and deleted_at is null from profiles where id = auth.uid()), false) $$;
create function is_master_admin() returns boolean language sql stable security definer set search_path=public as $$ select coalesce((select role = 'master_admin' and deleted_at is null from profiles where id = auth.uid()), false) $$;
create function can_see_financials() returns boolean language sql stable security definer set search_path=public as $$ select is_master_admin() $$;
create table audit_log (id bigserial primary key, table_name text not null, row_id text not null, action text not null, actor_id uuid, old_data jsonb, new_data jsonb);
create function audit_trigger_function() returns trigger language plpgsql security definer set search_path=public as $$ begin
  insert into audit_log (table_name,row_id,action,actor_id,old_data,new_data) values (tg_table_name, coalesce(to_jsonb(new)->>'id', to_jsonb(old)->>'id'), tg_op, auth.uid(), to_jsonb(old), to_jsonb(new)); return coalesce(new, old); end $$;
create table actors (id uuid primary key default gen_random_uuid(), kind text default 'person', display_name text not null, email text, phone text, created_at timestamptz default now(), deleted_at timestamptz);
create table actor_roles (id uuid primary key default gen_random_uuid(), actor_id uuid references actors(id) on delete cascade, role text not null);
create unique index idx_actor_roles_unique on actor_roles(actor_id, role);
create table events (id uuid primary key default gen_random_uuid(), name text, event_date date, end_date date, status text, deleted_at timestamptz);
create table equipment_inventory (id uuid primary key default gen_random_uuid(), name text not null, category text, brand text, model text, serial_number text,
  daily_rate numeric, status text not null default 'available', notes text, part text, used_with text[] not null default '{}', deleted_at timestamptz);
create table agreements (id uuid primary key default gen_random_uuid(), agreement_type text not null check (agreement_type in ('events','rental')),
  status text not null default 'draft' check (status in ('draft','sent','signed','cancelled','completed')), event_date date, venue_name text,
  equipment jsonb not null default '[]', subtotal numeric not null default 0, deposit_amount numeric not null default 0, total_amount numeric not null default 0, payment_method text,
  rental_start timestamptz, rental_return timestamptz, client_signature_url text, client_signed_at timestamptz, admin_signature_url text, admin_signed_at timestamptz,
  notes text, created_by uuid references profiles(id), created_at timestamptz not null default now(), deleted_at timestamptz, actor_id uuid references actors(id), event_id uuid references events(id));
create table agreement_links (id uuid primary key default gen_random_uuid(), agreement_id uuid not null references agreements(id) on delete cascade,
  token text not null unique default encode(gen_random_bytes(24),'hex'), expires_at timestamptz not null default now() + interval '30 days', used_at timestamptz, created_at timestamptz not null default now());
create table income (id uuid primary key default gen_random_uuid(), date date not null, agreement_id uuid references agreements(id), event_id uuid, amount numeric not null, category text, payment_method text, description text,
  created_by uuid references profiles(id), actor_id uuid, external_ref text unique, ledger text not null default 'come_with', cash_source text, status text not null default 'received', settled_at timestamptz, event_na boolean not null default false);
create table equipment_usage (id uuid primary key default gen_random_uuid(), equipment_id uuid references equipment_inventory(id), agreement_id uuid, event_id uuid references events(id), returned_at timestamptz);
alter table agreements enable row level security; alter table agreement_links enable row level security;
create policy a on agreements for all using (is_admin()) with check (is_admin()); create policy l on agreement_links for all using (is_admin());
insert into profiles values ('${OWNER}','owner@example.test','Keith','master_admin',true,null), ('${JANELLE}','j@example.test','Janelle','sub_admin',false,null);
insert into equipment_inventory (serial_number,name,status,daily_rate,part) values
 ('D002','Pioneer XDJ-AZ','retired',220,null),('D003','CDJ A','retired',220,null),('D006','CDJ C','available',220,'device'),('D007','CDJ D','available',220,'device'),('D008','CDJ E','available',220,'device'),
 ('D009','CDJ F','rented',220,'device'),('D010','V10','available',null,'device'),('D001','FLX4','available',null,null),('D005','Technics','available',null,null),
 ('S003','Sub','available',null,'device'),('S005','KRK','available',null,'device'),('S007','Wave C','available',72,'device'),('S008','Wave D','available',72,'device'),('A006','Generator','available',null,null),
 (null,'Pioneer CDJ-3000 (Pair)','retired',440,null),(null,'Pioneer CDJ-3000 (Pair)','available',440,'listing'),(null,'Alpha Theta Wave 8 Speaker (Pair)','available',132,'listing'),
 (null,'Alpha Theta Wave 8 Speaker (Pair)','retired',132,null),(null,'DJ Headphones','available',28,'headphones');
insert into agreements (agreement_type,status,total_amount,subtotal) values ('rental','draft',144,144);   -- the July draft that exists in prod
insert into events (name,event_date,status) values ('NYE show','2030-12-31','planning');
insert into equipment_usage (equipment_id,event_id) select e.id, (select id from events) from equipment_inventory e where serial_number in ('D006','D007','D008','D010');`);
for (const m of ['313_rental_flow', '314_rental_tax_log_id']) await db.exec(fs.readFileSync(path.join(ROOT, `supabase/migrations/${m}.sql`), 'utf8'));

const q = async (s, a = []) => (await db.query(s, a)).rows;
const rpc = async (fn, args = {}) => {
  const k = Object.keys(args).filter((x) => args[x] !== undefined);
  const vals = k.map((x) => (args[x] && typeof args[x] === 'object' && !Array.isArray(args[x]) ? JSON.stringify(args[x]) : args[x]));
  await db.query('set role service_role');
  try { return (await db.query(`select ${fn}(${k.map((x, i) => `${x} => $${i + 1}`).join(', ')}) as r`, vals)).rows[0]?.r; } finally { await db.query('reset role'); }
};
const as = async (role, uid, sql) => {
  await db.query(`select set_config('request.uid', $1, false)`, [uid || '']); await db.query(`set role ${role}`);
  try { return (await db.query(sql)).rows; } finally { await db.query('reset role'); await db.query(`select set_config('request.uid', '', false)`); }
};

// ------------------------------------------------------------------ function
let mails = [], mailDown = false, chain = Promise.resolve();
const STAFF = { id: OWNER, name: 'Keith', is_owner: true, is_master: true };
const call = (body, staff = null) => {       // one at a time: PGlite is a single connection
  const run = () => handle(body, { rpc, staff: async () => staff, site: 'https://comewith.org', ip: '203.0.113.9', agent: 'test',
    email: async (m) => { if (mailDown) throw new Error('mail is down'); mails.push(m); } });
  const p = chain.then(run); chain = p.catch(() => {}); return p;
};
const ME = 'renter@example.test';
const base = { name: 'Sam Renter', email: ME, items: ['cdj_pair'], pickup: '2030-06-07T18:00', return: '2030-06-09T18:00' };

// ------------------------------------------------------------------ 1. rules
const show = (ref, f) => execFileSync('git', ['-C', ROOT, 'show', `${ref}:${f}`], { encoding: 'utf8', maxBuffer: 5e7 });
{
  const old = show('51d92b1', 'rental-agreement.html');
  const text = (h) => h.replace(/<input[^>]*>/g, '{X}').replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();
  const pub = [...old.matchAll(/clause-num">([\s\S]*?)<\/div>\s*<div class="clause-text">([\s\S]*?)<\/div>/g)].map((m) => text(m[2]));
  is('clauses 1, 3, 4, 5 are the published ones, word for word', pub.length === 5 && [0, 2, 3, 4].every((i) => pub[i] === D.TERMS[i][1]));
  is('clause 2 changed only where Keith changed it', pub[1].replace('a late fee of ${X} per day.', 'a late fee of half the daily rental rate for each day late (${X} per day for this rental).') === D.TERMS[1][1].replace('${LATE_FEE}', '${X}'), pub[1]);
  is('clause 6: takes effect when Come With countersigns', D.TERMS.length === 6 && /takes effect when Come With countersigns it\. If a delivery fee or damage deposit applies/.test(D.TERMS[5][1]));
  is('the consent line is the published one', text(old).includes(D.CONSENT));
  const list = fs.readFileSync(path.join(ROOT, 'equipment-list.html'), 'utf8').replace(/<style[\s\S]*?<\/style>/, '').replace(/<[^>]+>/g, '\n').replace(/\n\s*/g, '\n');
  const cat = Object.fromEntries((await rpc('rental_catalog')).map((c) => [c.key, Number(c.rate)]));
  const on = (label) => Number(new RegExp(label.replace(/[()+]/g, '\\$&') + '[\\s\\S]*?\\$(\\d+)').exec(list)?.[1]);
  const names = { cdj_pair: '\nPioneer CDJ-3000\n', cdj_single: 'CDJ-3000 Single', cdj_trio: 'CDJ-3000 Trio', djm_v10: 'Pioneer DJM-V10-LF', ddj_flx4: 'Pioneer DDJ-FLX4', sl1200: 'Technics SL-1200M7B',
    wave8_pair: '\nAlphaTheta Wave 8\n', wave8_single: 'Wave 8 Single', thump118s: 'Mackie Thump118S 18"', krk5: 'KRK Rokit 5', jackery: 'Jackery Explorer 300 + Solar', headphones: 'DJ Headphones' };
  const off = Object.entries(names).filter(([k, l]) => on(l) !== cat[k]).map(([k, l]) => `${k}: list ${on(l)}, db ${cat[k]}`);
  for (const k in cat) if (!(cat[k] > 0)) off.push(k);
  is('all 12 database prices equal equipment-list.html', Object.keys(cat).length === 12 && !off.length, off);
  is('days by date: Fri-Sun = 2, same day = 1, times never add one', M.daysOf('2030-06-07T18:00', '2030-06-09T18:00') === 2 && M.daysOf('2030-06-07T09:00', '2030-06-09T23:00') === 2 && M.daysOf('2030-06-07T10:00', '2030-06-07T19:00') === 1 && M.daysOf('2030-06-07T23:00', '2030-06-08T01:00') === 1 && M.daysOf('2030-11-02T18:00', '2030-11-04T18:00') === 2);
  is('late days by date', R.lateDays('2030-06-09', '2030-06-09') === 0 && R.lateDays('2030-06-09', '2030-06-11') === 2);
  is('Brooklyn time converts in both seasons', M.nyToUtc('2030-01-08T18:00') === '2030-01-08T23:00:00.000Z' && M.nyToUtc('2030-07-08T18:00') === '2030-07-08T22:00:00.000Z');
  const T = { rate: 8.875, delivery: true, exempt: false }, P = (sub, del, disc, tax) => R.price([{ rate: sub }], 1, del, disc, tax);
  is('tax: after discount, with delivery, to the cent', P(384, 50, 34, T).tax === 35.5 && P(384, 50, 34, T).total === 435.5 && P(384, 50, 34, { ...T, delivery: false }).tax === 31.06 && P(384, 50, 34, { ...T, delivery: false }).taxable === 350);
  is('tax: half a cent rounds up, exempt and off are zero', P(4, 0, 0, { ...T, rate: 0.125 }).tax === 0.01 && P(384, 0, 0, { ...T, exempt: true }).total === 384 && P(384, 0, 0, null).total === 384);
}

// ------------------------------------------------------------------ 2. pricing and double-booking
let r = await call({ action: 'quote', ...base, items: ['cdj_pair', 'cdj_single'], delivery_fee: 40, deposit: 200 }, STAFF);
is('pair + single is charged as all three: $550 x 2 + $40; late fee is half', r.body.money?.total === 1140 && r.body.money.late_fee === 275, r.body);
is('a price or total sent by a browser is ignored', (await call({ action: 'quote', ...base, total: 1, rate: 1, lines: [{ key: 'cdj_pair', rate: 1 }] }, STAFF)).body.money.total === 792);
is('staff actions refuse a stranger', (await Promise.all(['quote', 'send', 'countersign', 'returned', 'resend_copy'].map((action) => call({ action, ...base, id: OWNER })))).every((x) => x.status === 401));
r = await call({ action: 'send', ...base, name: 'A', email: 'a@example.test', items: ['cdj_pair'] , name: 'First Renter' }, STAFF);
const first = r.body; is('send works and holds the pair', r.status === 200 && /sign\.html\?rental=[0-9a-f]{48}$/.test(first.link), r.body);
r = await call({ action: 'send', ...base, email: 'b@example.test' }, STAFF);
is('second pair on overlapping dates is refused, naming who has it', r.status === 409 && /1 of 3 free/.test(r.body.error) && /First Renter/.test(r.body.error), r.body);
is('refused send leaves nothing behind', (await q(`select 1 from agreements where customer_email = 'b@example.test'`)).length === 0 && (await q(`select 1 from actors where email = 'b@example.test'`)).length === 0);
is('all three refused while a pair is out', (await call({ action: 'send', ...base, items: ['cdj_trio'] }, STAFF)).status === 409);
r = await call({ action: 'send', ...base, items: ['cdj_single'], email: 'c@example.test' }, STAFF);
is('the third unit can still go', r.status === 200, r.body); const single = r.body;
is('a fourth unit cannot', (await call({ action: 'send', ...base, items: ['cdj_single'] }, STAFF)).status === 409);
is('other gear is unaffected', (await call({ action: 'quote', ...base, items: ['wave8_pair'] }, STAFF)).body.conflicts.length === 0);
r = await call({ action: 'quote', ...base, items: ['cdj_trio'], pickup: '2030-06-09T18:00', return: '2030-06-10T18:00' }, STAFF);
is('pickup the minute the last rental ends is fine', r.body.conflicts?.length === 0, r.body);
r = await call({ action: 'quote', ...base, items: ['cdj_single', 'djm_v10'], pickup: '2030-12-31T10:00', return: '2031-01-01T10:00' }, STAFF);
is('gear on our own event counts (NYE)', r.body.conflicts?.length === 2 && r.body.conflicts[0].with[0] === 'NYE show', r.body.conflicts);
const two = await Promise.all([1, 2].map((i) => call({ action: 'send', ...base, name: 'Race ' + i, email: `race${i}@example.test`, items: ['cdj_pair'], pickup: '2030-08-01T10:00', return: '2030-08-02T10:00' }, STAFF)));
is('two sends for the last pair: one wins', two.map((x) => x.status).sort().join() === '200,409');
await db.query(`insert into events (name,event_date,status) values ('Summer', '2030-06-08', 'planning')`);
const assign = (sn, ev) => throws(() => db.query(`insert into equipment_usage (equipment_id,event_id) select e.id, v.id from equipment_inventory e, events v where e.serial_number=$1 and v.name=$2`, [sn, ev]));
is('rented gear cannot be assigned to our event', /rented out/.test(await assign('D006', 'Summer')));
is('free gear still can', (await assign('S007', 'Summer')) === '');
await db.query(`update agreements set status='cancelled' where id = $1`, [first.id]);
is('cancelling frees the gear', (await call({ action: 'quote', ...base }, STAFF)).body.conflicts.length === 0);
is('a cancelled form no longer opens', (await call({ action: 'view', token: first.link.slice(-48) })).status === 404);
await db.query(`update agreements set hold_until = now() - interval '1 minute' where id = $1`, [single.id]); await db.query(`update agreement_links set expires_at = now() - interval '1 minute' where agreement_id = $1`, [single.id]);
is('an expired form stops holding gear and cannot be signed', (await call({ action: 'quote', ...base, items: ['cdj_trio'] }, STAFF)).body.conflicts.length === 0
  && (await call({ action: 'sign', token: single.link.slice(-48), rev: 1, name: 'Late', phone: '7185550100', payment: 'Cash' })).status === 410);

// ------------------------------------------------------------------ 3. who can read or forge what
for (const t of ['agreements', 'agreement_links', 'rental_items', 'rental_settings', 'rental_tax_exemptions', 'rental_tax_log']) is(`anon cannot read ${t}`, /permission denied/.test(await throws(() => as('anon', null, `select * from ${t}`))));
for (const f of [`rental_get(null, 'x')`, `rental_send('{}')`, `rental_sign('x',1,'x','x','x','x','x')`, 'rental_catalog()', 'rental_busy()', 'rental_config()', `rental_submit('{}')`, `rental_is_exempt('x')`, `rental_free(now(), now())`, `rental_paid(null, null, null, null, null)`])
  for (const role of ['anon', 'authenticated']) is(`${role} cannot call ${f.split('(')[0]}`, /permission denied/.test(await throws(() => as(role, OWNER, `select ${f}`))));
is('staff cannot forge a signature over REST', /cannot be edited/.test(await throws(() => as('authenticated', JANELLE, `update agreements set client_signed_at = now(), client_signature_url='x' where id='${single.id}'`))));
is('staff cannot change the price of a form that is out', /Edit \/ resend/.test(await throws(() => as('authenticated', JANELLE, `update agreements set total_amount = 1 where id='${single.id}'`))));
const jan = await as('authenticated', JANELLE, `update rental_settings set pickup_location = 'x' returning id`);
is('only a master admin can edit settings or mark someone exempt', jan.length === 0 && /row-level security/.test(await throws(() => as('authenticated', JANELLE, `insert into rental_tax_exemptions (email,name,certificate_path) values ('a@b.co','a','p')`))));
is('nobody can write the tax log by hand', /permission denied/.test(await throws(() => as('authenticated', OWNER, `insert into rental_tax_log values (gen_random_uuid(), now(), 1, 1, 1, 1, false)`))));
is('nobody can sign a rental without its terms (old mark-signed path)', /without its terms/.test(await throws(() => db.query(`update agreements set client_signed_at = now(), status='signed' where id = $1`, [single.id]))));
is('guessing a token gets nothing', (await call({ action: 'view', token: 'a'.repeat(48) })).status === 404 && (await call({ action: 'view', token: "' or 1=1" })).status === 404);

// ------------------------------------------------------------------ 4. the pages
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.png': 'image/png' };
const srv = http.createServer((rq, rs) => {
  const f = path.join(ROOT, decodeURIComponent(new URL(rq.url, 'http://x').pathname));
  if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { rs.writeHead(404).end(); return; }
  rs.writeHead(200, { 'Content-Type': TYPES[path.extname(f)] || 'application/octet-stream' }).end(fs.readFileSync(f));
});
await new Promise((ok) => srv.listen(0, ok)); const URL0 = `http://localhost:${srv.address().port}`;
const browser = await chromium.launch({ channel: 'msedge', headless: true });
const errs = [];
async function open(opts, staff) {
  const c = await browser.newContext(opts); const p = await c.newPage(); p.setDefaultTimeout(15000);
  p.on('pageerror', (e) => errs.push(e.message));
  await p.route('**/functions/v1/**', async (rt) => {
    if (rt.request().method() === 'OPTIONS') return rt.fulfill({ status: 200, headers: { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Headers': '*' } });
    const b = rt.request().postDataJSON(); const x = await call(b, staff);
    return rt.fulfill({ status: x.status, headers: { 'Access-Control-Allow-Origin': '*' }, contentType: 'application/json', body: JSON.stringify(x.body) });
  });
  return p;
}
const PHONE = { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 2 };
const fits = async (p) => p.evaluate(() => document.documentElement.scrollWidth <= innerWidth);
const shot = (p, name, full = true) => (shots ? p.screenshot({ path: path.join(shots, name + '.png'), fullPage: full }) : null);
const phone = await open(PHONE, null);

const setCfg = (s, a = []) => db.query(`update rental_settings set ${s}`, a);
const tot = () => phone.innerText('#barTot'), bar = () => phone.innerText('#barTxt');
const pdfText = (m) => [...Buffer.from(m.attachments[0].content, 'base64').toString('latin1').matchAll(/\(((?:\\.|[^\\)])*)\) Tj/g)].map((x) => x[1].replace(/\\(.)/g, '$1')).join(' ');
const alerts = []; phone.on('dialog', (x) => { alerts.push(x.message()); x.accept(); });
const settle = () => phone.waitForLoadState('networkidle');
const qty = (g, n) => phone.tap(`[data-q="${g}"][data-n="${n}"]`), flip = (g) => phone.tap(`[data-g="${g}"]`);
await phone.addInitScript(() => { window.__taps = 0; addEventListener('click', (e) => { if (e.isTrusted) window.__taps++; }, true); });

await phone.goto(URL0 + '/equipment-list.html');
is('the list says plus sales tax if applicable', /plus sales tax if applicable/.test(await phone.innerText('body')));
await Promise.all([phone.waitForURL(/rental-agreement/), phone.tap('a.cta')]); await phone.waitForSelector('[data-q="cdj"]');
is('form shows 9 kinds of gear, fits a phone, 16px inputs', (await phone.locator('#gear > *').count()) === 9 && await fits(phone) && (await phone.evaluate(() => parseFloat(getComputedStyle(document.querySelector('#nm')).fontSize))) >= 16);
let t2 = ''; const seen = [];
for (const [tap, want] of [[() => qty('cdj', 1), '$198'], [() => qty('cdj', 2), '$396'], [() => qty('cdj', 3), '$550'], [() => flip('jackery'), '$610'], [() => qty('wave8', 1), '$682'], [() => qty('wave8', 2), '$742'], [() => flip('jackery'), '$682'], [() => qty('cdj', 0), '$132']]) { await tap(); seen.push([await tot(), want]); }
is('the pinned total updates on every tap, bundle price included', seen.every(([a, b]) => a === b), seen);
is('tax off: "plus sales tax if applicable" by both totals', /plus sales tax if applicable/.test(await bar()) && /plus sales tax if applicable/.test(await phone.innerText('#fees .tot')));
await phone.fill('#pd', '2030-07-05'); await phone.fill('#rd', '2030-07-07'); await settle();
is('Fri to Sun is 2 days; a later return time adds none', await tot() === '$264' && (await phone.fill('#rt', '23:00'), await settle(), await tot()) === '$264');
await phone.fill('#rd', '2030-07-05'); await settle(); is('same day is 1 day', await tot() === '$132'); await phone.fill('#rd', '2030-07-07'); await phone.fill('#rt', '12:00');
is('six clauses, late fee is half a day ($66)', (await phone.locator('#terms p').count()) === 6 && /half the daily rental rate for each day late \(\$66 per day for this rental\)/.test(await phone.innerText('#terms')));
await phone.fill('#pd', '2030-12-31'); await phone.fill('#rd', '2031-01-01'); await phone.dispatchEvent('#rd', 'change'); await settle(); await phone.waitForSelector('[data-q="cdj"][data-n="1"]:disabled');
const nye = await phone.innerText('#gear');
is('gear booked on his dates shows as unavailable, without saying who has it', (nye.match(/Not available on your dates/g) || []).length === 2 && await phone.isDisabled('[data-g="v10"]') && !/NYE/.test(nye) && await phone.isEnabled('[data-g="sub"]')); await shot(phone, '1-form-unavailable');

// settings changes reach the form
await setCfg(`methods = '[{"key":"Venmo","on":true,"details":"@secret-handle","note":"Add your name"},{"key":"Zelle","on":false,"details":"z@secret.test","note":""},{"key":"Cash","on":true,"details":"","note":""}]', pickup_time='14:00', return_time='15:30', pickup_location='Bushwick, Brooklyn'`);
let wire = ''; phone.on('response', async (x) => { if (/functions/.test(x.url())) wire += await x.text().catch(() => ''); });
await phone.goto(URL0 + '/rental-agreement.html'); await phone.waitForSelector('[data-q="cdj"]'); await settle();
is('settings show on the form: methods, times, place', (await phone.innerText('#pay')).replace(/\s+/g, ' ') === 'Venmo Cash' && await phone.inputValue('#pt') === '14:00' && await phone.inputValue('#rt') === '15:30' && /Bushwick, Brooklyn/.test(await phone.innerText('#how')));
is('payment details never reach the page before signing', wire.length > 500 && !/secret/.test(wire));

// one visit, counting taps
await phone.evaluate(() => { window.__taps = 0; }); mails = [];
await flip('sub'); await phone.tap('#pd'); await phone.fill('#pd', '2030-07-12'); await phone.tap('#rd'); await phone.fill('#rd', '2030-07-14');
await phone.tap('#nm'); await phone.fill('#nm', 'Riley <b>Test</b>'); await phone.tap('#em'); await phone.fill('#em', ME); await phone.tap('#ph'); await phone.fill('#ph', '718 555 0100'); await settle();
await db.query(`update equipment_inventory set daily_rate = 105 where serial_number='S003'`);
await phone.tap('#go'); await phone.waitForFunction(() => /price changed/.test(document.querySelector('#msg').textContent)); await settle();
is('price changed since the page opened: new total shown, nothing signed', await tot() === '$210' && /new total is \$210/.test(alerts.at(-1)) && !(await q(`select 1 from agreements where source='public'`)).length && mails.length === 0);
await db.query(`update equipment_inventory set daily_rate = 99 where serial_number='S003'`); const taps0 = await phone.evaluate(() => window.__taps) - 1;
await phone.tap('#go'); await phone.waitForFunction(() => document.querySelector('#barTot').textContent === '$198'); await settle(); await shot(phone, '2-form-filled');
await phone.tap('#go'); await phone.waitForSelector('#done:not([hidden])'); await shot(phone, '3-form-signed');
const taps = taps0 + 1; is(`taps from opening the page to signed, one item: ${taps} (plus the phone's own date picker)`, taps === 7, taps);
const done = await phone.innerText('#done');
is('after signing: total, not yet confirmed, and how to pay', /total of \$198, plus sales tax if applicable/.test(done) && /confirmed once/.test(done) && /@secret-handle/.test(done) && /Add your name/.test(done), done);
const [pubA] = await q(`select * from agreements where source='public'`);
is('saved as signed by customer, with exact items, price and terms', pubA.status === 'signed' && !pubA.admin_signed_at && pubA.signed_snapshot.money.total === 198 && pubA.signed_snapshot.lines[0].rate === 99 && pubA.signed_snapshot.terms.length === 6 && pubA.signed_snapshot.terms[1][1].includes('($49.50 per day') && pubA.signed_snapshot.signed.name === 'Riley <b>Test</b>' && pubA.signed_snapshot.signed.payment_method === 'Venmo' && !JSON.stringify(pubA.signed_snapshot).includes('secret'));
is('both sides emailed; the name is escaped; Keith gets a countersign button', mails.length === 2 && mails.every((m) => !m.html.includes('<b>Test</b>')) && mails.some((m) => m.to === 'owner@example.test' && m.html.includes(`goto=rental&amp;id=${pubA.id}`)) && mails.find((m) => m.to === ME).html.includes('@secret-handle'));
const pubBody = { action: 'submit', gear: { sub: 1 }, pickup: '2030-07-12T12:00', return: '2030-07-14T12:00', name: 'Sam Two', email: 'two@example.test', phone: '7185550101', payment: 'Venmo', expect: 198, terms_id: D.TERMS_ID };
r = await call(pubBody); is('a public signature holds nothing: a second person can sign for the same dates', r.status === 200, r.body); const second = (await q(`select id from agreements where customer_email='two@example.test'`))[0].id;
is('server refuses: made-up price, old terms, method that is off, booked gear, short phone', (await call({ ...pubBody, expect: 1 })).body.code === 'RENTAL_PRICE' && (await call({ ...pubBody, terms_id: 'x' })).body.code === 'RENTAL_TERMS' && (await call({ ...pubBody, payment: 'Zelle' })).body.code === 'RENTAL_PAYMENT'
  && (await call({ ...pubBody, gear: { v10: 1 }, pickup: '2030-12-31T12:00', return: '2031-01-01T12:00', expect: 154 })).body.code === 'RENTAL_TAKEN' && (await call({ ...pubBody, phone: '123' })).status === 400);
for (let i = 0; i < 2; i++) await call(pubBody);
is('fourth form from one address in a day is stopped', (await call(pubBody)).status === 429);
is('a bot that fills the hidden field is ignored', (await call({ ...pubBody, email: 'bot@example.test', website: 'x' })).status === 200 && !(await q(`select 1 from agreements where customer_email='bot@example.test'`)).length);
mails = []; r = await call({ action: 'countersign', id: pubA.id }, STAFF);
const fin = mails.find((m) => m.to === ME);
is('countersign: final signed PDF to both, with how to pay in the email', r.status === 200 && mails.length === 2 && mails.every((m) => /^JVBERi0/.test(m.attachments?.[0]?.content || '')) && /@secret-handle/.test(fin.html));
const pt = pdfText(fin).replace(/\s+/g, ' ');
is('the PDF has everything: items, total, six clauses, both signatures, no payment details', ['Mackie Thump118S', '$99/day x 2 days', '$198', 'plus sales tax if applicable', D.OWNER, 'Riley <b>Test</b>, signed', '($49.50 per day for this rental)'].every((x) => pt.includes(x)) && D.TERMS.every(([h]) => pt.includes(h)) && pt.includes(D.TERMS[5][1]) && !pt.includes('secret'), pt.slice(0, 300));
if (shots) fs.writeFileSync(path.join(shots, 'agreement.pdf'), Buffer.from(fin.attachments[0].content, 'base64'));
r = await call({ action: 'countersign', id: second }, STAFF);
is('availability is checked again at the countersignature', r.status === 409 && /0 of 1 free/.test(r.body.error) && !(await q('select admin_signed_at from agreements where id=$1', [second]))[0].admin_signed_at, r.body);
await setCfg(`methods = jsonb_set(methods, '{0,details}', '"@new-handle"')`);
is('a settings change never alters a signed agreement', JSON.stringify((await q('select signed_snapshot s from agreements where id=$1', [pubA.id]))[0].s) === JSON.stringify(pubA.signed_snapshot));
await setCfg(`methods = '[{"key":"Venmo","on":true,"details":"","note":""},{"key":"Zelle","on":true,"details":"","note":""},{"key":"Cash","on":true,"details":"","note":""}]', pickup_time='12:00', return_time='12:00'`);

// tax ON, delivery, prefilled link
await setCfg('tax_on = true');
await phone.goto(URL0 + `/rental-agreement.html?gear=wave8:2,jackery&pickup=2030-07-05&return=2030-07-07&name=Riley%20Test&email=${ME}&phone=7185550100`); await phone.waitForFunction(() => document.querySelector('#barTot').textContent === '$418.08');
is('tax on: subtotal, Sales tax (8.875%), total and pinned total', (t2 = await phone.innerText('#fees'), ['Subtotal', '$384', 'Sales tax (8.875%)', '$34.08', '$418.08'].every((x) => t2.includes(x))) && /incl\. \$34\.08 tax/.test(await bar()) && !/if applicable/.test(t2)); await shot(phone, '4-form-tax');
await phone.evaluate(() => { window.__taps = 0; }); await phone.tap('#how [data-v="Delivery"]'); await phone.tap('#pay [data-v="Zelle"]'); await phone.fill('#addr', '1 Test St, Hoboken');
await phone.tap('#go'); await phone.waitForSelector('#done:not([hidden])');
is('prefilled link: no typing; blank details say Berky will send them', /Berky will send payment details/.test(await phone.innerText('#done')) && /before delivery/.test(await phone.innerText('#done')));
const [draft] = await q(`select * from agreements where source='public' and delivery_address is not null`);
is('tax rate and amount are saved with the signature', Number(draft.tax_rate) === 8.875 && Number(draft.tax_amount) === 34.08 && draft.signed_snapshot.money.tax === 34.08);
is('delivery asked for: cannot be countersigned before the fee is approved', (await call({ action: 'countersign', id: draft.id }, STAFF)).status === 409);

// dashboard: real page, stub Supabase client that reads agreements from this database
const FAKE = `export function createClient(){
  const post=async(p,b)=>(await fetch('/__sb/'+p,{method:'POST',body:JSON.stringify(b||{})})).json();
  const session={access_token:'t',user:{id:'${OWNER}',email:'owner@example.test'}};
  const from=(table)=>{const s={table};const h={get(_,k){ if(k==='then')return(ok,no)=>post('q',s).then(ok,no);
    return(...a)=>{ if(k==='single'||k==='maybeSingle')s.single=true; if(k==='eq')(s.eq=s.eq||[]).push(a); if(k==='update')s.update=a[0]; if(k==='insert')s.insert=a[0]; if(k==='gte'||k==='lte'||k==='is')(s[k]=s[k]||[]).push(a); if(k==='select'&&(s.update||s.insert))s.ret=true; return px; }; }}; const px=new Proxy({},h); return px;};
  const ch={on(){return ch},subscribe(){return ch},unsubscribe(){},track(){}};
  return {auth:{getSession:async()=>({data:{session}}),getUser:async()=>({data:{user:session.user}}),onAuthStateChange:()=>({data:{subscription:{unsubscribe(){}}}}),signOut:async()=>({}),mfa:{getAuthenticatorAssuranceLevel:async()=>({data:{}})}},
    from, rpc:(fn,a)=>{const s={rpc:fn};const px=new Proxy({},{get(_,k){return k==='then'?(ok,no)=>Promise.resolve({data:null,error:null}).then(ok,no):()=>px}});return px;}, channel:()=>ch, removeChannel(){}, realtime:{setAuth(){}},
    storage:{from:()=>({upload:async(p)=>{window.__up=(window.__up||[]).concat(p);return{data:{path:p},error:null}},remove:async()=>({}),createSignedUrl:async()=>({data:null}),getPublicUrl:()=>({data:{publicUrl:''}}),list:async()=>({data:[]})})},
    functions:{invoke:async(name,{body})=>{const r=await fetch('/functions/v1/'+name,{method:'POST',body:JSON.stringify(body)}); if(r.ok)return{data:await r.json(),error:null}; return{data:null,error:{message:'non-2xx',context:r}};}}};}`;
const dash = await open({ viewport: { width: 1200, height: 900 } }, STAFF);
await dash.route('**/@supabase/supabase-js@2/**', (rt) => rt.fulfill({ contentType: 'text/javascript', headers: { 'Access-Control-Allow-Origin': '*' }, body: FAKE }));
await dash.route('**/__sb/q', async (rt) => {
  const s = JSON.parse(rt.request().postData()); let data = [];
  if (s.table === 'profiles') data = [{ id: OWNER, full_name: 'Keith', role: 'master_admin', email: 'owner@example.test', staff_role: 'full', financial_access: 'all', is_owner: true }];
  if (s.table === 'module_registry') data = [{ key: 'agreements', label: 'Agreements', nav_group: 'Workflow', signed_off: true, built: true, master_only: false, default_roles: [], sort_order: 1 }];
  if (s.table === 'agreements') {
    if (s.update) { try { await db.query(`update agreements set status = coalesce($2, status), deleted_at = $3 where id = $1`, [s.eq[0][1], s.update.status ?? null, s.update.deleted_at ?? null]); } catch (e) { return rt.fulfill({ json: { data: null, error: { message: e.message } } }); } }
    data = await q(`select a.*, (select jsonb_build_object('display_name', x.display_name, 'email', x.email) from actors x where x.id = a.actor_id) actor, null event,
      (select coalesce(jsonb_agg(jsonb_build_object('token', l.token, 'expires_at', l.expires_at)), '[]') from agreement_links l where l.agreement_id = a.id) links from agreements a where deleted_at is null order by created_at desc`);
  }
  if (/^rental_/.test(s.table)) {          // as the signed-in owner, so the real grants and policies decide
    const cols = Object.keys(s.update || s.insert || {}), rec = `jsonb_populate_record(null::${s.table}, $1::jsonb)`, w = [], v = cols.length ? [JSON.stringify(s.update || s.insert)] : [];
    for (const [k, op] of [['eq', '='], ['gte', '>='], ['lte', '<=']]) for (const [c, x] of s[k] || []) { v.push(x); w.push(`${c} ${op} $${v.length}`); }
    for (const [c] of s.is || []) w.push(`${c} is null`);
    const where = w.length ? ' where ' + w.join(' and ') : '';
    const sql = s.insert ? `insert into ${s.table} (${cols}) select ${cols} from ${rec}` : s.update ? `update ${s.table} set (${cols}) = (select ${cols} from ${rec})${where} returning id` : `select * from ${s.table}${where}`;
    const run = async () => { await db.query(`select set_config('request.uid', '${OWNER}', false)`); await db.query('set role authenticated'); try { return (await db.query(sql, v)).rows; } finally { await db.query('reset role'); await db.query(`select set_config('request.uid', '', false)`); } };
    const pr = chain.then(run); chain = pr.catch(() => {});
    try { data = JSON.parse(JSON.stringify(await pr)).map((x) => (x.paid_on ? { ...x, paid_on: x.paid_on.slice(0, 10) } : x)); } catch (e) { return rt.fulfill({ json: { data: null, error: { message: e.message } } }); }
  }
  return rt.fulfill({ json: { data: s.single ? data[0] ?? null : data, error: null } });
});
dash.on('dialog', (x) => x.accept());
await dash.goto(`${URL0}/dashboard.html?goto=rental&id=${draft.id}`);
await dash.waitForSelector('#kpiModalBody [data-rental-do=edit]'); await dash.click('#kpiModalBody [data-rental-do=edit]');
await dash.waitForSelector('#rentalQuote strong');
is('the email button opens it, filled in', (await dash.inputValue('#rf_email')) === ME && (await dash.locator('[name=item]:checked').count()) === 2 && (await dash.inputValue('#rf_pickup')) === '2030-07-05T12:00');
await dash.fill('#rf_delivery_fee', '50'); await dash.fill('#rf_delivery_address', '1 Test St, Hoboken'); await dash.fill('#rf_deposit', '300'); await dash.fill('#rf_discount', '34'); await dash.fill('#rf_tax_rate', '6.625');
await dash.waitForFunction(() => /Total \$426\.50/.test(document.querySelector('#rentalQuote').innerText));
is('dashboard: ($384 - $34 + $50) + 6.625% out-of-town tax = $426.50, deposit untaxed', /26\.50 sales tax \(6\.625%\)/.test(await dash.innerText('#rentalQuote'))); await shot(dash, '2-dashboard-form', false);
mails = []; await dash.click('#kpiModalSubmit'); await dash.waitForSelector('[data-rental-copy]');
const link = await dash.getAttribute('[data-rental-copy]', 'data-rental-copy');
is('"Send rental form" emails the renter and gives a copyable link', mails.length === 1 && mails[0].to === ME && mails[0].html.includes(link));
is('the finished dialog says Done, not Send again', (await dash.innerText('#kpiModalSubmit')).toLowerCase() === 'done'); await shot(dash, '3-dashboard-sent', false); await dash.click('#kpiModalSubmit');
const token = link.slice(-48), priv = (await q(`select * from agreements where replaces=$1`, [draft.id]))[0];
is('the first signature is kept, closed, and replaced by the new form', (await q('select status, signed_snapshot s from agreements where id=$1', [draft.id]))[0].status === 'cancelled' && priv.status === 'sent' && Number(priv.tax_rate) === 6.625);

// ---- the renter signs
await phone.goto(`${URL0}/sign.html?rental=${token}`); await phone.waitForSelector('#rentalForm');
const t0 = Date.now(), txt = await phone.innerText('.rental');
is('he sees rates, days, total, deposit and both dates', ['$132/day × 2 days', '$60/day × 2 days', 'Sales tax (6.625%)', '$26.50', '$426.50', '$300', 'Jul 5, 2030', 'Jul 7, 2030', '1 Test St'].every((x) => txt.includes(x)), txt.slice(0, 400));
is('he reads all six clauses with the late fee filled in', D.TERMS.every(([h, t]) => txt.toLowerCase().includes(h.toLowerCase()) && txt.includes(t.replace('${LATE_FEE}', '$96'))));
is('only phone, payment and name can be edited', (await phone.locator('.rental input').count()) === 5 && (await phone.locator('.rental textarea, .rental select, .rental [contenteditable]').count()) === 0);
is('sign page fits a phone; inputs are 16px (no zoom)', await fits(phone) && (await phone.evaluate(() => parseFloat(getComputedStyle(document.querySelector('#rName')).fontSize))) >= 16);
await shot(phone, '4-sign');
is('his phone and way to pay carry over from the first form', await phone.inputValue('#rPhone') === '7185550100' && await phone.isChecked('input[value=Zelle]')); await phone.fill('#rPhone', ''); await phone.tap('#rBtn'); is('no phone: told so', /phone number/.test(await phone.innerText('#rMsg')));
await phone.fill('#rPhone', '718 555 0100'); await phone.tap('#rBtn'); is('no name: told so', /full name/.test(await phone.innerText('#rMsg')));
// Keith changes the price while he is looking at it
await call({ action: 'send', id: priv.id, name: 'Riley Test', email: ME, items: ['wave8_pair', 'jackery'], pickup: '2030-07-05T12:00', return: '2030-07-07T12:00', delivery_fee: 60, delivery_address: '1 Test St, Hoboken', deposit: 300, tax_rate: 6.625 }, STAFF);
is('an old link dies when a new form is sent', (await call({ action: 'view', token })).status === 404);
const token2 = (await q('select token from agreement_links where agreement_id=$1', [priv.id]))[0].token;
is('an out-of-date screen cannot sign new terms', (await call({ action: 'sign', token: token2, rev: 1, name: 'Riley Test', phone: '7185550100', payment: 'Zelle' })).body.code === 'RENTAL_CHANGED');
await phone.goto(`${URL0}/sign.html?rental=${token2}`); await phone.waitForSelector('#rentalForm');
await phone.fill('#rPhone', '718 555 0100'); await phone.locator('.pay label', { hasText: 'Zelle' }).tap(); await phone.fill('#rName', 'Riley Q. Test');
mails = []; await phone.tap('#rBtn'); await phone.waitForSelector('.state.ok');
is('signed on the phone, with no login, PDF or printing', /Signed\. Thank you/.test(await phone.innerText('.state.ok'))); console.log(`      (scripted phone time from first view to signed: ${((Date.now() - t0) / 1000).toFixed(1)}s)`);
await shot(phone, '5-signed');
is('both sides are emailed the full terms', mails.length === 2 && [ME, 'owner@example.test'].every((a) => mails.some((m) => m.to === a)) && mails.every((m) => D.TERMS.every(([, t]) => m.html.includes(D.esc(t.replace('${LATE_FEE}', '$96'))))));
const [s] = await q('select * from agreements where id=$1', [priv.id]);
is('saved exactly: items, prices, terms, name, phone, payment, time', s.status === 'signed' && s.signed_snapshot.lines.length === 2 && s.signed_snapshot.money.total === 473.42 && s.signed_snapshot.money.tax === 29.42 && s.signed_snapshot.terms.length === 6
  && s.signed_snapshot.signed.name === 'Riley Q. Test' && s.signed_snapshot.signed.phone === '718 555 0100' && s.signed_snapshot.signed.payment_method === 'Zelle' && s.signed_snapshot.signed.ip === '203.0.113.9');
is('signing twice changes nothing', (await call({ action: 'sign', token: token2, rev: 2, name: 'Someone Else', phone: '7185550199', payment: 'Cash' })).body.code === 'RENTAL_SIGNED');
await db.query(`update equipment_inventory set daily_rate = 999 where serial_number='A006'`);
is('a later price change does not touch the signed copy', /\$60\/day/.test((await call({ action: 'view', token: token2 })).body.summary)); await db.query(`update equipment_inventory set daily_rate = 60 where serial_number='A006'`);
await setCfg('tax_rate = 9.5, tax_on = false'); is('a later tax change does not touch it either', /6\.625%/.test((await call({ action: 'view', token: token2 })).body.summary) && Number((await q('select tax_amount from agreements where id=$1', [priv.id]))[0].tax_amount) === 29.42); await setCfg('tax_rate = 8.875, tax_on = true');
is('nobody can edit what was signed', /is signed/.test(await throws(() => db.query('update agreements set total_amount = 1 where id=$1', [priv.id]))) && /is signed/.test(await throws(() => db.query(`update agreements set signed_snapshot = '{}' where id=$1`, [priv.id]))));
is('a sub admin cannot countersign', (await call({ action: 'countersign', id: priv.id }, { id: JANELLE, name: 'Janelle', is_owner: false, is_master: false })).status === 403);

// ---- countersign, pickup, return, from the dashboard
const rowBtn = (w) => dash.locator(`#agrTable [data-rental-do="${w}"][data-id="${priv.id}"]`);
await dash.goto(`${URL0}/dashboard.html?goto=rental&id=${priv.id}`); await dash.waitForSelector('#kpiModalBody [data-rental-do=countersign]'); await shot(dash, '6-countersign', false);
mails = []; await dash.click('#kpiModalBody [data-rental-do=countersign]'); await rowBtn('picked_up').waitFor();
is('one click countersigns; both get the final copy', mails.length === 2 && mails.every((m) => m.html.includes(D.OWNER) && !m.html.includes('not signed yet')) && /confirmed/i.test(mails.find((m) => m.to === ME).subject));
await phone.reload(); await phone.waitForSelector('.state.ok'); is('his link now shows it confirmed', /Both sides have signed/.test(await phone.innerText('.state.ok')) && (await phone.innerText('.rental')).includes(D.OWNER));
// mark paid: income without the tax, the tax on its own, the deposit apart
mails = []; await rowBtn('paid').click(); await dash.waitForSelector('#rp_src'); await dash.selectOption('#rp_src', 'bank'); await dash.check('#rp_dep'); await shot(dash, '7-mark-paid', false); await dash.click('#kpiModalSubmit'); await rowBtn('paid').waitFor({ state: 'detached' });
const inc = await q('select * from income where agreement_id=$1', [priv.id]), [lg] = await q('select * from rental_tax_log where agreement_id=$1', [priv.id]);
is('Mark paid: one income row of $444, before tax and without the deposit', inc.length === 1 && Number(inc[0].amount) === 444 && inc[0].category === 'Equipment rental' && inc[0].ledger === 'come_with' && inc[0].cash_source === 'bank' && inc[0].event_na === true);
is('the tax is recorded apart from income', Number(lg.tax) === 29.42 && Number(lg.taxable) === 444 && Number(lg.sales) === 444 && Number(lg.tax_rate) === 6.625);
is('receipt emailed: amount, tax line, deposit listed separately', mails.length === 1 && mails[0].to === ME && /Receipt: \$473\.42/.test(mails[0].subject) && /Sales tax \(6\.625%\)/.test(mails[0].html) && /\$300 damage deposit<\/strong>\. It is separate/.test(mails[0].html));
r = await call({ action: 'paid', id: priv.id, date: '2026-12-28', method: 'Cash', cash_source: 'bank' }, STAFF);
is('marking paid twice records nothing more; a sub admin cannot', r.body.did === false && (await q('select 1 from income where agreement_id=$1', [priv.id])).length === 1 && (await call({ action: 'paid', id: priv.id }, { id: JANELLE, name: 'J', is_owner: false, is_master: false })).status === 403);
await dash.click('#panel-agreements [data-rental-tax]'); await dash.waitForSelector('#rt_total');
is('tax total for filing, by date range', (await dash.innerText('#rt_total')) === '$29.42' && (await dash.fill('#rt_from', '2020-01-01'), await dash.fill('#rt_to', '2020-02-01'), await dash.dispatchEvent('#rt_to', 'change'), await dash.waitForFunction(() => document.querySelector('#rt_total')?.textContent === '$0.00'), true));
await dash.fill('#rx_name', 'Some Charity'); await dash.fill('#rx_email', 'Charity@Example.test'); await dash.click('#rx_add'); await dash.waitForTimeout(150);
const none = (await q('select 1 from rental_tax_exemptions')).length === 0;
await dash.setInputFiles('#rx_file', { name: 'st119.pdf', mimeType: 'application/pdf', buffer: Buffer.from('%PDF-1.4') }); await dash.click('#rx_add'); await dash.waitForSelector('[data-exempt-view]'); await shot(dash, '8-sales-tax', false);
is('tax-exempt needs a certificate; then it is attached privately', none && (await q('select email, certificate_path p from rental_tax_exemptions'))[0].p.startsWith('tax-exempt/') && (await dash.evaluate(() => window.__up.length)) === 1);
r = await call({ action: 'quote', ...base, email: 'charity@example.test', items: ['krk5'] }, STAFF);
is('an exempt customer pays no tax on a form you send', r.body.money.tax_exempt === true && r.body.money.total === 56, r.body);
r = await call({ ...pubBody, gear: { krk: 1 }, email: 'charity@example.test', expect: 60.97, pickup: '2030-10-04T12:00', return: '2030-10-06T12:00' });
const ch = (await q(`select id from agreements where customer_email='charity@example.test'`))[0];
is('typing an exempt email on the public form does not remove tax; countersigning is stopped until resent', r.status === 200 && ch && /tax-exempt/.test((await call({ action: 'countersign', id: ch.id }, STAFF)).body.error), r.body);
await dash.click('#kpiModalSubmit');

// settings screen
await dash.goto(`${URL0}/dashboard.html?goto=rental-settings&id=1`); await dash.waitForSelector('#rs_loc');
is('the settings link opens Rental settings; tax on with no certificate number warns', /no Certificate of Authority/.test(await dash.innerText('#rs_warn')) && /no Certificate of Authority/.test(await dash.innerText('#rentalRemind')) && /no payment details/.test(await dash.innerText('#rentalRemind')));
await dash.fill('[data-method=Venmo] [data-f=details]', '@come-with-test'); await dash.uncheck('[data-method=Cash] [data-f=on]'); await dash.fill('#rs_alert', 'alerts@example.test'); await dash.fill('#rs_loc', 'Ridgewood, Queens'); await dash.uncheck('#rs_tax'); await dash.fill('#rs_cert', 'TEST-123'); await shot(dash, '9-settings', false);
await dash.click('#kpiModalSubmit'); await dash.waitForSelector('#kpiModalOverlay:not(.show)', { state: 'attached' });
await phone.goto(URL0 + '/rental-agreement.html'); await phone.waitForSelector('[data-q="cdj"]'); await settle();
is('saved settings are on the form straight away, tax off again', (await phone.innerText('#pay')).replace(/\s+/g, ' ') === 'Venmo Zelle' && /Ridgewood, Queens/.test(await phone.innerText('#how')) && /if applicable/.test(await phone.innerText('#fees .tot')));
const [log] = await q(`select * from audit_log where table_name='rental_settings' order by id desc limit 1`);
is('settings changes are logged: who, old and new', log.actor_id === OWNER && log.old_data.pickup_location === 'Bushwick, Brooklyn' && log.new_data.pickup_location === 'Ridgewood, Queens');
mails = []; await call({ ...pubBody, gear: { krk: 1 }, email: 'alert@example.test', expect: 56, pickup: '2030-10-11T12:00', return: '2030-10-13T12:00' });
is('alerts go to the address in settings', mails.some((m) => m.to === 'alerts@example.test') && !mails.some((m) => m.to === 'owner@example.test'));
await setCfg('alert_email = null'); await dash.goto(`${URL0}/dashboard.html?goto=rental&id=${priv.id}`); await dash.waitForSelector('#kpiModalOverlay.show'); await dash.click('#kpiModalSubmit');
await rowBtn('picked_up').click(); await rowBtn('returned').waitFor(); await rowBtn('returned').click(); await rowBtn('deposit_returned').click(); await dash.waitForFunction((id) => !document.querySelector(`#agrTable [data-rental-do][data-id="${id}"]`), priv.id);
is('the deposit is tracked in and out, never as income', (({ deposit_received_at: a, deposit_returned_at: b }) => !!a && !!b)((await q('select * from agreements where id=$1', [priv.id]))[0]) && Number((await q('select sum(amount) s from income'))[0].s) === 444);
is('picked up, then returned, frees the gear', (await q('select status, returned_at from agreements where id=$1', [priv.id]))[0].status === 'completed' && (await call({ action: 'quote', ...base, items: ['wave8_pair'], pickup: '2030-07-05T12:00', return: '2030-07-07T12:00' }, STAFF)).body.conflicts.length === 0);
await shot(dash, '7-list', false);
mailDown = true; r = await call({ action: 'send', ...base, items: ['krk5'], email: 'down@example.test' }, STAFF);
is('email down: the form is still made, and says so', r.status === 200 && r.body.emailed === false && !!r.body.link);
r = await call({ action: 'sign', token: r.body.link.slice(-48), rev: 1, name: 'Down Test', phone: '7185550100', payment: 'Zelle' });
is('email down: the signature is still saved', r.status === 200 && r.body.customer_emailed === false && (await q(`select client_signed_at from agreements where customer_email='down@example.test'`))[0].client_signed_at !== null);
const real = errs.filter((m) => !/ServiceWorker|Leaflet|fetch/i.test(m)); is('no page errors on any page', !real.length, real.slice(0, 5));

await browser.close(); srv.close(); await db.close(); fs.rmSync(STAGE, { recursive: true, force: true });
console.log(`\n${n - failed} of ${n} passed`); process.exit(failed ? 1 : 0);
