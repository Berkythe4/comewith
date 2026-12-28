// The equipment rental flow end to end, on a throwaway Postgres (PGlite) and a phone-size browser. Touches nothing real.
//
//   node scripts/test_rental_flow.mjs [--shots <dir>]
//
// REAL: migration 313, supabase/functions/rental/*.ts (all but index.ts), rental-agreement.html, sign.html, dashboard.html, equipment-list.html.
// FAKE: the tables 313 sits on (columns copied from prod 2026-12-28), Resend (emails are captured), the dashboard's Supabase client.
// Needs @electric-sql/pglite and playwright-core (looked up in the repo, then in RENTAL_TEST_DEPS), and Microsoft Edge.
import fs from 'node:fs';
import http from 'node:http';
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
const mod = (f) => import(pathToFileURL(path.join(ROOT, 'supabase/functions/rental', f)).href);
const { handle } = await mod('handler.ts'); const M = await mod('math.ts'); const D = await mod('doc.ts');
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
create table actors (id uuid primary key default gen_random_uuid(), kind text default 'person', display_name text not null, email text, created_at timestamptz default now(), deleted_at timestamptz);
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
await db.exec(fs.readFileSync(path.join(ROOT, 'supabase/migrations/313_rental_flow.sql'), 'utf8'));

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
  const run = () => handle(body, { rpc, staff: async () => staff, ownerEmail: async () => 'owner@example.test', site: 'https://comewith.org', ip: '203.0.113.9', agent: 'test',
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
  const pub = [...old.matchAll(/clause-num">([\s\S]*?)<\/div>\s*<div class="clause-text">([\s\S]*?)<\/div>/g)].map((m) => [text(m[1]), text(m[2])]);
  is('terms are the published ones, word for word (5 clauses)', pub.length === 5 && JSON.stringify(pub) === JSON.stringify(D.TERMS.map(([h, t]) => [h, t.replace('${LATE_FEE}', '${X}')])));
  is('the consent line is the published one', text(old).includes(D.CONSENT));
  const list = fs.readFileSync(path.join(ROOT, 'equipment-list.html'), 'utf8').replace(/<style[\s\S]*?<\/style>/, '').replace(/<[^>]+>/g, '\n').replace(/\n\s*/g, '\n');
  const cat = Object.fromEntries((await rpc('rental_catalog')).map((c) => [c.key, Number(c.rate)]));
  const on = (label) => Number(new RegExp(label.replace(/[()+]/g, '\\$&') + '[\\s\\S]*?\\$(\\d+)').exec(list)?.[1]);
  const names = { cdj_pair: '\nPioneer CDJ-3000\n', cdj_single: 'CDJ-3000 Single', cdj_trio: 'CDJ-3000 Trio', djm_v10: 'Pioneer DJM-V10-LF', ddj_flx4: 'Pioneer DDJ-FLX4', sl1200: 'Technics SL-1200M7B',
    wave8_pair: '\nAlphaTheta Wave 8\n', wave8_single: 'Wave 8 Single', thump118s: 'Mackie Thump118S 18"', krk5: 'KRK Rokit 5', jackery: 'Jackery Explorer 300 + Solar', headphones: 'DJ Headphones' };
  const off = Object.entries(names).filter(([k, l]) => on(l) !== cat[k]).map(([k, l]) => `${k}: list ${on(l)}, db ${cat[k]}`);
  is('all 12 database prices equal equipment-list.html', Object.keys(cat).length === 12 && !off.length, off);
  is('days: 48h = 2, 48h01 = 3, 1h = 1', M.rentalDays('2030-06-07T18:00', '2030-06-09T18:00') === 2 && M.rentalDays('2030-06-07T18:00', '2030-06-09T18:01') === 3 && M.rentalDays('2030-06-07T18:00', '2030-06-07T19:00') === 1);
  is('clock change adds no day; Brooklyn time converts in both seasons', M.rentalDays('2030-11-02T18:00', '2030-11-03T18:00') === 1 && M.nyToUtc('2030-01-08T18:00') === '2030-01-08T23:00:00.000Z' && M.nyToUtc('2030-07-08T18:00') === '2030-07-08T22:00:00.000Z');
}

// ------------------------------------------------------------------ 2. pricing and double-booking
let r = await call({ action: 'quote', ...base, items: ['cdj_pair', 'cdj_single'], delivery_fee: 40, deposit: 200 }, STAFF);
is('pair + single is charged as all three: $550 x 2 + $40', r.body.money?.total === 1140 && r.body.money.late_fee === 550, r.body);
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
for (const t of ['agreements', 'agreement_links', 'rental_items']) is(`anon cannot read ${t}`, /permission denied/.test(await throws(() => as('anon', null, `select * from ${t}`))));
for (const f of [`rental_get(null, 'x')`, `rental_send('{}')`, `rental_sign('x',1,'x','x','x','x','x')`, 'rental_catalog()', 'rental_busy()'])
  for (const role of ['anon', 'authenticated']) is(`${role} cannot call ${f.split('(')[0]}`, /permission denied/.test(await throws(() => as(role, OWNER, `select ${f}`))));
is('staff cannot forge a signature over REST', /cannot be edited/.test(await throws(() => as('authenticated', JANELLE, `update agreements set client_signed_at = now(), client_signature_url='x' where id='${single.id}'`))));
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

mails = [];
await phone.goto(URL0 + '/equipment-list.html');
await Promise.all([phone.waitForURL(/rental-agreement/), phone.tap('a.cta')]);
await phone.waitForSelector('#items input');
is('request form lists 12 items and fits a phone', (await phone.locator('#items input').count()) === 12 && await fits(phone));
is('it says it is a request before anything is typed', /request, not a confirmed booking/.test(await phone.innerText('#ask')));
await phone.tap('#go'); is('empty request is stopped with a reason', /at least one item/.test(await phone.innerText('#msg')));
await phone.locator('#items label', { hasText: 'Wave 8 (Pair)' }).tap(); await phone.locator('#items label', { hasText: 'Jackery' }).tap();
await phone.fill('#pd', '2030-07-05'); await phone.fill('#rd', '2030-07-07');
is('estimate: ($132 + $60) x 2', /\$384 for 2 days/.test(await phone.innerText('#est')), await phone.innerText('#est'));
await phone.fill('#name', 'Riley <b>Test</b>'); await phone.fill('#email', ME); await phone.fill('#message', 'Delivery to Bushwick?');
await shot(phone, '1-request'); await phone.tap('#go'); await phone.waitForSelector('#done:not([hidden])');
is('the thank-you says request, not booking', /not a confirmed booking/.test(await phone.innerText('#done')));
const [draft] = await q(`select * from agreements where source='request'`);
is('it made a draft: right price, no offer, no link', draft?.status === 'draft' && Number(draft.total_amount) === 384 && !draft.offer && !(await q('select 1 from agreement_links where agreement_id=$1', [draft.id])).length);
is('only the owner was emailed, with the name escaped', mails.length === 1 && mails[0].to === 'owner@example.test' && !mails[0].html.includes('<b>Test') && mails[0].html.includes(`goto=rental&amp;id=${draft.id}`), mails.map((m) => [m.to, m.html.slice(300, 700)]));
for (let i = 0; i < 2; i++) await call({ action: 'request', ...base, items: ['krk5'] });
is('fourth request from one address in a day is stopped', (await call({ action: 'request', ...base, items: ['krk5'] })).status === 429);
is('a bot that fills the hidden field is ignored', (await call({ action: 'request', ...base, email: 'bot@example.test', website: 'x' })).status === 200 && !(await q(`select 1 from agreements where customer_email='bot@example.test'`)).length);

// dashboard: real page, stub Supabase client that reads agreements from this database
const FAKE = `export function createClient(){
  const post=async(p,b)=>(await fetch('/__sb/'+p,{method:'POST',body:JSON.stringify(b||{})})).json();
  const session={access_token:'t',user:{id:'${OWNER}',email:'owner@example.test'}};
  const from=(table)=>{const s={table};const h={get(_,k){ if(k==='then')return(ok,no)=>post('q',s).then(ok,no);
    return(...a)=>{ if(k==='single'||k==='maybeSingle')s.single=true; if(k==='eq')(s.eq=s.eq||[]).push(a); if(k==='update')s.update=a[0]; if(k==='insert'||k==='upsert'||k==='delete')s.write=k; return px; }; }}; const px=new Proxy({},h); return px;};
  const ch={on(){return ch},subscribe(){return ch},unsubscribe(){},track(){}};
  return {auth:{getSession:async()=>({data:{session}}),getUser:async()=>({data:{user:session.user}}),onAuthStateChange:()=>({data:{subscription:{unsubscribe(){}}}}),signOut:async()=>({}),mfa:{getAuthenticatorAssuranceLevel:async()=>({data:{}})}},
    from, rpc:(fn,a)=>{const s={rpc:fn};const px=new Proxy({},{get(_,k){return k==='then'?(ok,no)=>Promise.resolve({data:null,error:null}).then(ok,no):()=>px}});return px;}, channel:()=>ch, removeChannel(){}, realtime:{setAuth(){}},
    storage:{from:()=>({createSignedUrl:async()=>({data:null}),getPublicUrl:()=>({data:{publicUrl:''}}),list:async()=>({data:[]})})},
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
  return rt.fulfill({ json: { data: s.single ? data[0] ?? null : data, error: null } });
});
dash.on('dialog', (x) => x.accept());
await dash.goto(`${URL0}/dashboard.html?goto=rental&id=${draft.id}`);
await dash.waitForSelector('#rentalQuote strong');
is('the email button opens the request, filled in', (await dash.inputValue('#rf_email')) === ME && (await dash.locator('[name=item]:checked').count()) === 2 && (await dash.inputValue('#rf_pickup')) === '2030-07-05T12:00');
await dash.fill('#rf_name', 'Riley Test'); await dash.fill('#rf_delivery_fee', '50'); await dash.fill('#rf_delivery_address', '1 Test St, Brooklyn'); await dash.fill('#rf_deposit', '300');
await dash.waitForFunction(() => /Total \$434/.test(document.querySelector('#rentalQuote').innerText));
is('dashboard total: $384 + $50 delivery', true); await shot(dash, '2-dashboard-form', false);
mails = []; await dash.click('#kpiModalSubmit'); await dash.waitForSelector('[data-rental-copy]');
const link = await dash.getAttribute('[data-rental-copy]', 'data-rental-copy');
is('"Send rental form" emails the renter and gives a copyable link', mails.length === 1 && mails[0].to === ME && mails[0].html.includes(link));
is('the finished dialog says Done, not Send again', (await dash.innerText('#kpiModalSubmit')).toLowerCase() === 'done'); await shot(dash, '3-dashboard-sent', false); await dash.click('#kpiModalSubmit');
const token = link.slice(-48);

// ---- the renter signs
await phone.goto(`${URL0}/sign.html?rental=${token}`); await phone.waitForSelector('#rentalForm');
const t0 = Date.now(), txt = await phone.innerText('.rental');
is('he sees rates, days, total, deposit and both dates', ['$132/day × 2 days', '$60/day × 2 days', '$434', '$300', 'Jul 5, 2030', 'Jul 7, 2030', '1 Test St'].every((x) => txt.includes(x)), txt.slice(0, 400));
is('he reads all five clauses with the late fee filled in', D.TERMS.every(([h, t]) => txt.toLowerCase().includes(h.toLowerCase()) && txt.includes(t.replace('${LATE_FEE}', '$192'))));
is('only phone, payment and name can be edited', (await phone.locator('.rental input').count()) === 5 && (await phone.locator('.rental textarea, .rental select, .rental [contenteditable]').count()) === 0);
is('sign page fits a phone; inputs are 16px (no zoom)', await fits(phone) && (await phone.evaluate(() => parseFloat(getComputedStyle(document.querySelector('#rName')).fontSize))) >= 16);
await shot(phone, '4-sign');
await phone.tap('#rBtn'); is('no phone: told so', /phone number/.test(await phone.innerText('#rMsg')));
await phone.fill('#rPhone', '718 555 0100'); await phone.tap('#rBtn'); is('no payment: told so', /how you will pay/.test(await phone.innerText('#rMsg')));
await phone.locator('.pay label', { hasText: 'Zelle' }).tap(); await phone.tap('#rBtn'); is('no name: told so', /full name/.test(await phone.innerText('#rMsg')));
// Keith changes the price while he is looking at it
await call({ action: 'send', id: draft.id, name: 'Riley Test', email: ME, items: ['wave8_pair', 'jackery'], pickup: '2030-07-05T12:00', return: '2030-07-07T12:00', delivery_fee: 60, delivery_address: '1 Test St, Brooklyn', deposit: 300 }, STAFF);
is('an old link dies when a new form is sent', (await call({ action: 'view', token })).status === 404);
const token2 = (await q('select token from agreement_links where agreement_id=$1', [draft.id]))[0].token;
is('an out-of-date screen cannot sign new terms', (await call({ action: 'sign', token: token2, rev: 1, name: 'Riley Test', phone: '7185550100', payment: 'Zelle' })).body.code === 'RENTAL_CHANGED');
await phone.goto(`${URL0}/sign.html?rental=${token2}`); await phone.waitForSelector('#rentalForm');
await phone.fill('#rPhone', '718 555 0100'); await phone.locator('.pay label', { hasText: 'Zelle' }).tap(); await phone.fill('#rName', 'Riley Q. Test');
mails = []; await phone.tap('#rBtn'); await phone.waitForSelector('.state.ok');
is('signed on the phone, with no login, PDF or printing', /Signed\. Thank you/.test(await phone.innerText('.state.ok'))); console.log(`      (scripted phone time from first view to signed: ${((Date.now() - t0) / 1000).toFixed(1)}s)`);
await shot(phone, '5-signed');
is('both sides are emailed the full terms', mails.length === 2 && [ME, 'owner@example.test'].every((a) => mails.some((m) => m.to === a)) && mails.every((m) => D.TERMS.every(([, t]) => m.html.includes(D.esc(t.replace('${LATE_FEE}', '$192'))))));
const [s] = await q('select * from agreements where id=$1', [draft.id]);
is('saved exactly: items, prices, terms, name, phone, payment, time', s.status === 'signed' && s.signed_snapshot.lines.length === 2 && s.signed_snapshot.money.total === 444 && s.signed_snapshot.terms.length === 5
  && s.signed_snapshot.signed.name === 'Riley Q. Test' && s.signed_snapshot.signed.phone === '718 555 0100' && s.signed_snapshot.signed.payment_method === 'Zelle' && s.signed_snapshot.signed.ip === '203.0.113.9');
is('signing twice changes nothing', (await call({ action: 'sign', token: token2, rev: 2, name: 'Someone Else', phone: '7185550199', payment: 'Cash' })).body.code === 'RENTAL_SIGNED');
await db.query(`update equipment_inventory set daily_rate = 999 where serial_number='A006'`);
is('a later price change does not touch the signed copy', /\$60\/day/.test((await call({ action: 'view', token: token2 })).body.summary)); await db.query(`update equipment_inventory set daily_rate = 60 where serial_number='A006'`);
is('nobody can edit what was signed', /is signed/.test(await throws(() => db.query('update agreements set total_amount = 1 where id=$1', [draft.id]))) && /is signed/.test(await throws(() => db.query(`update agreements set signed_snapshot = '{}' where id=$1`, [draft.id]))));
is('a sub admin cannot countersign', (await call({ action: 'countersign', id: draft.id }, { id: JANELLE, name: 'Janelle', is_owner: false, is_master: false })).status === 403);

// ---- countersign, pickup, return, from the dashboard
const rowBtn = (w) => dash.locator(`#agrTable [data-rental-do="${w}"][data-id="${draft.id}"]`);
await dash.goto(`${URL0}/dashboard.html?goto=rental&id=${draft.id}`); await dash.waitForSelector('#kpiModalBody [data-rental-do=countersign]'); await shot(dash, '6-countersign', false);
mails = []; await dash.click('#kpiModalBody [data-rental-do=countersign]'); await rowBtn('picked_up').waitFor();
is('one click countersigns; both get the final copy', mails.length === 2 && mails.every((m) => m.html.includes(D.OWNER) && !m.html.includes('not signed yet')) && /confirmed/i.test(mails.find((m) => m.to === ME).subject));
await phone.reload(); await phone.waitForSelector('.state.ok'); is('his link now shows it confirmed', /Both sides have signed/.test(await phone.innerText('.state.ok')) && (await phone.innerText('.rental')).includes(D.OWNER));
await rowBtn('picked_up').click(); await rowBtn('returned').waitFor(); await rowBtn('returned').click(); await dash.waitForFunction((id) => !document.querySelector(`#agrTable [data-rental-do][data-id="${id}"]`), draft.id);
is('picked up, then returned, frees the gear', (await q('select status, returned_at from agreements where id=$1', [draft.id]))[0].status === 'completed' && (await call({ action: 'quote', ...base, items: ['wave8_pair'], pickup: '2030-07-05T12:00', return: '2030-07-07T12:00' }, STAFF)).body.conflicts.length === 0);
await shot(dash, '7-list', false);
mailDown = true; r = await call({ action: 'send', ...base, items: ['krk5'], email: 'down@example.test' }, STAFF);
is('email down: the form is still made, and says so', r.status === 200 && r.body.emailed === false && !!r.body.link);
r = await call({ action: 'sign', token: r.body.link.slice(-48), rev: 1, name: 'Down Test', phone: '7185550100', payment: 'Cash' });
is('email down: the signature is still saved', r.status === 200 && r.body.customer_emailed === false && (await q(`select client_signed_at from agreements where customer_email='down@example.test'`))[0].client_signed_at !== null);
r = await call({ action: 'request', ...base, email: 'nye@example.test', items: ['cdj_trio'], pickup: '2030-12-31T10:00', return: '2031-01-01T10:00' });
is('a request for booked dates tells the public nothing about who has it', r.status === 200 && JSON.stringify(r.body) === '{"ok":true}', r.body);
const real = errs.filter((m) => !/ServiceWorker|Leaflet|fetch/i.test(m)); is('no page errors on any page', !real.length, real.slice(0, 5));

await browser.close(); srv.close(); await db.close();
console.log(`\n${n - failed} of ${n} passed`); process.exit(failed ? 1 : 0);
