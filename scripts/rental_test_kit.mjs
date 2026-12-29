// Shared by test_rental_flow.mjs and test_rental_money.mjs: a throwaway Postgres, the real migrations and edge functions, and browsers that
// open the real pages. Touches nothing real.
// REAL: migrations 313-316, supabase/functions/rental (all but index.ts) and invoice-doc (all of it), the four pages, dashboard.html.
// FROM PROD (schema only): scripts/fixtures/rental_prod_shapes.sql, the money tables and views. FAKE: Resend (captured), the Supabase client.
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';

export const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const dep = async (n) => {
  for (const base of [ROOT, process.env.RENTAL_TEST_DEPS].filter(Boolean)) {
    try { return await import(pathToFileURL(createRequire(path.join(base, 'x.js')).resolve(n)).href); } catch { /* next */ }
  }
  console.error(`${n} not found: npm i it somewhere and set RENTAL_TEST_DEPS to that folder`); process.exit(2);
};
const { PGlite } = await dep('@electric-sql/pglite');
const pw = await dep('playwright-core'); const chromium = pw.chromium || pw.default.chromium;
// Laid out the way scripts/deploy_edge_function.py ships it: the function's own files plus everything in shared.txt, side by side.
const STAGE = fs.mkdtempSync(path.join(os.tmpdir(), 'rental-fn-'));
function stage(name) {
  const from = path.join(ROOT, 'supabase/functions', name), to = path.join(STAGE, name); fs.mkdirSync(to);
  for (const f of fs.readdirSync(from).filter((x) => x.endsWith('.ts'))) fs.copyFileSync(path.join(from, f), path.join(to, f));
  if (fs.existsSync(path.join(from, 'shared.txt'))) for (const l of fs.readFileSync(path.join(from, 'shared.txt'), 'utf8').split(/\r?\n/).filter((x) => x && !x.startsWith('#'))) fs.copyFileSync(path.join(from, '..', l), path.join(to, path.basename(l)));
  return (f) => import(pathToFileURL(path.join(to, f)).href);
}
fs.writeFileSync(path.join(STAGE, 'package.json'), '{"type":"module"}');
const mod = stage('rental');
const { handle } = await mod('handler.ts');
export const M = await mod('math.ts'), R = await mod('rental-rules.js'), D = await mod('doc.ts');
export const shots = process.argv.includes('--shots') ? process.argv[process.argv.indexOf('--shots') + 1] : null;
if (shots) fs.mkdirSync(shots, { recursive: true });

let failed = 0, n = 0;
export const is = (name, ok, extra = '') => { n++; if (!ok) failed++; console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${ok || extra === '' ? '' : '  -> ' + (typeof extra === 'string' ? extra : JSON.stringify(extra))}`); };
export const throws = async (f) => { try { await f(); return ''; } catch (e) { return e.message; } };

// ------------------------------------------------------------------ database
export const db = new PGlite();
export const OWNER = '00000000-0000-4000-8000-000000000001', JANELLE = '00000000-0000-4000-8000-000000000002', KEITH = '00000000-0000-4000-8000-0000000000a1';
await db.exec(`
create role anon; create role authenticated; create role service_role bypassrls;
create schema auth; grant usage on schema auth, public to anon, authenticated, service_role;
create function auth.uid() returns uuid language sql stable as $$ select nullif(current_setting('request.uid', true), '')::uuid $$;
create function gen_random_bytes(int) returns bytea language sql volatile as $$ select decode(substr(replace(gen_random_uuid()::text||gen_random_uuid()::text||gen_random_uuid()::text||gen_random_uuid()::text,'-',''),1,$1*2),'hex') $$;
alter default privileges in schema public grant all on tables to anon, authenticated, service_role;
create table profiles (id uuid primary key, email text, full_name text, role text, is_owner boolean default false, deleted_at timestamptz, staff_role text default 'full', financial_access text default 'released');
create function is_admin() returns boolean language sql stable security definer set search_path=public as $$ select coalesce((select role in ('master_admin','sub_admin') and deleted_at is null from profiles where id = auth.uid()), false) $$;
create function is_master_admin() returns boolean language sql stable security definer set search_path=public as $$ select coalesce((select role = 'master_admin' and deleted_at is null from profiles where id = auth.uid()), false) $$;
create function financial_access() returns text language sql stable security definer set search_path=public as $$ select coalesce((select case when role = 'master_admin' then 'all' when role = 'sub_admin' then financial_access else 'none' end from profiles where id = auth.uid() and deleted_at is null), 'none') $$;
create table audit_log (id bigserial primary key, table_name text not null, row_id text not null, action text not null, actor_id uuid, old_data jsonb, new_data jsonb);
create function audit_trigger_function() returns trigger language plpgsql security definer set search_path=public as $$ begin
  insert into audit_log (table_name,row_id,action,actor_id,old_data,new_data) values (tg_table_name, coalesce(to_jsonb(new)->>'id', to_jsonb(old)->>'id'), tg_op, auth.uid(), to_jsonb(old), to_jsonb(new)); return coalesce(new, old); end $$;
set check_function_bodies = off;`);
await db.exec(fs.readFileSync(path.join(ROOT, 'scripts/fixtures/rental_prod_shapes.sql'), 'utf8'));
await db.exec(`set check_function_bodies = on;
alter table events alter slug set default gen_random_uuid()::text;
create unique index idx_actor_roles_unique on actor_roles(actor_id, role);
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
do $$ declare t text; begin
  foreach t in array array['income','expenses'] loop execute format('alter table %I enable row level security; create policy s on %I for select using (can_see_event_financials(event_id)); create policy w on %I for all using (is_master_admin()) with check (is_master_admin())', t, t, t);
    execute format('create trigger audit_%s after insert or update or delete on %I for each row execute function audit_trigger_function()', t, t); end loop;
  foreach t in array array['invoices','invoice_lines','invoice_payments','invoice_events','invoice_settings'] loop execute format('alter table %I enable row level security; create policy s on %I for all using (can_see_financials()) with check (can_see_financials())', t, t); end loop;
end $$;
revoke all on v_tax_year, v_pl_monthly, v_pl_summary, v_pl_monthly_vs_budget, v_cash_position, v_receivables, v_payables, v_invoices_list, v_contractor_1099 from anon;
insert into profiles values ('${OWNER}','owner@example.test','Keith','master_admin',true,null,'full','all'), ('${JANELLE}','j@example.test','Janelle','sub_admin',false,null,'full','released');
insert into actors (id, display_name, user_id, email) values ('${KEITH}', 'Berky', '${OWNER}', 'berky@example.test');
insert into actors (display_name) values ('Casey Crew');
insert into invoice_settings (id) values (true); insert into invoice_counters values (extract(year from now())::int, 4);
insert into income (date, amount, category, ledger) values ('2026-11-01', 1000, 'DJ fees', 'come_with'), ('2026-11-02', 300, 'Consulting', 'consulting');
insert into expenses (date, amount, category, event_na) values ('2026-11-01', 200, 'Operations', true);
insert into equipment_inventory (serial_number,name,status,daily_rate,part) values
 ('D002','Pioneer XDJ-AZ','retired',220,null),('D003','CDJ A','retired',220,null),('D006','CDJ C','available',220,'device'),('D007','CDJ D','available',220,'device'),('D008','CDJ E','available',220,'device'),
 ('D009','CDJ F','rented',220,'device'),('D010','V10','available',null,'device'),('D001','FLX4','available',null,null),('D005','Technics','available',null,null),
 ('S003','Sub','available',null,'device'),('S005','KRK','available',null,'device'),('S007','Wave C','available',72,'device'),('S008','Wave D','available',72,'device'),('A006','Generator','available',null,null),
 (null,'Pioneer CDJ-3000 (Pair)','retired',440,null),(null,'Pioneer CDJ-3000 (Pair)','available',440,'listing'),(null,'Alpha Theta Wave 8 Speaker (Pair)','available',132,'listing'),
 ('C001','DJI Osmo Pocket 3','available',null,null),('M004','Focusrite Scarlett','available',null,'device'),(null,'Alpha Theta Wave 8 Speaker (Pair)','retired',132,null),(null,'DJ Headphones','available',28,'headphones');
insert into agreements (agreement_type,status,total_amount,subtotal) values ('rental','draft',144,144);   -- the July draft that exists in prod
insert into events (name,event_date,status) values ('NYE show','2030-12-31','planning');
insert into equipment_usage (equipment_id,event_id) select e.id, (select id from events) from equipment_inventory e where serial_number in ('D006','D007','D008','D010');`);
for (const m of ['313_rental_flow', '314_rental_tax_log_id', '315_rental_split_invoices', '316_filming_editing']) await db.exec(fs.readFileSync(path.join(ROOT, `supabase/migrations/${m}.sql`), 'utf8'));

let chain = Promise.resolve();              // PGlite is one connection: everything that switches role takes its turn
export const turn = (f) => { const p = chain.then(f); chain = p.catch(() => {}); return p; };
export const q = async (s, a = []) => (await db.query(s, a)).rows;
export const one = async (s, a = []) => (await q(s, a))[0];
const rpc = async (fn, args = {}) => {
  const k = Object.keys(args).filter((x) => args[x] !== undefined);
  const vals = k.map((x) => (args[x] && typeof args[x] === 'object' && !Array.isArray(args[x]) ? JSON.stringify(args[x]) : args[x] && Array.isArray(args[x]) && typeof args[x][0] === 'object' ? JSON.stringify(args[x]) : args[x]));
  await db.query('set role service_role');
  try { return (await db.query(`select to_jsonb(${fn}(${k.map((x, i) => `${x} => $${i + 1}`).join(', ')})) as r`, vals)).rows[0]?.r; } finally { await db.query('reset role'); }
};
export { rpc };
export const as = async (role, uid, sql, vals = []) => {
  await db.query(`select set_config('request.uid', $1, false)`, [uid || '']); await db.query(`set role ${role}`);
  try { return (await db.query(sql, vals)).rows; } finally { await db.query('reset role'); await db.query(`select set_config('request.uid', '', false)`); }
};
// A small PostgREST: runs a recorded chain of supabase-js calls as the given role, and refuses columns that do not exist.
const colsOf = {};
async function rest(table, ops, role, uid) {
  if (!colsOf[table]) colsOf[table] = (await q(`select column_name c from information_schema.columns where table_schema='public' and table_name=$1`, [table])).map((x) => x.c);
  if (!colsOf[table].length) return { data: ops.some(([k]) => /single/i.test(k)) ? null : [], error: null };
  const get = (k) => ops.find(([x]) => x === k)?.[1], v = [], w = [], P = (x) => { v.push(x); return `$${v.length}`; };
  for (const [k, a] of ops) {
    const op = { eq: '=', neq: '<>', gt: '>', gte: '>=', lt: '<', lte: '<=' }[k];
    if (op) w.push(`${a[0]} ${op} ${P(a[1])}`); else if (k === 'is') w.push(`${a[0]} is ${a[1]}`); else if (k === 'in') w.push(`${a[0]}::text = any(${P(a[1].map(String))})`);
    else if (k === 'not' && a[1] === 'is') w.push(`${a[0]} is not ${a[2]}`);
  }
  const where = w.length ? ' where ' + w.join(' and ') : '', single = !!(get('single') || get('maybeSingle')), body = get('insert')?.[0] ?? get('update')?.[0];
  let depth = 0; for (const c of [...(get('select')?.[0] || '*')].reduce((o, ch) => { if (ch === '(') depth++; if (ch === ')') depth--; if (ch === ',' && !depth) o.push(''); else o[o.length - 1] += ch; return o; }, [''])) {
    const c1 = c.trim(); if (/^\w+$/.test(c1) && !colsOf[table].includes(c1)) return { data: null, error: { message: `column ${table}.${c1} does not exist` } };
  }
  let sql;
  if (get('insert')) { const c = Object.keys(Array.isArray(body) ? body[0] : body); sql = `insert into ${table} (${c}) select ${c} from jsonb_populate_recordset(null::${table}, ${P(JSON.stringify([].concat(body)))}::jsonb) returning *`; }
  else if (get('update')) { const c = Object.keys(body); sql = `update ${table} t0 set ${c.map((x) => `${x} = r.${x}`)} from jsonb_populate_record(null::${table}, ${P(JSON.stringify(body))}::jsonb) r${where.replace(/(where | and )(\w+)/g, '$1t0.$2')} returning t0.*`; }
  else if (get('delete')) sql = `delete from ${table}${where} returning *`;
  else {
    const o = ops.filter(([k]) => k === 'order').map(([, a]) => `${a[0]}${a[1]?.ascending === false ? ' desc' : ''}`), embed = table === 'agreements' && role === 'authenticated'
      ? `, (select jsonb_build_object('display_name', x.display_name, 'email', x.email) from actors x where x.id = t0.actor_id) actor, null::text event, (select coalesce(jsonb_agg(jsonb_build_object('token', l.token, 'expires_at', l.expires_at)), '[]') from agreement_links l where l.agreement_id = t0.id) links` : '';
    sql = `select t0.*${embed} from ${table} t0${where}${o.length ? ' order by ' + o : ''}`;
  }
  try { const rows = await as(role, uid, /^select/.test(sql) ? `select to_jsonb(z) j from (${sql}) z` : `with z as (${sql}) select to_jsonb(z) j from z`, v), data = rows.map((x) => x.j); return { data: single ? data[0] ?? null : data, error: null }; }
  catch (e) { return { data: null, error: { message: e.message } }; }
}

// ------------------------------------------------------------------ functions
export const mail = { out: [], down: false };
export const STAFF = { id: OWNER, name: 'Keith', is_owner: true, is_master: true, sees_money: true };
export const JAN = { id: JANELLE, name: 'Janelle', is_owner: false, is_master: false, sees_money: false };
export const call = (body, staff = null) => turn(() => handle(body, { rpc, staff: async () => staff, site: 'https://comewith.org', ip: '203.0.113.9', agent: 'test',
  email: async (m) => { if (mail.down) throw new Error('mail is down'); mail.out.push(m); } }));
// invoice-doc whole, with its two npm imports swapped for stand-ins
globalThis.__rest = (t, ops) => turn(() => rest(t, ops, 'service_role', null));
fs.mkdirSync(path.join(STAGE, 'fake'));
fs.writeFileSync(path.join(STAGE, 'fake/sb.js'), `export const createClient=()=>({auth:{getUser:async()=>({data:{user:null}})},from:(t)=>{const ops=[];const px=new Proxy({},{get(_,k){return k==='then'?(ok,no)=>globalThis.__rest(t,ops).then(ok,no):(...a)=>{ops.push([k,a]);return px;}}});return px;}});`);
fs.writeFileSync(path.join(STAGE, 'fake/resend.js'), 'export class Resend{}');
const invMod = stage('invoice-doc'), ix = path.join(STAGE, 'invoice-doc/index.ts');
fs.writeFileSync(ix, fs.readFileSync(ix, 'utf8').replace('npm:@supabase/supabase-js@2', '../fake/sb.js').replace('npm:resend@4', '../fake/resend.js'));
let invoiceFn; globalThis.Deno = { env: { get: () => 'x' }, serve: (f) => { invoiceFn = f; } };
await invMod('index.ts');
export const invoiceDoc = async (b) => { const r = await invoiceFn(new Request('http://x', { method: 'POST', body: JSON.stringify(b) })); return { status: r.status, body: await r.json() }; };

// ------------------------------------------------------------------ pages
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.png': 'image/png' };
const srv = http.createServer((rq, rs) => {
  const f = path.join(ROOT, decodeURIComponent(new URL(rq.url, 'http://x').pathname));
  if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { rs.writeHead(404).end(); return; }
  rs.writeHead(200, { 'Content-Type': TYPES[path.extname(f)] || 'application/octet-stream' }).end(fs.readFileSync(f));
});
await new Promise((ok) => srv.listen(0, ok)); export const URL0 = `http://localhost:${srv.address().port}`;
const browser = await chromium.launch({ channel: 'msedge', headless: true });
export const errs = [];
export async function open(opts, staff) {
  const c = await browser.newContext(opts); const p = await c.newPage(); p.setDefaultTimeout(15000);
  p.on('pageerror', (e) => errs.push(e.message));
  await p.route('**/functions/v1/**', async (rt) => {
    if (rt.request().method() === 'OPTIONS') return rt.fulfill({ status: 200, headers: { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Headers': '*' } });
    const b = rt.request().postDataJSON(), x = /invoice-doc/.test(rt.request().url()) ? await invoiceDoc(b) : await call(b, staff);
    return rt.fulfill({ status: x.status, headers: { 'Access-Control-Allow-Origin': '*' }, contentType: 'application/json', body: JSON.stringify(x.body) });
  });
  return p;
}
export const PHONE = { viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 2 };
export const fits = async (p) => p.evaluate(() => document.documentElement.scrollWidth <= innerWidth);
export const shot = (p, name, full = true) => (shots ? p.screenshot({ path: path.join(shots, name + '.png'), fullPage: full }) : null);
const FAKE = `export function createClient(){
  const post=async(p,b)=>(await fetch('/__sb/'+p,{method:'POST',body:JSON.stringify(b||{})})).json();
  const session={access_token:'t',user:{id:'${OWNER}',email:'owner@example.test'}};
  const from=(table)=>{const ops=[];const px=new Proxy({},{get(_,k){return k==='then'?(ok,no)=>post('q',{table,ops}).then(ok,no):(...a)=>{ops.push([k,a]);return px;}}});return px;};
  const ch={on(){return ch},subscribe(){return ch},unsubscribe(){},track(){}};
  return {auth:{getSession:async()=>({data:{session}}),getUser:async()=>({data:{user:session.user}}),onAuthStateChange:()=>({data:{subscription:{unsubscribe(){}}}}),signOut:async()=>({}),mfa:{getAuthenticatorAssuranceLevel:async()=>({data:{}})}},
    from, rpc:()=>{const px=new Proxy({},{get(_,k){return k==='then'?(ok,no)=>Promise.resolve({data:null,error:null}).then(ok,no):()=>px}});return px;}, channel:()=>ch, removeChannel(){}, realtime:{setAuth(){}},
    storage:{from:()=>({upload:async(p)=>{window.__up=(window.__up||[]).concat(p);return{data:{path:p},error:null}},remove:async()=>({}),createSignedUrl:async()=>({data:null}),getPublicUrl:()=>({data:{publicUrl:''}}),list:async()=>({data:[]})})},
    functions:{invoke:async(name,{body})=>{const r=await fetch('/functions/v1/'+name,{method:'POST',body:JSON.stringify(body)}); if(r.ok)return{data:await r.json(),error:null}; return{data:null,error:{message:'non-2xx',context:r}};}}};}`;
/** The real dashboard, signed in as Keith. Every read and write runs against this database as that user. */
export async function openDash(opts = { viewport: { width: 1200, height: 900 } }) {
  const dash = await open(opts, STAFF);
  await dash.route('**/@supabase/supabase-js@2/**', (rt) => rt.fulfill({ contentType: 'text/javascript', headers: { 'Access-Control-Allow-Origin': '*' }, body: FAKE }));
  await dash.route('**/__sb/q', async (rt) => {
    const { table, ops } = JSON.parse(rt.request().postData());
    if (table === 'module_registry') return rt.fulfill({ json: { error: null, data: [['agreements', 'Agreements'], ['income', 'Revenue'], ['expenses', 'Expenses'], ['invoices', 'Invoices'], ['equipment', 'Equipment']].map(([key, label], i) => ({ key, label, nav_group: 'Workflow', signed_off: true, built: true, master_only: false, default_roles: [], sort_order: i })) } });
    return rt.fulfill({ json: await turn(() => rest(table, ops, 'authenticated', OWNER)) });
  });
  dash.on('dialog', (x) => x.accept());
  return dash;
}
export async function finish() {
  const real = errs.filter((m) => !/ServiceWorker|Leaflet|fetch/i.test(m)); is('no page errors on any page', !real.length, real.slice(0, 5));
  await browser.close(); srv.close(); await db.close(); fs.rmSync(STAGE, { recursive: true, force: true });
  console.log(`\n${n - failed} of ${n} passed`); process.exit(failed ? 1 : 0);
}
