"""What can a NON-ADMIN login read? Run every close, and after any new table or view.

check_anon_exposure.py only tests a visitor with no login. This one acts as a real
DJ login, a listener login and anon, counts what each can read in every public table
and view, and fails on anything not listed in ALLOWED. Discovers objects from the schema.
Read-only: every probe is rolled back.

  SBP_REF=yaytdosxfhcqatmhctzk python scripts/check_signed_in_exposure.py
  ... --with supabase/migrations/NNN.sql   try a migration first (rolled back)
  ... --admins                             also print admin row counts, for before/after
"""
import json, re, subprocess, sys, tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PUBLIC = {'site_content', 'v_artist_content', 'v_artist_gigs', 'v_public_artists', 'v_public_event_photos',
          'v_public_events', 'v_public_events_hero', 'v_public_impact_report', 'v_public_link_items',
          'v_public_link_pages', 'v_public_recap', 'v_public_survey'}
# Row-level security limits these to the person's OWN rows. The two KPI views run as the
# caller, so a non-admin gets one row of zeroes / their own notes.
OWN = {'profiles', 'actors', 'actor_roles', 'event_participants', 'v_actor_full', 'v_guest_kpis', 'v_user_note_kpis',
       'chat_channels', 'chat_members', 'chat_messages', 'user_module_access', 'feedback_log', 'feedback_replies',
       'task_assignments', 'tasks', 'notifications', 'push_subscriptions'}
ALLOWED = {'anon': PUBLIC, 'listener': PUBLIC | OWN, 'dj': PUBLIC | OWN}
OWN_PREFIX = ('dj_', 'listener_')


# Staff with financial_access = 'none' (299) must get zero rows from these.
MONEY = re.compile(r'^(expenses|income|ticketing|sponsorships|third_party_donations|owner_advances|budget_lines|capital_contributions|'
                   r'invoice.*|rental_tax_log|rental_owners|rental_split|rental_payments|rental_payables|rental_film_crew|plan_.*|kpi_targets|ingest_.*|data_health_.*|v_pl_.*|v_plan_.*|v_capital|v_cash_position|v_contractor_1099|'
                   r'v_tax_year|v_owner_funded|v_payables|v_receivables|v_event_(money|contribution|forecast)|v_expense_health|'
                   r'v_income_invoiced|v_invoice.*|v_ingest_queue|v_pipeline|v_equipment_roi|v_data_health.*|v_metric_.*|'
                   r'v_kpi_(changed|computed|dashboard|prior|event_series|targets_current|content_recent))$')


def db(sql):
    with tempfile.TemporaryDirectory() as d:
        f = Path(d) / 'probe.sql'
        f.write_text(sql, encoding='utf-8')
        p = subprocess.run([sys.executable, str(ROOT / 'db.py'), str(f)], capture_output=True, text=True, encoding='utf-8')
    if p.returncode:
        sys.exit('query failed: ' + p.stderr[-900:])
    return json.loads(p.stdout)


def probe_sql(label, role, uid):
    claims = json.dumps({'sub': uid, 'role': role} if uid else {'role': role})
    return f"""
truncate _o; insert into _o select c.relname from pg_class c where c.relnamespace='public'::regnamespace
  and c.relkind in ('r','v','m','p') and has_any_column_privilege('{role}', c.oid, 'select');
select set_config('request.jwt.claims', '{claims}', true);
set local role {role};
do $p$ declare r record; n bigint; begin
  for r in select * from _o loop begin
    execute format('select count(*) from public.%I', r.o) into n;
    insert into _r values ('{label}', r.o, n, null);
  exception when insufficient_privilege then null; when others then insert into _r values ('{label}', r.o, -1, left(sqlerrm, 90)); end; end loop;
end $p$;
reset role;
select set_config('request.jwt.claims', '', true);
"""


def main():
    a = sys.argv[1:]
    setup = ''
    if '--with' in a:
        t = Path(a[a.index('--with') + 1]).read_text(encoding='utf-8')
        setup = re.sub(r'(?im)^\s*(begin|commit);\s*$', '', t)
    who = db("""select p.id, p.role, p.financial_access fin, a.display_name from profiles p left join actors a on a.user_id = p.id and a.deleted_at is null
                where p.deleted_at is null order by p.role, a.display_name nulls last""")
    cust = [w for w in who if w['role'] == 'customer']
    dj = next((w['id'] for w in cust if w['display_name']), None)
    li = next((w['id'] for w in cust if not w['display_name']), None)
    if not dj or not li:
        sys.exit('need one linked DJ login and one plain login to test with')
    jobs = [('dj', 'authenticated', dj), ('listener', 'authenticated', li), ('anon', 'anon', None)]
    nofin = next((w['id'] for w in who if w['role'] == 'sub_admin' and w['fin'] == 'none'), None)
    if nofin:
        jobs.append(('staff_no_financials', 'authenticated', nofin))
    if '--admins' in a:
        jobs += [(r, 'authenticated', next(w['id'] for w in who if w['role'] == r)) for r in ('master_admin', 'sub_admin')]
    # ONE transaction, roles one after another: with --with, parallel sessions deadlock on the
    # migration's own locks. lock_timeout keeps a trial from ever queueing up the live site.
    rows = db(f"""begin;
set local lock_timeout = '4s';
{setup}
create temp table _r(who text, o text, n bigint, e text) on commit drop;
create temp table _o(o text) on commit drop;
grant all on _r, _o to anon, authenticated;
{''.join(probe_sql(*j) for j in jobs)}
insert into _r select 'write:' || r.x, c.relname, 1, null from pg_class c, (values ('anon'), ('authenticated')) r(x)
 where c.relnamespace='public'::regnamespace and c.relkind in ('v','m') and has_table_privilege(r.x, c.oid, 'insert,update,delete');
select * from _r order by 1, 2;
rollback;
""")
    w = [{'o': r['o'], 'who': r['who'][6:]} for r in rows if r['who'].startswith('write:')]
    bad = 0
    for label, _, _ in jobs:
        got = {r['o']: r for r in rows if r['who'] == label}
        if label == 'staff_no_financials':
            leaks = [f"{k} ({v['n']} rows)" for k, v in got.items() if v['n'] != 0 and MONEY.match(k)]
            print(f"{'FAIL' if leaks else 'PASS'} {label}: no money objects readable" + ''.join('\n   ' + x for x in leaks))
            bad += len(leaks)
            continue
        if label not in ALLOWED:
            print('ADMIN', label, json.dumps({k: v['n'] for k, v in got.items()}, sort_keys=True))
            continue
        leaks = [f"{k} ({v['n']} rows{' ' + v['e'] if v['e'] else ''})" for k, v in got.items()
                 if v['n'] != 0 and k not in ALLOWED[label] and not (label != 'anon' and k.startswith(OWN_PREFIX))]
        if got.get('v_public_artists', {'n': 0})['n'] < 1:
            leaks.append('CONTROL FAILED: v_public_artists returned nothing, so this probe proves nothing')
        print(f"{'FAIL' if leaks else 'PASS'} {label}: {len(got)} objects read" + ''.join('\n   ' + x for x in leaks))
        bad += len(leaks)
    print(('FAIL' if w else 'PASS') + f' writable views: {len(w)}' + ''.join(f"\n   {x['o']} by {x['who']}" for x in w[:10]))
    sys.exit(1 if bad or w else 0)


main()
