-- merge_actors() end to end on the real schema, thrown away. Run after changing it, or after adding a table that points at actors:
--   SBP_REF=yaytdosxfhcqatmhctzk python db.py supabase/checks/merge_actors_test.sql      (every row must read PASS)
begin;
create temp table t_out (n serial, what text, ok boolean, got text);
create temp table t_ids (k text primary key, id uuid);
select set_config('request.jwt.claims', json_build_object('sub', (select id from public.profiles where is_owner), 'role', 'authenticated')::text, true);
create function pg_temp.tot() returns text language sql as $$ select concat_ws(' | ', (select sum(amount) from public.expenses), (select sum(amount) from public.income), (select count(*) from public.expenses where vendor_actor_id is not null),
  (select count(*) from public.income where actor_id is not null), (select sum(amount) from public.third_party_donations), (select count(*) from public.sponsorships where actor_id is not null), (select count(*) from public.task_assignments), (select count(distinct (event_id)) from public.event_participants)) $$;
create function pg_temp.dangling() returns text language plpgsql as $$ declare r record; n bigint; s text := ''; begin
  for r in select c.conrelid::regclass::text t, a.attname::text col from pg_constraint c join pg_attribute a on a.attrelid = c.conrelid and a.attnum = c.conkey[1] where c.contype = 'f' and c.confrelid = 'public.actors'::regclass loop
    execute format('select count(*) from %s where %I in (select id from public.actors where merged_into is not null)', r.t, r.col) into n; if n > 0 then s := s || r.t || '.' || r.col || '=' || n || ' '; end if; end loop;
  select count(*) into n from public.events e, public.actors a where a.merged_into is not null and e.recap_videos::text like '%' || a.id || '%'; if n > 0 then s := s || 'recap=' || n; end if;
  return s; end $$;

-- a pair with everything that can clash
with a as (insert into public.actors (display_name, kind, email, notes) values ('ZZ Merge Keep', 'person', 'keep@example.com', 'kept note') returning id) insert into t_ids select 'k', id from a;
with a as (insert into public.actors (display_name, kind, email, phone, soundcloud, notes, tax_1099_status, tax_1099_note, socials) values ('ZZ Merge Drop', 'person', 'drop@example.com', '555', 'https://soundcloud.com/zz', 'drop note', 'exempt', 'why', '{"x":"y"}') returning id) insert into t_ids select 'd', id from a;
with a as (insert into public.events (name, slug, series, type, event_date, status) values ('ZZ Both', 'zz-both', 'Bookings', 'gig', current_date + 30, 'planning') returning id) insert into t_ids select 'e1', id from a;
with a as (insert into public.events (name, slug, series, type, event_date, status) values ('ZZ Drop only', 'zz-drop', 'Bookings', 'gig', current_date + 31, 'planning') returning id) insert into t_ids select 'e2', id from a;
create function pg_temp.i(text) returns uuid language sql as $$ select id from t_ids where k = $1 $$;
insert into public.event_participants (event_id, actor_id, role, fee) values (pg_temp.i('e1'), pg_temp.i('k'), 'dj', 100), (pg_temp.i('e1'), pg_temp.i('d'), 'host', 250), (pg_temp.i('e2'), pg_temp.i('d'), 'dj', 80);
insert into public.actor_roles (actor_id, role) values (pg_temp.i('k'), 'dj'), (pg_temp.i('d'), 'dj'), (pg_temp.i('d'), 'host');
insert into public.venue_contacts (venue_id, actor_id, function, notes) select v.id, a.id, 'booking', a.k from (select id from public.venues where deleted_at is null order by id limit 1) v, t_ids a where a.k in ('k', 'd');
insert into public.vendor_contacts (vendor_actor_id, contact_actor_id) values (pg_temp.i('k'), pg_temp.i('d'));
update public.events set recap_videos = jsonb_build_array(jsonb_build_object('url', 'u', 'artist_id', pg_temp.i('d'), 'artist_ids', jsonb_build_array(pg_temp.i('d'), pg_temp.i('k')))) where id = pg_temp.i('e2');
insert into public.event_photos (event_id, storage_path, artist_ids) select pg_temp.i('e2'), 'zz', array[pg_temp.i('d'), pg_temp.i('k')];
create temp table t_check as select public.merge_actors(pg_temp.i('k'), pg_temp.i('d'), true) j;
insert into t_out (what, ok, got) select 'the preview counts, and writes nothing', j -> 'moves' ->> 'event_participants.actor_id' = '2' and jsonb_array_length(j -> 'shared_events') = 1 and exists (select 1 from public.actors where id = pg_temp.i('d') and deleted_at is null) and (select count(*) from public.event_participants where actor_id = pg_temp.i('d')) = 2, j::text from t_check;
create temp table t_did as select public.merge_actors(pg_temp.i('k'), pg_temp.i('d')) j;
insert into t_out (what, ok, got) select 'the merge moved what the preview said', (select j -> 'moves' from t_did) = (select j -> 'moves' from t_check), (select j::text from t_did);
insert into t_out (what, ok, got) select 'same event twice: one line, both roles, own fee kept, other fee written down', count(*) = 1 and bool_and(fee = 100 and roles @> array['dj', 'host'] and notes like '%$250%'), string_agg(roles::text || fee || coalesce(notes, ''), ';') from public.event_participants where event_id = pg_temp.i('e1');
insert into t_out (what, ok, got) select 'the other event moved over', count(*) = 1, null from public.event_participants where event_id = pg_temp.i('e2') and actor_id = pg_temp.i('k');
insert into t_out (what, ok, got) select 'blanks filled, clashes in the notes, 1099 ruling carried', email = 'keep@example.com' and phone = '555' and soundcloud is not null and socials ->> 'x' = 'y' and tax_1099_status = 'exempt' and tax_1099_note = 'why' and notes like '%Other email: drop@example.com%' and notes like '%Other name: ZZ Merge Drop%' and notes like 'kept note%drop note%', notes from public.actors where id = pg_temp.i('k');
insert into t_out (what, ok, got) select 'roles and venues once each', (select count(*) from public.actor_roles where actor_id = pg_temp.i('k')) = 2 and (select count(*) from public.venue_contacts where actor_id = pg_temp.i('k')) = 1 and not exists (select 1 from public.vendor_contacts where vendor_actor_id = contact_actor_id), null;
insert into t_out (what, ok, got) select 'artist tags once each', artist_ids = array[pg_temp.i('k')] and (select recap_videos -> 0 -> 'artist_ids' = jsonb_build_array(pg_temp.i('k')) and recap_videos -> 0 ->> 'artist_id' = pg_temp.i('k')::text from public.events where id = pg_temp.i('e2')), artist_ids::text from public.event_photos where storage_path = 'zz';
insert into t_out (what, ok, got) select 'the other one is archived and says where it went', deleted_at is not null and merged_into = pg_temp.i('k'), null from public.actors where id = pg_temp.i('d');

-- refusals
create function pg_temp.refuse(a uuid, b uuid, want text) returns void language plpgsql as $$ begin begin perform public.merge_actors(a, b); insert into t_out (what, ok) values ('refused: ' || want, false); exception when others then insert into t_out (what, ok, got) values ('refused: ' || want, sqlerrm ilike '%' || want || '%', sqlerrm); end; end $$;
select pg_temp.refuse(pg_temp.i('k'), (select id from public.actors where user_id is not null and deleted_at is null and kind = 'person' order by id limit 1), 'has a login');
select pg_temp.refuse(pg_temp.i('k'), (select id from public.actors where kind = 'org' and deleted_at is null order by id limit 1), 'is an org');
select pg_temp.refuse(pg_temp.i('k'), pg_temp.i('d'), 'archived');
select pg_temp.refuse(pg_temp.i('k'), pg_temp.i('k'), 'two different');

-- every real actor without a login, folded into one: no table may refuse, nothing may be left behind, no money may change
create temp table t_before as select pg_temp.tot() v;
do $$ declare r record; o uuid; begin
  select id into o from public.actors where kind = 'org' and deleted_at is null order by created_at limit 1;
  for r in select id, kind from public.actors where deleted_at is null and user_id is null and id not in (o, pg_temp.i('k')) order by created_at loop
    perform public.merge_actors(case when r.kind = 'org' then o else pg_temp.i('k') end, r.id); end loop; end $$;
insert into t_out (what, ok, got) select 'all real actors merge without an error', count(*) > 50, count(*)::text from public.actors where merged_into is not null;
insert into t_out (what, ok, got) select 'nothing still points at a merged actor', pg_temp.dangling() = '', pg_temp.dangling();
insert into t_out (what, ok, got) select 'money and links add up the same', v = pg_temp.tot(), v || ' -> ' || pg_temp.tot() from t_before;

select set_config('request.jwt.claims', json_build_object('sub', (select id from public.profiles where role = 'sub_admin' and deleted_at is null limit 1), 'role', 'authenticated')::text, true);
select pg_temp.refuse(pg_temp.i('k'), (select id from public.actors where user_id is not null and deleted_at is null limit 1), 'Only a master admin');
insert into t_out (what, ok) select 'anon cannot call it', not has_function_privilege('anon', 'public.merge_actors(uuid, uuid, boolean)', 'execute');
select case when ok then 'PASS' else 'FAIL' end r, what, case when ok then null else got end got from t_out order by n;
rollback;
