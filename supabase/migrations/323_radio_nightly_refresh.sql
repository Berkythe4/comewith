-- 323_radio_nightly_refresh.sql
-- Keith, 2026-12-30: "Yes to nightly refresh." Every night from 5 AM New York time: pull RA, Ticketmaster and DICE,
-- find missing SoundCloud links, read songs. One small step per 5-minute tick (the edge runtime stops a call at ~150 s),
-- so a run is a ROW that remembers where it got to, not one long call.
-- pg_cron -> radio_refresh_kick() -> net.http_post -> radio-nightly, which answers at once and works in the background:
-- pull-dice makes its own calls through pg_net and must never wait behind the call that started it (214).
begin;

create table public.radio_refresh_runs (
  id uuid primary key default gen_random_uuid(),
  run_date date not null unique,
  step text not null default 'ra',
  attempts int not null default 0,
  busy_since timestamptz,
  status text not null default 'running' check (status in ('running', 'ok', 'partial', 'failed')),
  state jsonb not null default '{}'::jsonb,   -- what is left of the current step
  log jsonb not null default '[]'::jsonb,
  problems text[] not null default '{}',
  started_at timestamptz not null default now(),
  finished_at timestamptz
);
comment on table public.radio_refresh_runs is 'One row per nightly radio refresh (323). Written only by radio-nightly and radio_refresh_kick().';
alter table public.radio_refresh_runs enable row level security;
revoke all on public.radio_refresh_runs from anon, authenticated;
grant select on public.radio_refresh_runs to authenticated;
create policy radio_refresh_runs_read on public.radio_refresh_runs for select using (public.is_admin());

-- Take the open run for one step. Null = nothing to do, or a step is still working.
create function public.radio_refresh_claim() returns public.radio_refresh_runs
language plpgsql security definer set search_path = public as $$
declare r public.radio_refresh_runs;
begin
  update radio_refresh_runs set busy_since = now(),
         attempts = attempts + (busy_since is not null)::int   -- still busy after 6 minutes = that worker died: a used try
   where id = (select id from radio_refresh_runs where status = 'running' order by run_date desc limit 1)
     and (busy_since is null or busy_since < now() - interval '6 minutes')
  returning * into r;
  return r;
end $$;

-- What is left to do for everyone on a bill in the next 12 weeks: names with no SoundCloud link, and links whose songs
-- were never read, failed, or are 14+ days old (RA_SCAN_MAX_AGE_DAYS in dashboard.html).
create function public.radio_refresh_todo(p_kind text) returns text[]
language sql stable security definer set search_path = public as $$
  with d as (select (now() at time zone 'America/New_York')::date t), bill as (
    select distinct lower(btrim(l->>'name')) k from d, ra_events e, jsonb_array_elements(case when jsonb_typeof(e.lineup) = 'array' then e.lineup else '[]'::jsonb end) l
     where e.event_date between d.t and d.t + 84 and btrim(coalesce(l->>'name', '')) <> ''
    union select lower(btrim(name)) from ra_artists where ra_id like 'man:dj-%' or is_partner
  ), art as (
    select b.k, min(btrim(a.name)) nm, array_agg(distinct rtrim(split_part(replace(replace(lower(btrim(a.soundcloud)), 'http://', 'https://'), '://www.', '://'), '?', 1), '/')) filter (where btrim(coalesce(a.soundcloud, '')) <> '') sc
      from bill b join ra_artists a on lower(btrim(a.name)) = b.k group by b.k
  )
  select case p_kind
    when 'match' then (select coalesce(array_agg(nm order by nm), '{}') from art where sc is null)
    when 'scan' then (select coalesce(array_agg(u order by u), '{}') from (select distinct unnest(sc) u from art) x
      left join sc_artist_cache c on c.soundcloud = x.u where c.soundcloud is null or c.ok is not true or c.scanned_at is null or c.scanned_at < now() - interval '14 days') end
$$;

-- Close a run and, if anything went wrong, tell the site owner on the dashboard bell.
create function public.radio_refresh_finish(p_id uuid, p_status text, p_problems text[]) returns void
language plpgsql security definer set search_path = public as $$
begin
  update radio_refresh_runs set status = p_status, problems = coalesce(p_problems, '{}'), finished_at = now(), busy_since = null
   where id = p_id and status = 'running';
  if not found or p_status = 'ok' then return; end if;
  insert into notifications (user_id, kind, title, body, subject_type, subject_id)
  select id, 'radio_refresh', case p_status when 'failed' then 'Nightly radio refresh failed' else 'Nightly radio refresh: something is missing' end,
         left(array_to_string(p_problems, ' · '), 400), 'radio', p_id
    from profiles where is_owner and deleted_at is null;
end $$;

create function public.radio_refresh_kick(p_force boolean default false) returns text
language plpgsql security definer set search_path = public, net as $$
declare ny timestamp := now() at time zone 'America/New_York'; h int := extract(hour from ny); r radio_refresh_runs; v_url text; v_key text;
begin
  if not p_force and h not in (5, 6, 7) then return 'not the hour'; end if;
  select * into r from radio_refresh_runs where run_date = ny::date;
  if not p_force and h = 7 then
    -- The backstop. Runs in the database, so it still speaks up when the function itself is what broke.
    if r.id is null then insert into radio_refresh_runs (run_date) values (ny::date) returning * into r; end if;
    if r.status = 'running' then
      perform radio_refresh_finish(r.id, case when r.step in ('ra', 'tm', 'dice', 'dice2') then 'failed' else 'partial' end,
        r.problems || format('Ran out of time at step "%s"', r.step));
      return 'closed late';
    end if;
    return 'done';
  end if;
  if r.id is null then insert into radio_refresh_runs (run_date) values (ny::date) on conflict (run_date) do nothing;
  elsif r.status <> 'running' then return 'done'; end if;
  select replace(decrypted_secret, 'scan-gear-market', 'radio-nightly') into v_url from vault.decrypted_secrets where name = 'gear_watch_url';
  select decrypted_secret into v_key from vault.decrypted_secrets where name = 'gear_watch_srk';
  if v_url is null or v_url not like '%/radio-nightly' or v_key is null then return 'secrets not set'; end if;   -- the 7 AM pass reports it
  perform net.http_post(url := v_url, body := '{"action":"step"}'::jsonb, timeout_milliseconds := 10000,
    headers := jsonb_build_object('Content-Type', 'application/json', 'Authorization', 'Bearer ' || v_key));
  return 'sent';
end $$;

-- How fresh the listings are, for the dashboard and for DJs. Dates and counts only.
create function public.radio_data_status() returns jsonb
language sql stable security definer set search_path = public as $$
  select case when public.is_admin() or public.dj_is_artist() then jsonb_build_object(
    'sources', (select jsonb_object_agg(source, jsonb_build_object('updated', u, 'to', d, 'shows', n, 'no_lineup', b)) from (
        select source, max(fetched_at) u, max(event_date) d, count(*) n, count(*) filter (where coalesce(jsonb_array_length(lineup), 0) = 0) b
          from ra_events where source in ('ra', 'dice', 'tm') and event_date >= (now() at time zone 'America/New_York')::date group by source) x),
    'last', (select jsonb_build_object('date', run_date, 'status', status, 'finished_at', finished_at,
               'problems', case when public.is_admin() then to_jsonb(problems) else null end)
               from radio_refresh_runs where status <> 'running' order by run_date desc limit 1)) end
$$;

revoke all on function public.radio_refresh_claim(), public.radio_refresh_todo(text), public.radio_refresh_finish(uuid, text, text[]), public.radio_refresh_kick(boolean) from public, anon, authenticated;
grant execute on function public.radio_refresh_claim(), public.radio_refresh_todo(text), public.radio_refresh_finish(uuid, text, text[]), public.radio_refresh_kick(boolean) to service_role;
revoke all on function public.radio_data_status() from public, anon;
grant execute on function public.radio_data_status() to authenticated;

-- 09-12 UTC covers 5-7 AM in New York in both summer and winter; the function keeps only the right hours.
select cron.schedule('radio-nightly-refresh', '*/5 9-12 * * *', 'select public.radio_refresh_kick()');
commit;
