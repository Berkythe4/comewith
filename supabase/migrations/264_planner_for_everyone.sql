-- =============================================================================
-- 264 — Block Planner for the whole team; Google optional; "worked on" history
-- =============================================================================
-- Keith, 2026-12-07: every admin gets their own planner pop-out. Blocks can live
-- in the planner alone; putting them on Google Calendar is an optional setup step.
-- A task can be marked "worked on, not done" in a block, and that block stays in
-- its history, so we can say how many blocks a task took.
--
--   1. planner_profiles      — one row per planner user: setup step, Google
--                              connection, sync status. Replaces the singleton
--                              planner_state (kept, unused, so the deployed
--                              function keeps working until the new one ships).
--   2. planner_calendars     — + kind ('google' | 'planner'). Each person gets one
--                              'planner' pseudo-calendar ('planner:<user id>')
--                              that holds their planner-only blocks.
--   3. planner_block_series  — a repeating block (title, weekdays, start/end time)
--                              that the planner turns into instances itself.
--                              google_event_id is set once it has been put on
--                              Google; from then on Google is its home.
--   4. planner_blocks        — + series_id, source ('gcal' | 'local').
--   5. planner_block_tasks   — + outcome ('worked'), outcome_at.
--   6. Google refresh tokens — per person in vault ('planner_google_refresh_token:
--                              <user id>'). Keith's existing token is copied
--                              in-database, never printed.
--   7. planner_task_plans()  — + outcome and source, so the Tasks board can say
--                              "worked on in N blocks".
--
-- Additive only (one CHECK widened, one function re-created with more columns).
-- Safe to re-run.
-- =============================================================================
begin;

-- 1. Per-person planner state ---------------------------------------------------
create table if not exists public.planner_profiles (
  owner_user_id        uuid primary key references public.profiles(id),
  setup_step           text not null default 'blocks' check (setup_step in ('blocks', 'tasks', 'google', 'done')),
  google_account       text,
  google_connected_at  timestamptz,
  google_skipped_at    timestamptz,
  last_sync_at         timestamptz,
  last_sync_status     text,
  last_sync_detail     jsonb,
  created_at           timestamptz not null default now()
);
alter table public.planner_profiles enable row level security;
drop policy if exists planner_profiles_owner_read on public.planner_profiles;
create policy planner_profiles_owner_read on public.planner_profiles
  for select to authenticated using (owner_user_id = auth.uid() and public.is_admin());

-- Keith: already set up, already connected.
insert into public.planner_profiles (owner_user_id, setup_step, google_account, google_connected_at, last_sync_at, last_sync_status, last_sync_detail)
select s.owner_user_id, 'done', s.google_account, s.google_connected_at, s.last_sync_at, s.last_sync_status, s.last_sync_detail
from public.planner_state s where s.id
on conflict (owner_user_id) do nothing;

-- 2. Calendars: google | planner ---------------------------------------------------
alter table public.planner_calendars
  add column if not exists kind text not null default 'google';
do $$
begin
  if not exists (select 1 from pg_constraint where conname = 'planner_calendars_kind_check') then
    alter table public.planner_calendars add constraint planner_calendars_kind_check check (kind in ('google', 'planner'));
  end if;
end $$;
-- widen the bucket list: a teammate's own calendar, and the planner pseudo-calendar
alter table public.planner_calendars drop constraint if exists planner_calendars_bucket_check;
alter table public.planner_calendars add constraint planner_calendars_bucket_check
  check (bucket in ('come_with', 'dance_infusion', 'consulting', 'keith', 'personal', 'planner'));

-- 3. Repeating blocks the planner owns ---------------------------------------------
create table if not exists public.planner_block_series (
  id                  uuid primary key default gen_random_uuid(),
  owner_user_id       uuid not null references public.profiles(id),
  title               text not null check (length(btrim(title)) between 1 and 80),
  planner_key         text not null check (planner_key ~ '^[a-z0-9][a-z0-9-]*$'),
  weekdays            smallint[] not null check (cardinality(weekdays) between 1 and 7 and weekdays <@ array[1,2,3,4,5,6,7]::smallint[]),
  start_time          time not null,
  end_time            time not null,
  color               text not null default '#E84A86' check (color ~ '^#[0-9A-Fa-f]{6}$'),
  starts_on           date not null default current_date,
  ends_on             date,
  active              boolean not null default true,
  google_calendar_id  text,           -- set when put on Google; Google is then its home
  google_event_id     text,
  google_pushed_at    timestamptz,
  created_at          timestamptz not null default now(),
  updated_at          timestamptz not null default now(),
  check (end_time > start_time),
  check (ends_on is null or ends_on >= starts_on)
);
create index if not exists planner_block_series_owner_idx on public.planner_block_series (owner_user_id);
alter table public.planner_block_series enable row level security;
drop policy if exists planner_block_series_owner_read on public.planner_block_series;
create policy planner_block_series_owner_read on public.planner_block_series
  for select to authenticated using (owner_user_id = auth.uid() and public.is_admin());
-- Writes go through the block-planner function, which keeps instances (and Google) in step.

-- 4. Block instances: where they came from -----------------------------------------
alter table public.planner_blocks
  add column if not exists series_id uuid references public.planner_block_series(id),
  add column if not exists source text not null default 'gcal';
do $$
begin
  if not exists (select 1 from pg_constraint where conname = 'planner_blocks_source_check') then
    alter table public.planner_blocks add constraint planner_blocks_source_check check (source in ('gcal', 'local'));
  end if;
end $$;
create index if not exists planner_blocks_series_idx on public.planner_blocks (series_id) where series_id is not null;

-- 5. Worked on, not done ------------------------------------------------------------
alter table public.planner_block_tasks
  add column if not exists outcome text,
  add column if not exists outcome_at timestamptz;
do $$
begin
  if not exists (select 1 from pg_constraint where conname = 'planner_block_tasks_outcome_check') then
    alter table public.planner_block_tasks add constraint planner_block_tasks_outcome_check check (outcome is null or outcome = 'worked');
  end if;
end $$;

revoke all on public.planner_profiles, public.planner_block_series from anon;

-- 6. Per-person Google refresh tokens (service role only) ----------------------------
create or replace function public.planner_set_google_token_for(p_user uuid, p_token text, p_account text)
returns void
language plpgsql
security definer
set search_path = public, vault
as $$
declare
  v_name text := 'planner_google_refresh_token:' || p_user::text;
  v_id uuid;
begin
  if p_user is null then raise exception 'user required'; end if;
  select id into v_id from vault.secrets where name = v_name;
  if p_token is null then
    if v_id is not null then delete from vault.secrets where id = v_id; end if;
    update public.planner_profiles set google_account = null, google_connected_at = null where owner_user_id = p_user;
    return;
  end if;
  if v_id is null then
    perform vault.create_secret(p_token, v_name, 'Block Planner Google refresh token (264)');
  else
    perform vault.update_secret(v_id, p_token);
  end if;
  insert into public.planner_profiles (owner_user_id) values (p_user) on conflict (owner_user_id) do nothing;
  update public.planner_profiles set google_account = p_account, google_connected_at = now() where owner_user_id = p_user;
end;
$$;
revoke all on function public.planner_set_google_token_for(uuid, text, text) from public, anon, authenticated;
grant execute on function public.planner_set_google_token_for(uuid, text, text) to service_role;

create or replace function public.planner_google_refresh_token_for(p_user uuid)
returns text
language sql
security definer
set search_path = public, vault
as $$
  select decrypted_secret from vault.decrypted_secrets
  where name = 'planner_google_refresh_token:' || p_user::text limit 1;
$$;
revoke all on function public.planner_google_refresh_token_for(uuid) from public, anon, authenticated;
grant execute on function public.planner_google_refresh_token_for(uuid) to service_role;

-- Copy Keith's token (260's single secret) under his own name, in-database.
do $$
declare v_owner uuid; v_tok text;
begin
  select id into v_owner from public.profiles where is_owner limit 1;
  select decrypted_secret into v_tok from vault.decrypted_secrets where name = 'planner_google_refresh_token' limit 1;
  if v_owner is not null and v_tok is not null
     and not exists (select 1 from vault.secrets where name = 'planner_google_refresh_token:' || v_owner::text) then
    perform vault.create_secret(v_tok, 'planner_google_refresh_token:' || v_owner::text, 'Block Planner Google refresh token (copied from 260 in 264)');
  end if;
end $$;

-- 7. The team's window, now with outcome and source -----------------------------------
drop function if exists public.planner_task_plans();
create function public.planner_task_plans()
returns table (
  link_id          uuid,
  task_id          uuid,
  block_id         text,
  block_title      text,
  start_at         timestamptz,
  end_at           timestamptz,
  completed_at     timestamptz,
  planner_user_id  uuid,
  planner_name     text,
  outcome          text,
  source           text
)
language sql
stable
security definer
set search_path = public
as $$
  select l.id,
         l.task_id::uuid,
         b.gcal_event_id,
         b.title,
         b.start_at,
         b.end_at,
         l.completed_at,
         l.owner_user_id,
         coalesce(
           (select a.display_name from public.actors a
             where a.user_id = p.id and a.deleted_at is null
             order by a.created_at limit 1),
           nullif(p.full_name, ''),
           split_part(p.email, '@', 1)),
         l.outcome,
         b.source
  from public.planner_block_tasks l
  join public.planner_blocks b on b.gcal_event_id = l.block_gcal_event_id
  join public.profiles p on p.id = l.owner_user_id
  where public.is_admin()
    and l.task_source = 'comewith'
    and l.task_id ~ '^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$'
    and b.planner_key is not null
    and not b.deleted_in_gcal
$$;
revoke all on function public.planner_task_plans() from public, anon;
grant execute on function public.planner_task_plans() to authenticated;

commit;
