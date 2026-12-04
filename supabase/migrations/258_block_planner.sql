-- =============================================================================
-- 258 — Block Planner (planner.html pop-out + block-planner edge function)
-- =============================================================================
-- Keith drops tasks into his recurring Google Calendar time blocks. Google is
-- the home of the blocks; this database keeps a synced copy of the instances in
-- a -7d..+35d window plus which tasks sit in which block.
--
--   1. planner_calendars    — the ONLY calendars the planner reads or writes.
--                             The edge function carries the same list as a
--                             constant; the FK below is the second lock.
--   2. planner_blocks       — one row per calendar-event INSTANCE (block or not;
--                             planner_key null = context event, never assignable).
--                             A GCal delete FLAGS the row (deleted_in_gcal), it
--                             never removes it, so a block's tasks are never
--                             silently dropped.
--   3. planner_block_tasks  — task <-> block. task_source is free text checked
--                             only for shape, so a third source (FFBJ) is an
--                             adapter, not a migration.
--   4. planner_state        — singleton sync status (documented no-op when the
--                             Google key is not set).
--   5. planner_sync_kick()  — pg_cron -> edge function, every 15 min.
--
-- Deliberately NOT written to public.events: that table feeds the P&L, KPI
-- views, the gap scan (capped at 60 events) and the public feeds. The website
-- calendar reads blocks as its own layer instead (dashboard "Blocks" chip).
--
-- Privacy: Keith's personal calendar is in scope, so every planner table is
-- OWNER-only (owner_user_id = auth.uid()), not team-visible. owner_user_id is
-- on every row so a second planner user (Juicy) needs no migration.
--
-- Additive only. Safe to re-run.
-- =============================================================================
begin;

-- 1. Calendars ----------------------------------------------------------------
create table if not exists public.planner_calendars (
  calendar_id    text primary key,
  label          text not null,
  bucket         text not null check (bucket in ('come_with', 'dance_infusion', 'consulting', 'keith')),
  color          text not null,
  writable       boolean not null default true,
  sort           smallint not null default 100,
  owner_user_id  uuid not null references public.profiles(id),
  created_at     timestamptz not null default now()
);
alter table public.planner_calendars enable row level security;
drop policy if exists planner_calendars_owner_read on public.planner_calendars;
create policy planner_calendars_owner_read on public.planner_calendars
  for select to authenticated using (owner_user_id = auth.uid() and public.is_admin());

insert into public.planner_calendars (calendar_id, label, bucket, color, sort, owner_user_id)
select v.calendar_id, v.label, v.bucket, v.color, v.sort, p.id
from (values
  ('46aa89f63f031880a8f7913033cf2f19d90d9fea72fd262bceeaf1f8ab88191f@group.calendar.google.com', 'Come With',      'come_with',      '#E84A86', 10),
  ('0274dbf4f76acc16ea7f58a4e1bee7c9944503c98f723adc068e8ead6c498f2c@group.calendar.google.com', 'Dance Infusion', 'dance_infusion', '#2E8E72', 20),
  -- Resolved by name "Consulting" on 2026-12-04 (calendar list of berky@comewith.org).
  ('c_067b1bc199bc02eb4dfca31c63bfa61463e7e63e7a06434a0b1e072be67c1c14@group.calendar.google.com', 'Consulting', 'consulting', '#8DB33A', 30),
  ('berky@comewith.org', 'Keith', 'keith', '#7DB8FF', 40)
) as v(calendar_id, label, bucket, color, sort)
cross join (select id from public.profiles where is_owner limit 1) p
on conflict (calendar_id) do nothing;

-- 2. Block instances ----------------------------------------------------------
create table if not exists public.planner_blocks (
  gcal_event_id        text primary key,            -- the INSTANCE id (series id + _<original start>)
  recurring_event_id   text,
  calendar_id          text not null references public.planner_calendars(calendar_id),
  planner_key          text check (planner_key is null or planner_key ~ '^[a-z0-9][a-z0-9-]*$'),
  title                text not null default '',
  description_base     text,                        -- GCal description with the planner checklist/link stripped
  html_link            text,
  start_at             timestamptz not null,
  end_at               timestamptz not null,
  all_day              boolean not null default false,
  original_start_at    timestamptz,
  gcal_updated         timestamptz,
  moved_from_start_at  timestamptz,                 -- previous start, set when a sync sees the instance moved
  moved_detected_at    timestamptz,
  deleted_in_gcal      boolean not null default false,
  deleted_detected_at  timestamptz,
  written_description  text,                        -- what the planner last wrote to GCal
  written_at           timestamptz,
  write_error          text,
  owner_user_id        uuid not null references public.profiles(id),
  synced_at            timestamptz not null default now(),
  created_at           timestamptz not null default now(),
  check (end_at >= start_at)
);
create index if not exists planner_blocks_start_idx on public.planner_blocks (owner_user_id, start_at);
create index if not exists planner_blocks_key_idx on public.planner_blocks (planner_key, start_at) where planner_key is not null;
alter table public.planner_blocks enable row level security;
drop policy if exists planner_blocks_owner_read on public.planner_blocks;
create policy planner_blocks_owner_read on public.planner_blocks
  for select to authenticated using (owner_user_id = auth.uid() and public.is_admin());
-- No client writes: only the edge function (service role) syncs blocks.

-- 3. Task <-> block -----------------------------------------------------------
create table if not exists public.planner_block_tasks (
  id                   uuid primary key default gen_random_uuid(),
  block_gcal_event_id  text not null references public.planner_blocks(gcal_event_id),
  task_source          text not null check (task_source ~ '^[a-z][a-z0-9_]{1,30}$'),
  task_id              text not null check (length(task_id) between 1 and 100),
  position             integer not null default 0,
  est_minutes          integer check (est_minutes is null or est_minutes between 1 and 1440),
  task_title_cache     text,        -- display fallback when the source is unreachable
  added_at             timestamptz not null default now(),
  completed_at         timestamptz,
  owner_user_id        uuid not null default auth.uid() references public.profiles(id),
  unique (block_gcal_event_id, task_source, task_id)
);
create index if not exists planner_block_tasks_task_idx on public.planner_block_tasks (task_source, task_id);
alter table public.planner_block_tasks enable row level security;
drop policy if exists planner_block_tasks_owner_read on public.planner_block_tasks;
create policy planner_block_tasks_owner_read on public.planner_block_tasks
  for select to authenticated using (owner_user_id = auth.uid() and public.is_admin());
-- Writes go through the edge function so the GCal checklist is rewritten in
-- the same request; a REST write here would leave Google out of date.

-- 4. Sync state ---------------------------------------------------------------
create table if not exists public.planner_state (
  id                boolean primary key default true check (id),
  last_sync_at      timestamptz,
  last_sync_status  text,
  last_sync_detail  jsonb,
  last_kick_at      timestamptz,
  owner_user_id     uuid not null references public.profiles(id)
);
alter table public.planner_state enable row level security;
drop policy if exists planner_state_owner_read on public.planner_state;
create policy planner_state_owner_read on public.planner_state
  for select to authenticated using (owner_user_id = auth.uid() and public.is_admin());
insert into public.planner_state (id, owner_user_id, last_sync_status)
select true, id, 'never run' from public.profiles where is_owner limit 1
on conflict (id) do nothing;

-- Belt and braces: anon never needs any of these (013 default privileges grant
-- table access; RLS already returns nothing, but there is no reason to keep it).
revoke all on public.planner_calendars, public.planner_blocks, public.planner_block_tasks, public.planner_state from anon;

-- 5. Cron -----------------------------------------------------------------------
-- Copy the service key already in the vault (gear watch's) under a planner name,
-- in-database, so it is never printed and the two features can be rotated apart.
do $$
begin
  if not exists (select 1 from vault.secrets where name = 'planner_srk') then
    perform vault.create_secret(
      (select decrypted_secret from vault.decrypted_secrets where name = 'gear_watch_srk'),
      'planner_srk', 'service key for planner_sync_kick (copied from gear_watch_srk in 258)');
  end if;
end $$;

create or replace function public.planner_sync_kick()
returns void
language plpgsql
security definer
set search_path = public, net, extensions, vault
as $$
declare
  v_key text;
begin
  select decrypted_secret into v_key from vault.decrypted_secrets where name = 'planner_srk';
  if v_key is null then
    update public.planner_state set last_kick_at = now(), last_sync_status = 'skipped: vault secret planner_srk not set' where id;
    return;
  end if;
  perform net.http_post(
    url     := 'https://yaytdosxfhcqatmhctzk.supabase.co/functions/v1/block-planner',
    headers := jsonb_build_object('Content-Type', 'application/json', 'Authorization', 'Bearer ' || v_key),
    body    := jsonb_build_object('action', 'sync', 'trigger', 'cron'),
    timeout_milliseconds := 60000
  );
  update public.planner_state set last_kick_at = now() where id;
end;
$$;
revoke all on function public.planner_sync_kick() from public, anon, authenticated;

do $$
begin
  if not exists (select 1 from cron.job where jobname = 'planner-sync') then
    perform cron.schedule('planner-sync', '*/15 * * * *', 'select public.planner_sync_kick()');
  end if;
end $$;

commit;
