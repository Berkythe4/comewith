-- =============================================================================
-- 266  Trim the CWR per-episode run (DATA ONLY) - Keith, 2026-12-11
-- =============================================================================
-- On the rows 265 created (Ep11-16 + the one-time plan), to match the new
-- RADIO_CADENCE in dashboard.html:
--   * no task for the Premiere chat or for replying to comments (YouTube
--     notifies); the chat + the artist timestamps ride on the Thursday post,
--     which now has Keith alongside Janelle
--   * the "3 highlights" task folds into "Record the set"
--   * milestones (the calendar grid) = PUBLIC POSTINGS ONLY: poll, teaser,
--     post + Premiere, Shorts, recap; and on the one-timers the poll, the two
--     Ep10 Shorts and the channel trailer
-- Removed tasks are soft-deleted (deleted_at), never hard-deleted.
-- Every statement must hit exactly the rows expected, or the whole thing rolls back.
-- =============================================================================
begin;

do $$
declare
  a_keith constant uuid := '09939421-2095-4151-b943-2d943bf83615';  -- actor "Berky" = Keith's login
  n int;
begin
  create temp table r265 on commit drop as
    select id, title from public.tasks
    where deleted_at is null and source = 'manual' and due_date >= date '2026-12-19'
      and description ~ '^\[Ep1[1-6] · per-episode\]';
  select count(*) into n from r265;
  if n <> 72 then raise exception 'expected the 72 per-episode rows from 265, found %', n; end if;

  update public.tasks set deleted_at = now()
   where id in (select id from r265 where title ~ '^Ep1[1-6]: (Be in the Premiere chat|Reply to every comment|3 highlights recap to Janelle)');
  get diagnostics n = row_count; if n <> 18 then raise exception 'soft-delete: expected 18, got %', n; end if;

  update public.tasks set title = regexp_replace(title, ': Record the set$', ': Record the set + put the highlights / episode copy on the site')
   where id in (select id from r265 where title ~ '^Ep1[1-6]: Record the set$');
  get diagnostics n = row_count; if n <> 6 then raise exception 'record rename: expected 6, got %', n; end if;

  update public.tasks set title = regexp_replace(title, ': Post the episode$', ': Post the episode + YouTube Premiere 3 PM (Keith in the chat; send featured artists their timestamps)')
   where id in (select id from r265 where title ~ '^Ep1[1-6]: Post the episode$');
  get diagnostics n = row_count; if n <> 6 then raise exception 'post rename: expected 6, got %', n; end if;

  insert into public.task_assignments (task_id, actor_id, role)
  select id, a_keith, 'doer' from r265 where title ~ '^Ep1[1-6]: Post the episode$'
  on conflict do nothing;
  get diagnostics n = row_count; if n <> 6 then raise exception 'post assign: expected 6, got %', n; end if;

  update public.tasks set milestone = false
   where id in (select id from r265 where title ~ '^Ep1[1-6]: (Playlist v2|Record the set|Render, upload)') and milestone;
  get diagnostics n = row_count; if n <> 18 then raise exception 'unstar production: expected 18, got %', n; end if;

  update public.tasks set milestone = true
   where id in (select id from r265 where title ~ '^Ep1[1-6]: (YouTube Posts-tab poll|Premiere teaser|3 Shorts)') and not milestone;
  get diagnostics n = row_count; if n <> 18 then raise exception 'star postings: expected 18, got %', n; end if;

  update public.tasks set milestone = (title ~ '^YouTube: (first Posts-tab poll|2 Shorts from Ep10|channel trailer)')
   where deleted_at is null and description = '[one-time] CWR YouTube growth plan';
  get diagnostics n = row_count; if n <> 14 then raise exception 'one-timers: expected 14, got %', n; end if;
  select count(*) into n from public.tasks where deleted_at is null and description = '[one-time] CWR YouTube growth plan' and milestone;
  if n <> 3 then raise exception 'one-timer milestones: expected 3, got %', n; end if;
end $$;

commit;
