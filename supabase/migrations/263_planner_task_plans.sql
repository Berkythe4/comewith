-- =============================================================================
-- 263 — "When is someone planning to work on this task?" (team-readable)
-- =============================================================================
-- The Block Planner tables (258) are OWNER-only, because a planner's personal
-- calendar is in there. Keith decided on 2026-12-07 that the team may see, for a
-- Come With task, WHO planned it, the BLOCK's name and WHEN, so the dashboard
-- Tasks board can show it next to the due date (and the slack between the two).
--
-- This function is the whole exposure, and it is deliberately narrow:
--   * only blocks with a planner_key (a real time block). Context events (a
--     dinner, a doctor's appointment, anything without planner_key) never
--     appear here, because a task can't be linked to one anyway, and the
--     filter keeps that true even if that ever changes;
--   * only blocks not deleted in Google;
--   * only task_source = 'comewith' (JSD tasks are not on this site's board);
--   * no description, no calendar id, no html link: title + start/end only;
--   * admins only (is_admin(), which honours the 098 deactivation contract).
--
-- A function, not a view: a view over owner-RLS tables would have to run as its
-- owner to show anything, which is the security-definer-view pattern the
-- Supabase advisor flags. Reads only; every write still goes through the
-- block-planner edge function so the Google checklist stays in step.
--
-- Additive only. Safe to re-run.
-- =============================================================================
begin;

create or replace function public.planner_task_plans()
returns table (
  link_id          uuid,
  task_id          uuid,
  block_id         text,
  block_title      text,
  start_at         timestamptz,
  end_at           timestamptz,
  completed_at     timestamptz,
  planner_user_id  uuid,
  planner_name     text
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
           split_part(p.email, '@', 1))
  from public.planner_block_tasks l
  join public.planner_blocks b on b.gcal_event_id = l.block_gcal_event_id
  join public.profiles p on p.id = l.owner_user_id
  where public.is_admin()
    and l.task_source = 'comewith'
    and l.task_id ~ '^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$'
    and b.planner_key is not null
    and not b.deleted_in_gcal
$$;

-- PUBLIC holds EXECUTE on a new function and anon inherits it: revoke from
-- public as well, or the anon revoke is a no-op (LEARNINGS §45).
revoke all on function public.planner_task_plans() from public, anon;
grant execute on function public.planner_task_plans() to authenticated;

commit;
