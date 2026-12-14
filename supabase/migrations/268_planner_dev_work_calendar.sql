-- 268 — Planner: the Dev Work calendar, and Consulting renamed JSD Consulting (2026-12-14)
--
-- Keith split his Google calendars: "Consulting" is now "JSD Consulting" (shared with
-- Juicy), and the recurring Dev block moved onto a new calendar, "Dev Work". Google
-- keeps an event's id when it moves calendars, so the 12 Dev instances are the same
-- planner_blocks rows. The 12-10 sync no longer saw them on Consulting and flagged them
-- deleted_in_gcal (tasks kept, per the never-remove rule). This re-homes them:
--   1. planner_calendars.bucket gains 'dev'
--   2. the Dev Work calendar row (owner = site owner), JSD Consulting relabelled
--   3. Dev blocks on the Consulting calendar move to Dev Work and are un-flagged
-- The edge function's allowlist (core.ts ALLOWED_CALENDARS) gains the same id; the next
-- sync re-reads every instance from Google and would reach the same state by itself.
-- Additive; safe to re-run.
begin;

alter table public.planner_calendars drop constraint if exists planner_calendars_bucket_check;
alter table public.planner_calendars add constraint planner_calendars_bucket_check
  check (bucket in ('come_with', 'dance_infusion', 'consulting', 'dev', 'keith', 'personal', 'planner'));

update public.planner_calendars set label = 'JSD Consulting'
 where calendar_id = 'c_067b1bc199bc02eb4dfca31c63bfa61463e7e63e7a06434a0b1e072be67c1c14@group.calendar.google.com';

insert into public.planner_calendars (calendar_id, label, bucket, color, sort, owner_user_id, kind)
select 'c_e14a9ebeba2036b9aa7f653290f31900089fd68e467e587809e7ff20f4c98712@group.calendar.google.com',
       'Dev Work', 'dev', '#9B7BE0', 35, p.id, 'google'
from (select id from public.profiles where is_owner limit 1) p
on conflict (calendar_id) do nothing;

update public.planner_blocks
   set calendar_id = 'c_e14a9ebeba2036b9aa7f653290f31900089fd68e467e587809e7ff20f4c98712@group.calendar.google.com',
       deleted_in_gcal = false, deleted_detected_at = null
 where calendar_id = 'c_067b1bc199bc02eb4dfca31c63bfa61463e7e63e7a06434a0b1e072be67c1c14@group.calendar.google.com'
   and planner_key = 'dev' and source = 'gcal';

commit;
