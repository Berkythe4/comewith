-- =============================================================================
-- 259 — Dec 2026 – Mar 2027 roadmap as tasks (Block Planner seed)
-- =============================================================================
-- Dry run: docs/planner/SEED_DRYRUN.md. Keith's rulings (2026-12-04):
--   * "Juicy" is the actor "Juice" -> her items are assigned to Juice (doer),
--     visible in the planner, and ask before going into Keith's blocks.
--   * Month target = last day of the month, as due_date.
--   * "FFBJ corporate pipeline" = the existing "Frick Frack Pipeline": skipped.
--   * Also skipped as already present: "Ableton - Make a Track", "Confirm DI #4
--     and #5 dates with Kim at Signal", and DI 3/6 (the Dance Infusion #4 event).
--   * "Dance Infusion sponsors" (Jan) is NOT seeded: DI #4 already holds sponsor
--     tasks and that overlap is still unruled.
-- New pillar values 'jsd' / 'ffbj' (free text; the dashboard's bucket lists
-- gain them in the same commit so an edit never blanks them).
-- created_by / assignments take ACTORS, not profiles (LEARNINGS §130).
-- Idempotent: a (title, due_date) pair that already exists is not re-inserted.
-- Backup before apply: backups/tasks_pre259_2026-12-04.json (local, not in git).
-- =============================================================================
begin;

with v(title, due, pri, pillar, ev, who) as (values
  ('JSD Amazon',                                      '2026-12-31', 'high',   'jsd',            null, 'K'),
  ('JSD Ops dev',                                     '2026-12-31', 'medium', 'jsd',            null, 'K'),
  ('JSD Festival Plan',                               '2026-12-31', null,     'jsd',            null, 'J'),
  ('Find part-time job',                              '2026-12-31', null,     'ops',            null, 'K'),
  ('JSD Pattern Dev (spring launch)',                 '2026-12-31', null,     'jsd',            null, 'J'),
  ('JSD Sew Fall Multiples',                          '2026-12-31', null,     'jsd',            null, 'J'),
  ('Refuge Residency',                                '2026-12-31', 'low',    'parties',        null, 'K'),
  ('FFBJ Tool dev',                                   '2027-01-31', null,     'ffbj',           null, 'K'),
  ('Vet Aysha idea',                                  '2027-01-31', null,     'ops',            null, 'K'),
  ('Come With website dev',                           '2027-01-31', null,     'site',           null, 'K'),
  ('JSD Spring Line dev complete (sample photo shoot)', '2027-01-31', null,   'jsd',            null, 'J'),
  ('Production Decision',                             '2027-01-31', null,     'ops',            null, 'K'),
  ('Refuge Residency',                                '2027-01-31', null,     'parties',        null, 'K'),
  ('JSD Amazon hypercare',                            '2027-01-31', null,     'jsd',            null, 'K'),
  ('FFBJ Tool launch + hypercare',                    '2027-02-28', null,     'ffbj',           null, 'K'),
  ('Dance Infusion prep',                             '2027-02-28', null,     'dance_infusion', '74d5e95a-6e0e-4c4a-bbc5-7487556a2be2', 'K'),
  ('JSD Summer Line dev kickoff',                     '2027-02-28', null,     'jsd',            null, 'J'),
  ('JSD Spring Line production',                      '2027-02-28', null,     'jsd',            null, 'J'),
  ('Aysha idea kickoff',                              '2027-02-28', null,     'ops',            null, 'K'),
  ('JSD Summer Line dev (→ early May sample shoot)',   '2027-03-31', null,     'jsd',            null, 'J'),
  ('JSD Spring Line production',                      '2027-03-31', null,     'jsd',            null, 'J'),
  ('Aysha idea',                                      '2027-03-31', null,     'ops',            null, 'K')
),
ins as (
  insert into public.tasks (title, status, priority, due_date, pillar, event_id, source, created_by)
  select v.title, 'todo', v.pri, v.due::date, v.pillar, v.ev::uuid, 'manual', '09939421-2095-4151-b943-2d943bf83615'::uuid
  from v
  where not exists (select 1 from public.tasks t where t.title = v.title and t.due_date = v.due::date and t.deleted_at is null)
  returning id, title, due_date
)
insert into public.task_assignments (task_id, actor_id, role)
select ins.id,
       case v.who when 'J' then 'b395df8b-86cd-4847-9da5-e8566dd15b93'::uuid   -- Juice (Juicy)
                  else '09939421-2095-4151-b943-2d943bf83615'::uuid end,        -- Keith
       'doer'
from ins join v on v.title = ins.title and v.due::date = ins.due_date;

do $$
declare n int; nj int;
begin
  select count(*) into n from public.tasks
   where deleted_at is null and source = 'manual' and created_by = '09939421-2095-4151-b943-2d943bf83615'
     and due_date in ('2026-12-31', '2027-01-31', '2027-02-28', '2027-03-31')
     and (pillar in ('jsd', 'ffbj') or title in ('Find part-time job', 'Refuge Residency', 'Vet Aysha idea', 'Come With website dev',
          'Production Decision', 'Dance Infusion prep', 'Aysha idea kickoff', 'Aysha idea'));
  if n <> 22 then raise exception 'expected 22 roadmap tasks, found %', n; end if;
  select count(*) into nj from public.task_assignments a join public.tasks t on t.id = a.task_id
   where a.actor_id = 'b395df8b-86cd-4847-9da5-e8566dd15b93' and t.pillar = 'jsd' and t.due_date >= '2026-12-31';
  if nj <> 8 then raise exception 'expected 8 Juicy assignments, found %', nj; end if;
end $$;

commit;
