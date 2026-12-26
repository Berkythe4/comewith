# Block Planner -> JSD Ops: handoff brief (written 2026-12-07)

For a FRESH Claude Code session opened in the JSD Ops repo. Read this, then
`jsd-ops/CLAUDE.md` and `jsd-ops/docs/PROJECT_STATE.md` (JSD Ops rules win inside
that repo). This file lives in the Come With repo; do not edit Come With from the
JSD Ops session except to read.

## Goal (Keith's words)
"Once we are done developing this, I want to weave this feature into the JSD Ops
system so Juicy and I can use it." Juicy (JSD Drip's owner) and Keith plan their
work in time blocks, drop JSD tasks into them, mark done / ◐ worked-on, and see
when the other plans to work on something.

## The hard constraint that decides the design
**Juicy has no comewith.org email.** The Come With planner (`comewith.org/planner`)
only serves Come With admins (auth on Come With's Supabase) and its Google sign-in is
an *Internal* OAuth app in the comewith.org Workspace. So Juicy cannot use the Come
With planner, and JSD's data must not move into Come With's project anyway (JSD owns
its data; separate org, Supabase ref `vjbuvxiwtrdwxheprmhi`).

**Recommended: build the planner NATIVELY in JSD Ops** (React screen + tables + an
edge function in JSD's own project), porting the logic from Come With. Keith's
existing Come With planner stays as it is.

## What exists today in JSD Ops
- No general task list. The only task tables are `core.run_task` /
  `core.run_task_template` (steps of a production run: no priority, due, owner).
  **Phase 1 is a real task table** (title, notes, due, priority, owner member,
  status, optional link to a run / event / deal) - or decide with Keith whether
  run tasks count as tasks.
- Roles: `owner`, `consultant`, `reader` (+ production people roles). Juicy = owner,
  Keith = consultant.
- At handover check: the PROJECT_STATE "timestamp floor" note says
  `20261123200000`, but `20261123210000_fabric_used_recorded.sql` is untracked and
  `..._220000_reader_role.sql` exists; the `dev` working tree also had uncommitted
  run-screen edits on 2026-12-07. Read `git status` before touching anything.

## Port from Come With (read these; copy the ideas, not Come With's IDs)
All under `C:\Users\Admin\Documents\Comewith\`:
- `assets/planner-core.js` - pure rules: blockLoad, linkDone, carryoverPrompts,
  planLinks / openLinks / carriedOn / timeLogged (◐), filterTasks. Tested by
  `scripts/test_planner_core.mjs`. Ports almost verbatim to TS.
- `planner.html` - the UI (blocks list/grid, task pane, drag + "+ block", ☐/◐ on
  block cards and task rows, carryover banner, 3-step setup walkthrough, ⚙ My blocks).
  Rebuild as a React screen in JSD Ops' style; behaviour is the spec.
- `supabase/functions/block-planner/core.ts` - series maths (`seriesInstances`,
  `localBlockId`, `validateSeries`, ET time zone), checklist text, Google scope and
  insert-body guards. `engine.ts` - `materializeLocal` (series -> block rows, past
  never touched), `adoptPushed`, Google sync. Tests: `*.test.ts` there.
- `supabase/migrations/258_*.sql`, `263_planner_task_plans.sql`,
  `264_planner_for_everyone.sql` - table shapes (planner_blocks, planner_block_tasks
  with `outcome`, planner_block_series, planner_profiles) and the
  `planner_task_plans()` "team window" function.
- Rules + rationale: Come With `CLAUDE.md` section "Block Planner", LEARNINGS
  §131-132 and §140-142.

## Rules to carry over
- Blocks are recurring time blocks; tasks are LINKED into a block instance.
- Planner-only blocks first (series materialized into block rows); **Google optional
  and later.** If Google is added: each person connects their own account and the
  app writes ONLY to their own main calendar, description-only patches to instances,
  one INSERT per series on a button press, no reminders, `sendUpdates=none`. It needs
  JSD's own Google OAuth client (Juicy's Google account is not in comewith.org);
  that is PENDING-KEITH / Juicy's call - design around it.
- ◐ worked-on closes the task out of that block at once and puts it back in open
  tasks; the link stays as history with its minutes. The next block starts a fresh
  log and the total adds up. Carryover of open tasks is a prompt, never automatic.
- Each person's planner is owner-only by RLS; the other person sees WHO planned a
  task and WHEN (block title + time) through one security-definer function, never by
  loosening RLS. (Decide with Keith whether `reader` sees plans.)
- Additive migrations, RLS on from creation, rolled-back tests first (JSD rules).

## Optional later bridge
Keith's Come With planner has a stubbed `jsdopsAdapter` (`adapters.ts`) so JSD tasks
could appear in HIS Come With pop-out. Only if Keith wants both in one place; it
needs a JSD-issued key stored in Come With's project, which is JSD's decision.

## Suggested sprint
1. Task table + Tasks screen in JSD Ops (if Keith agrees it is needed).
2. Planner tables + edge function (series, materialize, link/move/done/◐, team window).
3. Planner screen (setup walkthrough, blocks, task pane, ◐, carryover).
4. Tests (unit for the ported rules, rolled-back SQL, Playwright e2e on dev deploy).
5. Google: only if a JSD OAuth client exists; otherwise PENDING-KEITH.
