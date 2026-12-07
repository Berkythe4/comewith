---
name: project-block-planner
description: "Block Planner pop-out (/planner, migration 258, block-planner edge fn) shipped 2026-12-04; Google not connected yet (service account pending Keith); JSD stubbed; roadmap seed is dry-run only"
metadata:
  node_type: memory
  type: project
  originSessionId: 2a45c815-0bf3-4cef-b64c-fa3aec13f5a3
  modified: 2026-12-04T20:28:04.935Z
---

Block Planner shipped and deployed 2026-12-04 (commit ac3bd2f): `planner.html` pop-out, `block-planner` edge fn v2, migration 258 (planner_calendars/blocks/block_tasks/state, owner-only RLS, cron planner-sync */15), dashboard 🧱 Plan ↗ button + Calendar "Blocks" layer.

**Why:** Keith plans his week by dropping tasks into recurring Google Calendar time blocks (Dec 4 2026 – Mar 31 2027) identified by `planner_key:` in the description.

**How to apply:**
- Google auth = Keith's SIGN-IN (migration 260, Internal OAuth app in GCP project comewith-planner, refresh token in vault, block-planner-oauth fn). Service-account keys are blocked by the org's Secure-by-Default policy (tried 2026-12-04, gave up). CONNECTED 2026-12-04 as berky@comewith.org (120 blocks, all 4 calendars). If sync later says invalid_grant, the fix is Keith pressing Connect Google again.
- Consulting calendar id = c_067b1bc199bc02eb4dfca31c63bfa61463e7e63e7a06434a0b1e072be67c1c14@group.calendar.google.com.
- JSD Ops adapter is deliberately stubbed: JSD Ops (Supabase vjbuvxiwtrdwxheprmhi, separate org) only has core.run_task production steps. Don't wire it without JSD's say-so.
- Roadmap seed APPLIED as migration 259 (22 tasks). Keith confirmed: Juicy = actor "Juice" (b395df8b-…); FFBJ corporate pipeline and DI sponsors were duplicates (skipped). Pillars jsd/ffbj exist; the dashboard's WS_PILLARS must keep listing them or an edit blanks them.
- Blocks are a calendar LAYER, never events rows (LEARNINGS §131). Google write rules in §132.

- Keith's UI preferences (2026-12-04): List view (top to bottom, every task as a sub-bullet) over Grid; 5-day range default; tasks already in a block hidden by default; done/edit reachable from the task list AND block sub-bullets; owner filter multi-select. After any planner UI change run scripts/e2e_planner_ui.mjs - node --check missed a load-time crash (LEARNINGS §134).

Related: [[project-modular-nav-calendar-chat]], [[feedback-ship-what-keith-asked-for]]

2026-12-07 touches (shipped, master): pop-out blocks filter is now 3-way (any / not in a block / in a block), and a ☰ button on each block card + sheet filters the task list to that block. Migration 263 `planner_task_plans()` (admin-only, title+time of real blocks) feeds a quiet "Planned" column on the dashboard Calendar & Tasks board (day + slack to due; owner can move/remove/+block via the edge fn).

Decided 2026-12-07 (Keith): team sees block NAME + date; every teammate gets their OWN pop-out connected to their OWN Google Calendar (per-person OAuth/calendars/sync refactor - NOT built yet, do on a branch with a severity read). Later: weave the planner into JSD Ops for Keith + Juicy.

2026-12-07 later: per-person planners SHIPPED 2026-12-07: block-planner v7 + oauth v3 deployed, planner-team merged to master; Keith's live sync ok. NEXT: a teammate's first live run. Migration 264 APPLIED to prod (additive: planner_profiles, planner_block_series, blocks.source/series_id, links.outcome, per-user vault tokens incl. Keith's copy, planner_task_plans + outcome/source). Ship order when Keith OKs: deploy block-planner + block-planner-oauth (backward compatible with master UI) -> verify Keith's sync live -> merge branch. Keith's rules: all teammates on comewith.org; Juicy has NO comewith email (JSD Ops is separate, later); Google optional with a 3-step setup walkthrough; ◐ worked-on keeps history + counts blocks.

2026-12-07 last: ◐ on block cards + task-list rows. JSD Ops planner handed to a fresh chat via docs/planner/JSD_OPS_HANDOFF.md (native build in jsd-ops repo; Juicy no comewith email).
