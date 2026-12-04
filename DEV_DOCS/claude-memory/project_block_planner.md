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
