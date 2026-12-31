# Come With — Project Conventions

Operational conventions for this repo. These are binding — follow them exactly.
Broader migration history and architecture live in `ROADMAP.md`.

## Start of session (read these, in this order)

Keith works from **three machines** now (the desktop, `C:\Users\keith\comewith`,
and Henry's). Claude Code's memory is per-machine and does **not** sync, so
everything a session needs to resume lives **in the repo**:

1. **`CARRYOVER.md`** — where the last session left off, and what's next. Start here.
2. **`DEV_DOCS/claude-memory/MEMORY.md`** — index of the desktop's Claude memory,
   snapshotted into the repo so either machine can read it. Open individual files
   from there as needed; they're background, and reflect what was true when written.
3. **`LEARNINGS.md`** — numbered, append-only design decisions with rationale.
4. **`ROADMAP.md`** — architecture + phase history (older; CARRYOVER wins on state).
5. **`reviews/session_YYYY-MM-DD.md`** — the narrative of a given session.

Then `git log --oneline -15` and `git branch -a` — work is sometimes parked on a
branch specifically so it does **not** auto-deploy (see below).

## End of session (the MERGE ROUTINE)

**`MERGE_ROUTINE.md` is the ritual** (called the "session close" until 2026-08-15;
renamed because three machines ship into this repo now and every close is also a
merge). Quick / Standard / Full by session size. Run it at the end of any session
that shipped real work; always when a migration or prod data was touched, or a new
standing rule was set. It carries the prod safety checks (the five financial views
must return anon **401**) and it's what keeps CARRYOVER / LEARNINGS / ROADMAP true
instead of drifting.

Four Come-With-specific rules on top of whichever variant you run:
- **`git fetch` FIRST, before writing any doc.** Other machines have shipped.
  CARRYOVER / LEARNINGS / ROADMAP are append-heavy shared files, and writing them
  against a stale base guarantees a conflict in the very file meant to tell the
  next person what's true.
- **Take the next migration number AFTER pulling.** On 2026-08-15 a migration was
  authored as `138` while the laptop was landing its own `138` and `139`. Duplicate
  numbers are a conflict in prod, not in git.
- **The `0 0` check runs AFTER the close commit is pushed** — not after the last code
  commit. The 2026-09-12 close skipped this and its docs sat unpushed for 19 days,
  colliding on LEARNINGS numbers (§81).
- **Re-snapshot Claude memory** into `DEV_DOCS/claude-memory/` (see the README
  there) so the other machines aren't more than one session behind.
- **`master` auto-deploys to Netlify.** Pushing `master` publishes the site and
  dashboard immediately. Work Keith hasn't green-lit goes on a branch and is
  named in CARRYOVER under "Parked / next"; never merge it to close a session out.
  Edge functions are separate — they go live only on an explicit deploy, via
  `scripts/deploy_edge_function.py` (the CLI can't do it — see CARRYOVER).

## Roles, and who owns the place

- **`master_admin` is two people** — Keith and Martin. `sub_admin`: Janelle and Henry. Liz is deactivated.
  There is still **no `admin` role**. (Keith, 2026-12-23.)
- **Who sees money is `profiles.financial_access` (299), never the role or a menu:** `all` = every report
  (Janelle, a 5% stakeholder: sees everything, does not manage users), `released` = only events whose financials
  are released (the default), `none` = no money at all (Henry, staff role `operations`). A new money table's policy is
  `can_see_financials()`; a new money view ends `where public.finance_reader()`, not `internal_reader()`; an edge
  function returning money checks `financial_access` too. Set per person in Users -> the person -> Financials.
- **`profiles.is_owner` marks the overall site owner — Keith, exactly one row.**
  Migration 140 added it plus the `protect_site_owner()` trigger: no other admin
  can change the owner's `role`, `deleted_at` or `is_owner`, or delete that row.
  Everything else on the owner's profile stays editable.
- **The demotion vector is `deleted_at`, not just `role`.** Under the 098
  deactivation contract a deactivated profile is treated as no-role by
  `is_admin()` / `is_master_admin()` / `user_can_access_module()`, so setting
  `deleted_at` locks the owner out while `role` still reads `master_admin`. Any
  new owner/role guard MUST cover both, or it isn't a guard.
- **The trigger deliberately exempts service-role callers** (`auth.uid()` null) so
  break-glass repair stays possible. That means it protects the *app*, not the
  *project*: anyone holding the service-role key, an `SBP_PAT`, the Supabase
  dashboard, GitHub or Netlify can still undo it. Edge functions running as
  service role must therefore enforce the rule themselves — `invite-user` refuses
  the owner's email for exactly this reason.

- **Everyone on the team has Radio and Scene Map (Keith, 2026-12-23; 300):** `ra-market`, `market` and `scene-map` default to
  every staff role. Ops people SHOULD see the numbers inside operational records (fees, gear cost, quotes, guest spend).

## Equipment (300)

- **What a piece is for is data:** `used_with` (cdj / mixer / speaker / interface), `part`, `pieces`. The assign picker's groups,
  search and "What this rig needs" read only those, through `assets/gear-needs.js` (rules + `scripts/test_gear_needs.mjs`).
  A new item with no tags is assignable but in no group. `part = 'listing'` is a rental price line, never assignable.
- **Rig rules (Keith, 2026-12-23):** a CDJ or mixer always travels in its case; a single Wave 8 takes TWO XLRs (left + right into
  the one speaker), a pair takes one each; the KRK booth monitor takes a 1/4 inch cable, not XLR (`signal_in`, 301). Looking at
  one kind of gear shows and fills that kind's needs only.
- **Gear at an event has TWO stages (Keith, 2026-12-23; 304): LOAD OUT = leaving for the show (`loaded_out_at`), LOAD IN = back
  home (`returned_at`).** Who + when is stamped by trigger. `loaded_at` is deprecated history; never read or write it. Load-ins
  exist since 2026-12-23: an older event without one is not gear out. "Today" on these screens is `localToday()`, not UTC `TODAY()`.
- **Damage / missing = a row in `equipment_reports`**, tagged to the event and kept after it is resolved. Optional, never a required
  inspection. Write only through `equipment_report_issue()` / `equipment_resolve_report()`: they move the item's status and restore it.
- **Mass update:** the event screen changes event fields only (purpose, dates, revenue, stages); inventory fields change on the
  inventory screen only. Both use `eqBulkForm()`, which writes only the ticked fields.
- **Cables that belong to one unit are bundled to it** (`equipment_components`: each CDJ's power / RCA / ethernet / case, each
  mixer's power / case) and get ticked with it. Speaker power cables and XLRs are a shared pool, counted, never bundled.

## Equipment rentals (313-315) — added 2026-12-28

- **One rules file: `assets/rental-rules.js`** (days, bundle price, late days, tax, wording). The public form, sign.html, the dashboard and the
  `rental` function all use it; `rental/shared.txt` ships it, so a change there means redeploying `rental` too.
- **Days are CALENDAR dates** (Fri to Sun = 2, same day = 1; times never add a day). **Late fee = half the daily rate of everything rented, per day late.**
- **equipment-list.html is the price list**; `rental_items` is what gets charged. Change one, change the other. Prices are always recalculated on the server.
- **A public signature holds no gear**; a sent private form does, and countersigning re-checks. Capacity is `equipment_inventory.rental_pool`, enforced by
  trigger against rentals AND our own events. A deleted event releases its gear.
- **A signed rental is frozen by trigger** (terms, items, prices, tax rate). Delivery, deposit, discount or an exemption = a new private form to sign.
- **`rental_*` functions are service_role only**; every read or write goes through the `rental` edge function. Countersign, Mark paid and settings are master_admin only.
- **Payment details never appear before signing.** They, the alert email, times, pickup text and sales tax live in Rental settings, never in code.
- **Sales tax and deposits are not income.** Tax goes to `rental_tax_log` (by date paid), the deposit stays on the agreement. Discount before tax; never tax a deposit.
- **Keith owns the gear; Come With LLC rents it out (Keith, 2026-12-28; 315).** The owner's share (default 80%, `rental_settings.owner_share_pct`, saved on the
  rental at countersign) covers gear after discounts and late fees ONLY: never tax, deposits, delivery or work. Owners are per kind of gear (`rental_owners`; none = Come With
  Consulting; the sub is 50/50 with Kyle Taber). The owner's cents are rounded once, Come With keeps the remainder.
- **Late fees are never taxed (Keith, 2026-12-28)**, whatever the tax setting; `handler.ts` decides, the screen only says so. Customers get the price list from
  Equipment -> "Rental price list for customers".
- **Two different lines: work CHARGED to the customer (invoice, Come With income) and WORK PAY (what a person is owed, `rental_payables`).** One never creates the other by itself.
- **Every rental's money goes through its functions** (`rental_paid / refund / charge / work_save / payout / cancel`). A rental's income, cost and invoice rows are locked to other
  screens by trigger, except settling a cost. A line added after signing goes on the invoice only, never on the signed agreement.
- **What Come With owes Keith is booked twice on purpose**: an unpaid `come_with` cost and matching unpaid `consulting` income, both `internal = true`. Any total ACROSS books must
  leave `internal` rows out (`v_pl_internal`); a single book keeps them. Kyle and contractors are costs only.
- After any change run `scripts/test_rental_flow.mjs` and `scripts/test_rental_money.mjs` side by side (`RENTAL_TEST_DEPS=<folder with playwright-core + pglite>`), then test live (§177).
  `invoice-doc/template.ts` also ships in `dj-invoice`: redeploy both.
- **An audited table needs an `id` (or `key`) column**: `audit_log.row_id` is NOT NULL and the trigger reads it from there.

## Database / Supabase migrations

- **Project:** prod is `yaytdosxfhcqatmhctzk` (`comewith-prod`). The CLI is linked
  to staging; do not assume the link points at prod. Migrations live in
  `supabase/migrations/NNN_name.sql`, numbered in sequence (… 015–019 and up).
- **Introspect before apply.** Confirm live columns / view definitions / policies
  against prod, reconcile any `[VERIFY]` refs, and show the SQL/diff for review
  before applying anything to prod.
- **Roles:** `master_admin` / `sub_admin` / `customer`. There is **no `admin`
  role.** RLS uses the helper `public.is_admin()` (= `role in ('master_admin',
  'sub_admin')`). New admin-only tables: `for all using (public.is_admin())`.
- **NEVER use a blanket `grant ... to anon` in a migration.** Specifically, do not
  write `grant all on all tables in schema public to anon` (or to `authenticated`).
  `013_grants.sql`'s `ALTER DEFAULT PRIVILEGES` already grants the right
  privileges to new tables automatically. A broad grant silently re-grants SELECT
  on **all views too**, re-exposing financial views that were deliberately revoked
  from `anon` — this caused the **016/017 regression that 019 had to fix**. If you
  ever must re-grant, immediately re-assert every prior `revoke … from anon`, and
  verify anon access in the post-apply check (financial views must return 401).
- **Financial views are anon-revoked by design** (decision E1): `v_event_summary`,
  `v_kpi_event_financials`, `v_kpi_parties`, `v_kpi_dance_infusion`,
  `v_kpi_dashboard`. Keep them revoked. Verify with an anon REST GET → expect 401.
- **Apply discipline:** apply additively, verify on prod (objects, RLS has a real
  policy — never RLS-enabled-with-no-policy, admin can read/write, anon blocked),
  then commit the migration file so tracked history matches prod.
- **`db.py` needs `SBP_REF` passed explicitly, as a LITERAL** —
  `SBP_REF=yaytdosxfhcqatmhctzk python db.py …`. Do NOT add a bare `SBP_REF` to `.env`:
  the whole point is that the target project is visible in the command you approve, and
  `db.py` echoes it back (`[db.py] project=… source=…`).
  ⚠ `SBP_REF=$SBP_REF_PROD` **does not work from Claude Code's Bash tool** (it did from a
  normal shell, which is why it was written that way). `SBP_REF_PROD` lives only in `.env`,
  which `db.py` reads for itself and which is never sourced into the shell — so it expands
  to empty, `SBP_REF=""` lands in `os.environ`, `load_dotenv()` skips the key because it is
  already present, and you get the misleading "Set SBP_PAT and SBP_REF" error naming both
  even though only one is missing. The literal form is also what Henry's allowlist prefix
  matches, so it is the only form that runs unprompted.
- **`db.py` REFUSES a migration whose number is already recorded under another file** (exit 2, nothing run; §161).
  Two sessions on the SAME machine collided on 288/289 on 2026-12-21 - it is not only a cross-machine risk. On a
  refusal: `git fetch`, take the next free number, dry-run again. `DB_ALLOW_NUMBER_REUSE=1` only if you truly mean it.
- **DRY-RUN EVERY MIGRATION BEFORE APPLYING IT.** Copy the file with `commit;` swapped for
  `rollback;` and run that first. It executes the whole thing against real prod schema and
  data, then throws it away. This caught a nested-window-function error in 142 that
  re-reading the SQL had not — and with `db.py` now allowlisted for prod, the dry run is
  the only gate left between a typo and production.
  **`rollback;` must stand alone on its own line** - `db.py` spots a dry run only that way; put
  a check query on the same line and it RECORDS the migration as applied (266, LEARNINGS §146).
- **Batch the checks — one query, one call.** Each `db.py` invocation is a separate
  prod approval, so the pre/post checks live as single UNION ALL statements in
  `supabase/checks/`: `pre_apply.sql` (edit its `targets` list, run before writing
  the migration) and `post_apply.sql` (run after; every row must read PASS). Two
  approvals per migration instead of one per check. `post_apply.sql` covers the
  anon grants behind the financial views, but still run the anon REST sweep as
  well — that exercises PostgREST end to end, which a grants query can't.
- **The anon sweep is `python scripts/check_anon_exposure.py`. Do not hand-roll it.**
  Two ways it was got wrong before, both of which reported a clean bill of health
  over a live leak (2026-08-20, LEARNINGS §37):
  - **There is no `SUPABASE_ANON_KEY` in `.env`.** The variable is
    `SUPABASE_PROD_PUBLISHABLE_KEY`. An empty apikey answers **401 for everything**,
    public or not, so a hand-rolled curl loop shows every object "blocked" and
    proves nothing. The script reads a known-public view FIRST and refuses to
    continue unless the key actually works.
  - **401 is the wrong thing to look for on a TABLE.** Views are anon-revoked and
    do answer 401. Tables carry an anon grant from 013 and rely on RLS, so they
    answer **200 with a body** — `[]` is correct, rows are a leak. Read the body,
    never the status.
- **The sweep does NOT check the five financial views. Run
  `python scripts/check_financial_views.py` as well.** `check_anon_exposure.py`
  discovers objects from the schema and is the right tool for breadth, but grep its
  output for `v_event_summary`, `v_kpi_event_financials`, `v_kpi_parties`,
  `v_kpi_dance_infusion` or `v_kpi_dashboard` and you get nothing — none of the five
  named in the rule two bullets up are in it. For months the close read its 54 confident
  lines as satisfying "all five return 401". Prod was fine; the check was decoration.
  The new script names all five, proves the publishable key works before trusting a
  single 401, and exits non-zero on any 200. **Both scripts, every close.** LEARNINGS §51.
- **`check_anon_exposure.py` DISCOVERS NOTHING — its two lists ARE the whole sweep.**
  Its own comment claimed "everything else discovered from the schema is checked too";
  there is no schema query in the file. An object named in neither `MUST_BE_EMPTY` nor
  `PUBLIC_OK` is never requested, and the closing "Nothing is exposed that should not
  be" says nothing about it. **Every migration that creates a table or view adds it to
  one of those lists in the same commit.** Grep the sweep's output for your new object
  before believing the summary line. LEARNINGS §58.
- **A new reporting view must be gated for SIGNED-IN users too (298).** Views run as their owner and 013 grants them to
  `authenticated`, and a radio listener or a DJ IS `authenticated`: until 2026-12-23 any free signup could read the P&L, cash,
  capital and 1099s, and anon could WRITE through `v_public_artists` / `v_public_link_pages` / `v_public_survey`. Every
  internal view ends `where public.internal_reader()` (or is `security_invoker = true`), and no view keeps
  insert/update/delete for anon or authenticated. `create or replace view` DROPS the gate unless you retype it. Run
  `python scripts/check_signed_in_exposure.py` with the two anon scripts, every close; `--with <migration>` tries one first.
- **`revoke ... from anon` on a FUNCTION is a no-op.** Postgres grants `EXECUTE` on a
  new function to **`PUBLIC`**, and `anon` inherits it — revoking from `anon` removes a
  grant it never separately held, and the function stays wide open. Always
  `revoke all on function public.f(args) from public, anon;` then
  `grant execute on function public.f(args) to authenticated;`. 183 got this right for
  `snapshot_kpis`; 195 got it wrong anyway, because the `from anon` form *looks*
  correct and fails silently. Only the post-apply grant check caught it — which is why
  that check runs on every migration, not just the grant-ish ones. LEARNINGS §45.
- **A DESTRUCTIVE migration ships WITH its UI; an additive one may ship ahead.** The DB
  isn't branchable, so a schema change landing before its UI is normal here — but only
  when it's additive (new column/function/table), where the old UI keeps working. A drop
  (column, function signature, tightened constraint) breaks the deployed dashboard the
  instant it applies, and the outage lasts as long as the UI takes. 196 dropped
  `task_templates.event_type` and broke the live Templates page and gap scan until the
  branch merged. Either apply after the UI is merged, or split it: add the new shape →
  ship the UI → drop the old one. LEARNINGS §46.
- **`INSERT..RETURNING` enforces the SELECT policy mid-statement.** A security-definer
  helper that re-queries the table cannot see the not-yet-visible new row, so
  `.insert().select()` fails RLS even for the creator (bit us on 097 chat DMs).
  Put row-local predicates like `created_by = auth.uid()` directly in the SELECT
  policy. RLS can be smoke-tested on prod via the Management API:
  `set_config('request.jwt.claims', …)` + `set local role authenticated` inside
  BEGIN..ROLLBACK.
- **Deactivation contract (098):** `profiles.deleted_at` set = user deactivated;
  `is_admin()` / `is_master_admin()` / `user_can_access_module()` all treat that
  profile as no-role. Any new role helper MUST keep the `deleted_at is null` guard.
- **PostgREST `max_rows` is 1000 on prod, and truncation is SILENT.** A `.select()`
  with no `.range()` is a query with an undeclared cap — `ra_events` (1,327 future),
  `ra_artists` (1,594 future) and `sc_artist_cache` (1,956) are all past it today. Page
  it, and **order by a PRIMARY KEY**: ordering by a non-unique column (`event_date`,
  `next_event_date`) lets a tie straddle a page boundary and silently skip or repeat
  rows. The dashboard has `sbAll(build, pk)`; edge functions page inline. Any cap that
  can't be paged away MUST report what it dropped (`dropped_over_cap`, `scope.capped`)
  and the UI must surface it — a silent cap reads as "that's all there is". §18.
- **A delete keyed to a fetch range must be bounded at BOTH ends.** The pull functions
  clear their own source's rows before re-inserting; `gte(from)` alone was only ever
  correct because every pull ran [today, today+90]. Once a fetch can be narrower or
  start later, a bottom-bounded delete throws away everything past the window it just
  fetched. Widening a read is not just a read change if a write shares its range.

## Strategy board / KPIs

- **Categories are derived from the METRIC KEY PREFIX in `dashboard.html`, not from
  `kpi_targets.workstream`.** `radio.*` → Radio, `site.*` → Site, and so on. Do **not**
  "tidy up" by re-filing workstream values in a migration: the deployed renderer resolves
  categories client-side, so a DB re-file would silently drop those cards from the live
  board the moment it applied. A new `metric_key` lands in the right category with no
  migration; anything matching nothing renders under **Other**. LEARNINGS §21.
- **A computed metric has no history unless something writes one down.** `snapshot_kpis()`
  runs at 06:30 UTC (after the 06:00 YouTube pull) and writes `v_kpi_computed` into
  `metric_snapshots` as `source='computed'`. If you add a value to `v_kpi_computed`, it
  starts building history automatically — but it has **no prior value until tomorrow**.
- **"Prior" is defined per metric in `v_kpi_prior`, and nowhere else.** Previous completed
  event for event metrics, previous 5 uploads for recent content, nearest-30-days-ago for
  the rest. Never fall back to the LATEST reading when history is short — that compares a
  number to itself and renders a confident permanent "no change". LEARNINGS §20.
- **A value in `v_kpi_computed` is inert until a `kpi_targets` row exists.** That is the
  seam to use when a data change must not alter the deployed board: ship the view now,
  card it with the UI later.
- **Targets are edited from the dashboard ("Edit target"), never in SQL.** Duplicate active
  rows were deactivated in 142; `v_kpi_targets_current` de-dupes by `metric_key` with
  `DISTINCT ON`, so a second active row silently wins or loses on `effective_date`.
- **Charts on this board are RIGHT-ANCHORED — labels included.** The newest data is
  always at the right edge: bar tracks right-align so the most recent event sits at a
  fixed edge regardless of how many bars there are, and a sparkline's latest point is its
  last one. So chart titles and captions right-align too (`.cat-chart-cap` is
  `justify-content: flex-end`, with any secondary note pushed left by `margin-right:auto`
  so a note-less title does not fall back to the left). Bars also have a fixed preferred
  width that only shrinks on overflow — `flex: 1` makes three events fill the screen and
  stops reading as a chart at all. This took three corrective passes after merge (#9,
  #12, #15); match it rather than rediscovering it.
- **Never render a blank as zero.** "0" and "cannot be measured" are opposite claims.
  Progress bars only draw where a value AND a target exist; funnel conversions return null
  when the denominator is missing. LEARNINGS §23.
- **The funnel's ticket CTA is on the HOMEPAGE, not `event.html`.** `event.html` reads
  `v_public_recap` and is a retrospective archive page with no CTA at all, so ticket clicks
  record with `path='/'` and are matched to an event by comparing `link_url` to
  `events.ticket_url` (query string stripped both sides). **The beacon cannot backfill** —
  an event's `ticket_url` must be set BEFORE promotion starts or every click before it is
  lost. Keep `v_event_funnel` / `v_site_exposure_30d` anon-revoked like the other
  financial-adjacent views.

## Task templates (named SETS, since 196 — not per-event-type lists)

- **A template is a named SET of steps, and sets are FREE.** `task_template_sets`
  ("Party — standard", "Event Template v2") holds ordered `task_templates` rows via
  `set_id`. There is **no `event_type`** anywhere in the model — it was dropped in 196.
  Any set can be applied to any event; you pick which one when you build the checklist.
  Don't re-introduce a type filter "to tidy the picker" — keeping a v2 alongside v1 and
  trying it on one event is the whole point.
- **`events.task_template_set_id` is which set that event RUNS**, and the calendar gap
  panel measures "N of M steps missing" against it. It is written on the **first task
  actually created**, never when the set is merely picked, so an abandoned run can't
  relabel an event. An event with no set gets "no checklist picked", which is a
  different problem from "its set is empty" and is fixed on a different screen.
- **Decide and write are separate: `plan_event_tasks(event, set)` writes NOTHING**;
  `generate_day_of_tasks(event, set)` loops the plan and inserts. The dashboard walks the
  plan a step at a time so each can be edited or skipped. Any new surface must go through
  the planner — a preview that decides for itself is a third copy of the rules (the gap
  panel is already the second) and will drift silently. LEARNINGS §43.
- **Skip means skip THIS event.** Nothing is written, so the step still shows as missing
  and can be generated later. Removing a step for good is an edit on the Templates page.
- **`tasks.template_id` is the template link — NOT the title.** Steps are renamable at
  creation time, so title-matching would read a renamed step as missing forever and
  re-create the original next to it. Suppression and gap detection match on
  `template_id`, with the title kept only as a pre-195 fallback. LEARNINGS §44.
- **Gear and soundcheck steps are derived from the EVENT** (`cw_providing_gear`, the
  performing participants), not from a set, so they're offered whichever set you pick.
  They have no `template_id` and stay title-suppressed.
- **Phases order by MEANING** — planning → promo → day_of → wrap. `order by phase` is
  alphabetical and puts day_of first; harmless in a bulk insert, nonsense when a person
  is being walked through it.

## Planning / FP&A (the Planning tab, 197-202)

- **The unit of planning is an OFFERING, not an event.** `plan_offerings` is a
  repeatable thing you sell - a party, a DJ booking, a rental, a production gig -
  with a price, costs that scale with it, and a count per month. `creates_event`
  is a **flag**, not an assumption (a rental books no event), and `scale` is
  abstract and named per offering via `scale_label` ("Paid attendance", "Units").
  That indirection is deliberate: the same four tables model a SKU. Do not
  hardcode "event" into anything here.
- **Line bases are `per_unit` / `per_scale` / `pct_revenue`, and `pct_revenue` is
  EXPENSE-ONLY by constraint.** A percent-of-revenue income line is defined in
  terms of itself; forbidding it at the schema keeps every view a plain aggregate
  with no evaluation order to get wrong. `pct_revenue.amount` is a **percent**
  (6 = 6%), never a fraction.
- **`plan_offering_lines.category` must be a REAL P&L category.** It is the join
  key: `v_plan_vs_actual` matches plan to actual on `(period, ledger, section,
  category)`. Putting the unit's NAME there is exactly what broke the legacy
  `budget_lines` rows, which reported 100% variance silently for their whole
  life. LEARNINGS §47.
- **`budget_lines` rows with `version_id is null` are LEGACY and invisible to the
  planner.** The 37 hand-built rows are preserved as history; every planner view
  filters `version_id is not null`. Never "tidy up" by back-filling a version
  onto them - that double-counts against the offerings seeded from them.
- **Nothing in the planner may reach the P&L.** Plan rows live in their own
  tables and no view that computes actuals reads them. This is the separation 178
  established so a forecast can never be mistaken for money (LEARNINGS §33). A
  new planning view must not be joined into `v_pl_monthly` or anything under it.
- **A published round is frozen by TRIGGER** (`plan_frozen_guard`), not by the
  dashboard - a client-side guard is bypassed by any REST token, and actual vs
  forecast is meaningless if the forecast can be improved afterwards. Publishing
  **snapshots** the live plan rather than closing it: the `working` version stays
  editable forever, which is what a rolling forecast needs. Exactly one `working`
  version exists (partial unique index).
- **Copying into a published round is impossible by design, so publishing is a
  function.** `plan_publish_round()` creates the version in a transient state,
  fills it, then marks it published - all in one transaction. Do not try to
  reimplement it as client-side steps; the trigger will refuse them, and a
  half-copied round is worse than none.
- **`needs_review` / `provisional` are load-bearing, not decoration.** Lines
  seeded from a lump sum whose category could not be derived carry
  `needs_review`, and the board must present that offering as provisional rather
  than settled. Equally, `has_cost_model` / `has_revenue_model` exist so a
  missing side renders as "no cost" instead of a confident 100% margin - a `$0`
  line asserts "this costs nothing", which is a different claim from "not
  modelled yet". LEARNINGS §26, §48.
- **A pricing line is `quantity x rate`, and `quantity` composes with `basis` (203).**
  `per_unit` -> qty x amount ("2 DJs at $200"). `per_scale` -> qty x amount x scale,
  i.e. quantity is a multiplier ON TOP of the scale driver ("2 drinks a head"), and
  the ordinary case of qty 1 still reads as "$25 a head". `pct_revenue` -> quantity is
  **pinned to 1 by constraint**, because a percentage has no count; the UI must not
  offer a quantity box there, and switching a line onto `pct_revenue` has to send
  `quantity: 1` in the same write or the save fails a check constraint. `pct_revenue`
  is also expense-only, so **never offer it on an income line** - the schema refuses
  every save. `unit_label` ("tickets", "DJs") is display only; nothing computes from it.
- **The category box on a pricing line is a CONTROLLED LIST**, built from
  `v_pl_monthly` plus `revenue_streams` - the set a plan line can actually join to.
  Free text there is how a line reports 100% variance for its whole life without ever
  saying anything is wrong. A new line is created with an EMPTY category and
  `needs_review = true` rather than a plausible guess, and the confirm tick refuses to
  clear the flag while the category is blank.
- **`plan_offering_lines` is NOT versioned, so a published round is only half frozen.**
  `plan_publish_round()` snapshots volumes, overrides and overhead; the views join
  lines live with no version filter. Editing a price today therefore changes what a
  PUBLISHED round says it forecast - the exact thing the freeze exists to prevent.
  Known and open as of 2026-08-27; see CARRYOVER. Do not build anything new that
  relies on a published round's numbers being stable until it is fixed.
- **The forecast maths is implemented TWICE - in SQL (`v_plan_monthly`) and in JS
  (`planModelMonth`)** - because a lever that needs a round trip before it shows
  the answer is a form, not a lever. The view is the source of truth and is what
  a reload reads. **If you change one, change the other**, or the number you type
  against stops matching the number you reload into.
- **Parties have no per-head pricing yet, and that is a data fact, not an
  oversight.** There is not one paid `ticketing` row against any event of type
  `party`; priced tickets exist only for Dance Infusion. Do not seed a ticket
  price to "make the lever work" - it would feed straight into every forecast
  figure as invented evidence.

## Series contract (events.series)

`events.series` is free text. KPI views match it **exactly**. The Log Event form
MUST write `series = 'Come With Parties'` for parties and `series = 'Dance Infusion'`
for DI events, or those KPIs read empty. `'Come With Production'` is services
(we run someone else's production), not parties. `'Bookings'` (type `gig`,
added in 095) is when we're the **booked talent** at someone else's event —
performance fees go there, never under Production. The host/client who booked
us goes in `events.owner_actor_id` ("Host / booked by" in the edit-event modal).
`'Come With Consulting'` (type `gig`, 244) is work for Keith's separate sole
proprietorship: **the series decides the books**, and its money lands in the
`consulting` ledger (see "Come With Consulting" below).

**Search before you create.** Before inserting an event, `name ilike` across all
dates (not just your new slug); before an actor, search name and email; before
entering a cost by hand, search the card imports for it. 245 created a second
"Hulaween" next to Keith's July one and double-booked two tolls that were already
imported; 248 had to merge them. LEARNINGS §122.

## Come With Consulting (244-248) — added 2026-11-16

- **Three sets of books: `come_with`, `dance_infusion`, `consulting`.** Consulting is
  Keith's SEPARATE SOLE PROPRIETORSHIP: all JSD Drip work. Frick Frack BlackJack work is
  Come With for now. It is a ledger, not a category under Come With. Lost Lands
  (CW-2026-0002, paid into Come With's bank) deliberately stays Come With.
- **One rule decides the books in the dashboard: `ledgerForSeries()`** (Dance Infusion ->
  DI, Come With Consulting -> consulting, else Come With). The event Money panel, Record
  revenue and bulk event moves all go through it. Don't add a sixth copy of the regex.
- **Any form that lists ledgers lists all three, and keeps the value it was given**
  (`LEDGERS` / `ledgerOptions()`). A two-option select rewrote a third ledger as
  `come_with` on save. Add a ledger = audit every select that writes one.
- **An invoice is FROM its ledger's issuer.** `invoice_issuers` (master-only, like
  `invoice_settings`) is SPREAD over `invoice_settings` in `invoice-doc` and in
  `invSettingsFor()`: its nulls win, so a blank Consulting bank field prints blank and
  never Come With's account. Consulting numbers are `CWC-YYYY-NNNN` from
  `next_invoice_no(ledger)`; Come With / DI keep the shared CW- series. One invoice = one
  ledger (mixed rows are refused).
- **Consulting's personal-card costs are its own money: `funded_by='business'`.**
  `v_capital` has no ledger filter, so `owner` would read as Come With owing Keith.
- **Consulting has no business bank. `cash_source='bank'` on a Consulting cost means
  Come With's bank paid it.** `v_cash_position` counts it (248), and Consulting then owes
  Come With. Keith settles that by offset: mark personal-card Come With costs of the same
  total `reimbursed_at`, with the reason on every row involved. LEARNINGS §122.
- **The gear is Keith's, not Come With LLC's (Keith, 2026-12-07).** Equipment purchases go on the
  `consulting` ledger, category Equipment, described "Owned by Keith (Come With Consulting), rented to
  Come With LLC". Never file a gear purchase on `come_with`. LEARNINGS §139.
- **Dance Infusion is ELA's fundraiser for tax** (its money flows through the Emerging Leaders
  Alliance). The `dance_infusion` ledger is an operating book for running the event, not a Come With
  tax book. "Founder money = sponsorship" (§125) is a display rule, not a tax ruling. §139.
- **Simplifi exports omit rows Keith marks Excluded** (most big work purchases). When a payment is
  "not in the export", ask for the Excluded rows. §138.
- **Barter is income.** Work paid in kind (Hulaween's $1,350 joggers rev-share buy-in) is
  invoiced and recorded as PAID with method `other` / reference "In kind", not comped to
  $0. LEARNINGS §118.
- **Receipts ride with the invoice email (247, `invoice_attachments`).** Row present =
  attached. An expense's own `receipt_path` is attached by path (one upload serves both).
  An unreadable file FAILS the send. **Invoice PDFs fit one page down to 80%** (§124).
- **Sending from a script:** `invoice-doc` accepts the project's `sb_secret_…` key (the
  `type: secret` key from `/api-keys?reveal=true`), not the legacy service_role JWT
  (§121). Read in memory, never printed. Sending is outward-facing: only on Keith's say-so.

## Block Planner (`planner.html`, `block-planner` fn, 258) — added 2026-12-04

- **Google writes go through `engine.ts` / `google.ts` only, and only to calendars
  `core.isAllowedFor()` passes**: Keith = the 5 in `ALLOWED_CALENDARS`; anyone else = ONLY their own
  main calendar (calendar id == their @comewith.org sign-in email). Both locks are in code. A patch
  body is `{ description }` only, to the INSTANCE id, `sendUpdates=none`. Never add reminders, never
  edit a series, never write a calendar not allowed - each is a tested refusal. §132.
- **The one INSERT (264): `google_push` puts a person's planner-only series on their own calendar**,
  on a button press, body from `core.seriesEventBody()` (summary/description/start/end/recurrence/
  reminders off), checked by `assertInsertBody()`. Once on Google, Google is the series' home: the
  planner refuses to edit or delete it (change it in Google). Keith never pushes; his blocks are his.
- **Every admin has a planner (264), Google optional.** A planner-only block is a
  `planner_block_series` the function materializes into `planner_blocks` (`source='local'`,
  calendar `planner:<user id>`, id `loc-<series>-<yyyymmdd>`); it never reaches Google. A Google
  instance at the same start ADOPTS the local one (tasks move, local row goes). Past local blocks are
  never touched - they are history. Per-person tokens: vault `planner_google_refresh_token:<uid>`.
  First open = a 3-step walkthrough (blocks -> adding tasks -> Google, skippable), `planner_profiles.setup_step`.
- **◐ "worked on, not done" CLOSES the task out of that block at once (Keith, 2026-12-26)** and it is an open, unplanned task again,
  even while the block is still running. The link (`outcome='worked'`) stays as history WITH its minutes; it is never a plan (`planLinks()` /
  `openLinks()`, and `calTaskPlan()` in the dashboard - change both), so no carryover or re-home prompt. The next block starts with EMPTY minutes:
  never copy `est_minutes` forward. `est_minutes` is an estimate until the link is worked or completed, then it is the time log; `timeLogged()` adds
  up only those and counts blank sessions out loud. Adding a task back to the same block re-opens that row, time kept. §176.
- **Blocks are a LAYER on the dashboard calendar, never rows in `events`.** §131.
- **Every planner table is OWNER-only** (`owner_user_id = auth.uid()`): Keith's personal
  calendar is in there; master_admins do not see each other's planners.
- **A GCal delete FLAGS (`deleted_in_gcal`), never removes**, and the block's tasks stay until
  Keith re-homes them. Carryover is a prompt, never an automatic move.
- **Google auth is Keith's SIGN-IN (260), not a key file**: Internal OAuth app in GCP project
  `comewith-planner`, refresh token in vault (`planner_google_refresh_token()`, service_role only),
  `block-planner-oauth` deployed `--no-verify-jwt` with its own owner check. Service-account keys
  are blocked by the org's Secure-by-Default policy; `GOOGLE_SA_JSON` still wins if ever set.
- **Acting on Keith's planner from a script = the `block-planner` fn with the project's `sb_secret_…` key** (the `type: secret`
  key from `/api-keys?reveal=true`; the legacy service_role JWT answers 401). Single actions then run as the site owner
  (`assign`, `set_outcome`, ...) and rewrite the Google description through the engine. Never write the tables directly.
- **Not connected = documented no-op** (`planner_state.last_sync_status`), writes stored as
  pending and caught up by the next sync's checklist reconcile.
- **A new task source is an adapter (`adapters.ts`), not a migration.** JSD Ops is linked (2026-12-08, §143): the
  `jsdops` adapter calls JSD's five `public.jsd_planner_*` functions with JSD's public key + a planner key that acts as Keith
  in JSD (secrets `JSD_OPS_URL` / `JSD_OPS_PUBLISHABLE_KEY` / `JSD_OPS_PLANNER_KEY`; JSD keeps only its SHA-256). **Site owner's
  planner only** (`ctx.isSiteOwner`): nobody else's planner may read or write JSD tasks with Keith's key. After every write action
  and every cron sync, `jsdmirror.ts` sends JSD a COPY of the owner's planner blocks (-60..+60 days, planner_key only, no
  descriptions); it never fails the request (`jsd_mirror` in the reply). JSD only displays the copy. Key made / replaced from the
  jsd-ops repo: `node scripts/planner/link-comewith.mjs <JSD user id>`; turned off in JSD (`core.planner_bridge_revoke`).
- **The team sees WHO planned a task and WHEN, through `planner_task_plans()` only (263).** Keith's
  call, 2026-12-07: block title + start/end of real blocks (`planner_key`, not deleted), Come With tasks,
  admins only. Never widen it to descriptions, calendar ids or context events, and never loosen the
  owner-only RLS on the planner tables to get there. Only the block's owner moves/removes (via the
  edge function); the Tasks board's Planned column and the pop-out's blocks filter are the two readers.

## DJ booking tool (`bookings.html`, 269) — added 2026-12-20

- **The DJ MVP is the priority** (Keith, 2026-12-20): bookings → a user-ready radio search tool → a
  flash drive / Rekordbox catalog tool. Beta user Kristen London. Build for an outside DJ, not for Come With.
- **A DJ's gigs are their business, not Come With's.** `dj_bookings` / `dj_booking_payments` are OWNER-only
  (`owner_user_id = auth.uid()`), anon-revoked, and never joined into `events`, the P&L or KPI views.
- **The tool is unlocked by `dj_is_artist()`** (a login linked by `actors.user_id`), not by role. New logins stay
  `customer`. Logins are made by `dj-account` (master only, refuses the owner's email and an account already linked
  to another actor). There is no unlink: `actors.user_id` is also the staff alias link (§ user management).
- **Paid is DERIVED** (payments reach the fee), never a status. A null fee is "not set", never $0.
- **"Paid" means paid TO THE ARTIST - an artist never sees Come With's revenue (Keith, 2026-12-21; 277).** On a booking
  Come With booked (`come_with_event_id`), the fee is what Come With pays the artist and the payments are Come With's
  PAID expenses to the artist's actor on that event, synced by `dj_sync_cw_payment()` (`cw_expense_id`). Never load a
  client's payment to Come With (a CW- invoice, an income row) or the client's price into an artist's booking: 271 did,
  and 277 had to remove four rows.
- **Public gigs:** `is_public` + confirmed/played joins `v_artist_gigs` with `event_id` null — date, event, venue only.
- **Contacts are the artist's own (`dj_contacts`), never Come With's `actors`.** Same shape (person/company/venue + roles)
  but owner-only. Every place an artist enters a person uses the pick-or-add picker; the booking keeps a `promoter_*`
  snapshot for the calendar feed. A "Book me" request adds/links its sender by email.
- **Come With's people reach an artist's contacts only through `dj_search_cw_people()` (274)**: admins who are artists
  (Keith) can copy an actor or guest into their OWN `dj_contacts` (`cw_actor_id`/`cw_guest_id` keep the link). It returns
  nothing for anyone else and never writes back. Never give an outside DJ a read on `actors` or `guests`.
- **A booking's venue is a contact too (275)**: `venue_contact_id` + the `venue_name` snapshot (public gigs, ICS and
  invoices print the snapshot). Admin-artists can pull a venue from Come With's `venues` / org actors through
  `dj_search_cw_venues()` only (copy keeps `cw_venue_id`). Set times and show times are optional add-on rows; the ICS
  block is the set, else the show.
- **An invoice TO Come With is the one door into Come With's books (276).** `dj_invoices.to_come_with` + dj-invoice
  `file_cw` writes ONE `expenses` row (status `invoiced`, Contractors, vendor = the artist's actor, on the booking's
  `come_with_event_id`, `external_ref 'dj_invoice:<id>'`), only for an artist on that event's lineup or an admin; a paid
  bill is never touched. Settling the expense does NOT mark anything paid: it lands on the booking as an UNCONFIRMED
  payment carrying Come With's details, and only the artist's "I received it" (`dj_confirm_payment`, 279) counts it and
  pays the invoice; "Not received" writes the dispute onto the expense. A contractor confirms receipt. Such an invoice is
  never netted against the booking's payments (the client paid Come With, not the artist). The ledger rule there is a
  copy of `ledgerForSeries()` - change both.
- **Being on a Come With lineup MAKES the booking (283).** A trigger on `event_participants` (any artist with a login, not
  `guest`) creates it (`external_ref 'cw:<event>'`, fee = `ep.fee`, set times, venue, status from the event); later lineup /
  event edits overwrite a field only while it still holds Come With's last value, so an artist's own edit wins. Off the lineup
  = an unplayed booking is cancelled, never deleted. Those triggers swallow their own errors: they must never fail a dashboard
  write. Editing a `dj_contacts` row rewrites the `promoter_*` / `venue_name` snapshot on that artist's bookings.
- **Every change is recorded (284, `dj_activity`)** by trigger on bookings, payments, invoices, costs and contacts: who
  (`by_cw` = Come With's side), when, old -> new, and the REASON. Declined / cancelled bookings, voided invoices and payments
  not received REQUIRE a reason code; the codes are a CHECK in the DB and `REASONS` in assets/dj-bookings.js - add one in
  both. The log trigger never fails the write it records. `dj_confirm_payment` sets `dj.by_artist` so the artist's own
  confirm/dispute is not logged as Come With's (285).
- **"No fee" is a decision, not a blank (293):** `no_fee` + a REQUIRED `no_fee_reason` code (REASONS.nofee; CHECK in the
  DB) stores fee 0, counts $0 earned and stops the "record your fee" prompts. A blank fee still means "not agreed yet".
- **A booking carries Social links and People tagged (290):** `dj_booking_links` (photo/video/post/flyer/handle/event page,
  a URL and/or a handle) and `dj_booking_people` (the artist's OWN contacts, with a role; a tag is never a payer). Both
  owner-only, guarded to the owner's booking AND contact, logged, on the live feed. A tagged contact counts as part of
  that gig on the Contacts screen (`bookingsOf()`).
- **A booking's customer (`client_contact_id`) is who PAYS, when it isn't who booked you**; null = the same person. Invoices
  bill the customer first. Public profile extras (`actors.socials` jsonb, `based_in`, `genres`) are written only by
  `artist-self` (whitelisted keys, http(s) links) and read by artist.html via `v_public_artists`.
- **A gig's money sits on the GIG's date (Keith, 2026-12-21)** - its worth (fee, else invoiced, else paid), its payments
  and its costs, whenever they were paid or spent - in `gigMoney()` / `rangePL()` / `yearTotals()` / `homeStats()`. Only
  business costs (no gig) use their own date. Every played or booked gig shows in its month even with nothing paid yet
  (Refuge was missing because only money that had MOVED was listed). A gig's new cost defaults to the gig's date.
- **The tool updates live (292):** the five dj tables are in `supabase_realtime`; the page reloads on any change to the
  artist's own rows (RLS-scoped) and when a backgrounded tab returns. An open form is never overwritten.
- **Money is filtered by ONE filter set (month range + gigs / type of work / who pays)** that drives the tiles, chart, every
  tab AND the export (`rangePL()` in assets/dj-bookings.js). Filtering by gig leaves business costs out, and says so.
- **An artist's own calendars are READ-ONLY and never stored (287, `dj-ext-calendar`).** `dj_settings.ext_calendars` holds
  their private iCal links (owner-only); the function reads them for the signed-in caller only (https, public hosts, 5 MB,
  9 s), parses with `ics.ts` (tested) and returns events in a window. Nothing is written to their calendar or kept.
- **A gig links to what it is**: `v_artist_gigs.has_page` (= featured, i.e. `event.html?id=` has a recap) on artist.html and
  in the booking tool; an artist's own booking opens the booking.
- **An invoice's payments are recorded AGAINST it (282, `dj_booking_payments.invoice_id`)**: confirmed payments linked to it,
  plus - ordinary invoices only - the booking's unlinked, non-Come-With payments. Partial is DERIVED, never a status. The rule
  is in `invPays()` (bookings.html) AND dj-invoice `buildDoc` - change both. A send after the first is a REMINDER, logged in
  `dj_invoice_sends` (written only by dj-invoice). Ticked files (`dj_invoice_attachments`) ride with the email; an unreadable
  one fails the send. Costs (`dj_costs`, 280) are the artist's own.
- **Artist invoices use invoice-doc's renderer, not a copy.** `dj-invoice/shared.txt` lists `invoice-doc/template.ts`
  + `pdf.ts`; `deploy_edge_function.py` ships them. Change the template there and redeploy BOTH functions.
  Sent "<Artist> via Come With" from FROM_EMAIL, reply-to the artist. Sending is the artist's action, never ours.
- **User notes are the dashboard's Notes, from the artist side (295).** Same `feedback_log`, `origin='user'`; artists reach only
  their own, only through `dj_note_*` / `dj_my_notes()` - never loosen `feedback_log` RLS. They are priority: listed first. RESPONSE
  = a team reply or Done, stamped by trigger. `v_user_note_kpis` is the only definition of the numbers (page + Strategy board).
  A user note made into a task stays open until someone ticks Done. §163.
- **Import links rows to contacts by `matchPerson` / `matchVenue` (assets/dj-bookings.js)**: same email, phone or exact name =
  automatic; similar = the artist picks. Never auto-apply a similar name.
- **A company, collective or venue is ONE contact with people and stages under it (306).** A person's `org_id` is where they
  work (`company` is its snapshot, set by trigger); a venue's stages are `rooms`. A booking's `contact_id` is the company / venue
  (or a person with no company), `booker_person_id` the person there, `venue_room` the stage. "Elsewhere Chatroom" is always built
  by `dj_venue_label()` = `venueLabel()` - change both, and `dj_contact_snapshots()` = `bookerSnapshot()`. Never add a contact per stage.
  Venue types and people's functions are the same codes as the dashboard's venues (`VENUE_TYPES`, `CONTACT_FUNCTIONS`).
- **A free gig = `no_fee` + a reason, never a `pay_type` (306).** The DJ tool says "Free gig", never "comp" (Keith); a sheet may still say comp. The Payment type box drives `no_fee`. `fee` is
  always the ARTIST's share; `set_total` / `dj_count` only work it out. Pay per hour (`payPerHour`) uses typed hours, else set times
  up to 12 h; comps and gigs with no hours are left out and the coverage is shown. Never render it as $0.
- **A person or collective can be at MANY venues (307), on both sides.** `dj_venue_contacts` (DJ tool) = `venue_contacts` (back end): one row per
  contact per venue, with the job there. `org_id` stays the ONE place a person works. Read them through `folkAt()` / `peopleAt()`; a linked
  promoter's other gigs never count as the venue's (`bookingsOf`). Back end: Actors -> "+ venues", or the venue's Contacts.
- **A stage an artist adds WAITS FOR APPROVAL before it reaches our venue (Keith, 2026-12-26; 310).** The `dj_rooms_to_venue()` trigger only writes
  `venue_room_adds` as `pending` (linked venues on the public list) and bells the master admins; `decide_venue_room()` is the one thing that adds it to
  `venues.rooms`. Dashboard -> Venues -> "Stages to approve". The artist uses it on their own gigs meanwhile. A decline is remembered, never re-asked;
  an approved stage is ours. `venue_room_key()` = `roomKey()` - change both. **Hand-typed venues never come to the back end** (Keith).
- **A trigger that writes an AUDITED table from an artist's request puts their login in `audit_log.actor_id`, which blocks deleting it (309).**
  Queue the change for an admin to make, or clear `request.jwt.claims` around the write.
- **The e2e's test stages only ever sit in `venue_room_adds`**; it tests the approval inside begin/rollback, so the real Elsewhere never changes.
- **DJ tool work is logged in Notes under page `DJ tool: <screen>`**; only what is live gets marked done. **A note belongs to whoever raised it, and they
  see what came of it (Keith, 2026-12-26; 311):** an artist's feedback goes under THEIR login (`origin='user'`, their own words), the result is a
  `feedback_replies` row, never text added to the note. `dj_my_notes()` lists every `DJ tool:` note under that login. Dashboard: any note -> "Result".
- **An event has a stage (`events.venue_room`, 311).** `event_room_guard()` spells it like the venue's list, adds a new one to the venue (the team needs no
  approval) and clears it when the venue changes. Always show `dj_venue_label(venue, room)` = `venueAt()` (dashboard) = `venueLabel()` (DJ tool) - change all
  three; control.html has a one-line copy. Any new screen that shows an event's venue selects `venue_room` too. It syncs to the lineup's DJ bookings.
- **All DJ tool help text is `assets/dj-help.js`**: info icons (`TIPS` by element id, `DRAWN` for tiles) and the "How it works" map (`STEPS`). Change a feature ->
  change its text there; the unit test fails if an id is gone. An icon is a `<span role=button>`: a real button inside a `<label>` steals its input's clicks.
- **Merge = `dj_merge_contacts()` only**, one transaction; a different email / phone / name goes to the notes. Never person into company.
  A new column or table that points at `dj_contacts` must be added to that function, or a merge leaves it on the dead row.
- **Actors merge through `merge_actors(keep, drop, check)` only (312)**, master admins only (it moves payees). It reads the foreign keys from the catalogue, so a
  new table pointing at `actors` is covered; a new UNIQUE key per actor, or an actor id kept in an array / jsonb, must be added by hand. `check = true` is the preview.
  A login is never merged away; the other row is archived with `merged_into`. After any change: `supabase/checks/merge_actors_test.sql` (all PASS, rolls back).
- **Role boxes follow the kind** (`CONTACT_ROLES`, `roleBoxes()`); nothing is ticked by default, and `venue` is written for venues, never shown.
  Jobs (`CONTACT_FUNCTIONS`) are one list in three places: assets/dj-bookings.js, dashboard.html, the CHECKs on both dj tables.
- **A stage links by itself only when that venue is known to have it**; two spellings, or a venue named like its event, are asked.
  "To tidy" in Contacts runs the import's rules (`matchImport(rows, cx)`) over gigs that hold only text; the ARTIST runs it, never us.
  Importing a sheet again fills BLANKS on gigs already in (`fillBlanks`). An old tab may not import (`newerVersion()`).
  After any change here: `node scripts/e2e_dj_bookings.mjs` (throwaway artist on prod, ~20 s, cleans up; `--live` after deploy). §170.
- **Every artist can search the public venue list: `dj_public_venues()` (296).** Public = `source='scene'`, an `ra_id`, or
  `venues.public_listing`; never TBA rows, never `contact_*` / notes (a venue's published number is `public_phone`). New rooms get
  their details from `scripts/enrich_venues_public.py --write` (dry by default, fills blanks only).
- **Every screen exports through ONE box (319, 2026-12-30): `openExport(kind)`, and `X_SRC` says what each screen hands over** - the rows it shows, with its
  own filters. Columns live once, in `XCOLS`. A new list = an `XCOLS` entry plus a row in `X_SRC`; never a second export path. File formats are pure functions in
  `assets/dj-share.js`: CSV cells are disarmed there (public "Book me" text lands in these files), and `.ics` follows the calendar feed's privacy rule and UIDs.
- **✉ opens the artist's OWN mail, it never sends (319).** `dj_settings.email_app` (codes = `MAIL_APPS` = the CHECK; add one in both), asked once by `withMail()`, changed in
  Settings -> Email. Open the tab inside the click, before any await, or the browser blocks it. A phone always gets `mailto:`. Webmail links can't carry a file: download it and
  say to attach it. We can't know they pressed Send, so never log it as sent; the one exception is a draft invoice, marked sent because a draft's link is dead.
- **The calendar is a one-way ICS feed (`dj-calendar?t=<calendar_token>`)**: status, event, venue, times, contact name
  only - never fees, emails, phones or notes. Rotating the token kills the old link.
- **The "Book me" form** goes through `dj-booking-request` (no JWT, service role): unknown, private and closed
  artists all get the same 404; honeypot + 3/sender/day + 30/artist/day.

## Mailing segments (brand delineation)

Two-level segments on `subscriber_segments`, established 2026-07-13:
- **Brand rollups** (what campaigns target): `come_with`, `dance_infusion`.
  A subscriber can hold both. Unsubscribe stays **global** (one master list).
- **Per-event segments** (cohort history): **the event SLUG** (`come-with-7-11`,
  `dance-infusion-3`) - it is what both importers write (`control-center.js` eventSeg,
  `import-engine.js`). The code-style `di-01-2025-09` / `di-02-2026-05` are legacy from the
  June backfill; don't hand-tag a new event that way or the next import splits it (249).

Every event import MUST add BOTH the event segment AND the matching brand
segment. Public signup widgets pass the brand segment (`come_with` on the
homepage; DI pages must pass `dance_infusion`). Never re-subscribe an
unsubscribed email during an import (e.g. `chaddercheesy@gmail.com`).

**Campaign stats come from `mailing_events`, and `resend-webhook` ignores
`email.sent`.** `send-campaign` already writes the `sent` row; storing Resend's echo
doubled every campaign's Sent and made the attribution lookup error, orphaning every
later delivered/opened event (213 repaired it; LEARNINGS §71). Count every card by
unique recipient, and never `.maybeSingle()` on a lookup another system can duplicate.

## Social calendar v2 + the Claude connector (217, 2026-10-02)

- **`social_posts.caption` IS the final caption** (relabelled "Final caption"; there is
  no duplicate column). `claude_caption` is Claude's draft and is written **only** by the
  `social-mcp` connector — a trigger refuses it from any signed-in user. "Use this"
  copies the draft into `caption`; nothing in the dashboard writes `claude_caption`.
- **Hidden ≠ dropped.** The v2 editor hides channels, series, event,
  drafter/approver, CTA, destination URL, asset status, tasks and attached content, and
  `savePost()` writes **only the visible fields** so their data stays. Adding a field
  back means adding it to the patch too. LEARNINGS §85. **Owner came back on 2026-10-12**
  (Owner box + `owner_id` in the patch); anyone on the team can change owner and stage —
  there is deliberately no per-person stage limit (Keith's call).
- **Stage pipeline: idea → drafted → ready → approved → scheduled → posted.** `review`,
  `planned` and `archived` are still legal in the CHECK and still labelled; dropdowns
  use `socialStageList(cur)` so a row holding one keeps it. Never narrow that CHECK.
- **The connector (`supabase/functions/social-mcp`) has exactly seven tools and no
  delete.** `log_results` writes ONLY `results` (merged, never replaced) and only at
  stage `posted`; the editor's result boxes must list the same five metrics (views,
  likes, comments, shares, saves) or a save wipes the missing one. Otherwise it never
  writes `caption`, only edits posts at `idea`/`drafted`, creates
  skeletons at `idea` owned by Janelle, signs notes `author_name = 'Claude'`. The rule is
  enforced in the zod schema, in `tools.ts` and in the DB (§84) — keep all three.
  Every call, refused ones included, goes to `connector_log`.
- **`update_post_meta` (288) is the one connector write past `drafted`**: title / date-time / platform / format /
  owner only, never at `posted`, and at approved/scheduled only with `keith_approved: true` + a reason - which also
  bells the owner. Every change adds a Claude note and logs old -> new. Claude sets the flag ONLY after Keith agreed
  that exact move in chat. Never widen it to stage, account, captions or results. LEARNINGS §158.
- **YouTube is Keith's; one item on two platforms has two owners (Keith, 2026-12-21; 289).** Every
  `platform = 'youtube'` post is owned by Keith (asserted in 289). Keep YouTube and Instagram DISTINCT,
  but where the same thing goes out on both the same day, make it ONE `both` item: `owner_id` = the
  YouTube / SoundCloud side (Keith), `co_owner_id` = the Instagram side (default Janelle). Badges render
  per platform (▶K ◎J); owner filters, Approve and the connector's bells cover both owners. Only `both`
  has a co-owner - a single-platform save clears it. LEARNINGS §159.
- **Platform + owner (288):** `social_posts.platform` is instagram / youtube / both; formats follow it (YouTube:
  short / video / community; IG: reel / carousel / story / post). New-post owner default: YouTube or both -> Keith
  (`profiles.is_owner`), Instagram -> Janelle - in the editor AND the connector. Badges K/J/M come from
  `socialOwnerKey()`; Keith is the site owner, never an email match.
- **Reel -> Short hand-off (288):** an IG/both reel getting an asset (`asset_url` Drive link or `asset_path` in the
  PRIVATE `social-assets` bucket, 50 MB project cap) bells Keith BY TRIGGER; "Make YouTube Short" is
  `social_make_youtube_short()` (one transaction, idempotent, twin linked both ways). Download = signed URL only.
  Live test: `python scripts/e2e_social_v3.py`.
- **The secret is the URL path segment** (`/functions/v1/social-mcp/<SOCIAL_MCP_SECRET>`,
  deployed `verify_jwt = false`). It lives in the desktop `.env` and as a Supabase
  secret, never in git. Rotating it = set a new secret + re-add the connector in claude.ai.
- **The episode's calendar item is ONE rule since 289: `social_release_card()`**, called by
  `radio_publish_station()` (scheduled go-live) AND `sc-connect` finalize (manual Go live, via rpc).
  It folds the drop into the planned "CWR EpN release" item (station_id, else that title within 10
  days) - platform both, Keith + Janelle, link + a note - and only creates the item when none is
  planned. Never add a second insert in either path; `radio_post.test.ts` checks. Nothing
  auto-creates a recap.
- **Bulk re-classification goes through a plan, by id** (`scripts/plan_social_reclassify.py`
  → a migration of per-id UPDATEs that each must hit 1 live row, with checksum asserts
  on caption/stage/date/owner and on deleted rows). 219 is the worked example.
- **After any connector change: `python scripts/e2e_social_mcp.py`** (live, on prod,
  cleans up its test post) plus `node --test supabase/functions/social-mcp/tools.test.ts`
  and the transport test (needs `.test-deps`, see `server.test.ts`). No LLM calls happen
  in the site at render time — Claude writes through the connector, the site displays.

## Event Control Center (`control.html`, 222-223) — added 2026-10-29

- **A standalone admin page, not a dashboard tab.** Same Supabase session (same origin),
  so a dashboard login carries over. Linked from the event hub header ("🎛 Control
  Center"); never from a public page. All maths lives in `assets/control-center.js`
  (`node scripts/test_control_center.mjs`); the page only loads, renders and writes.
- **It adds almost no storage of its own.** The door list IS `guest_event_attendance`
  (one row per person per event; 222 added `entry_type`, `sponsorship_id`, `tier_id`,
  `drink_tickets`, `checked_in_at/by`). Blockers ARE `tasks.status = 'blocked'`. Planned
  costs ARE `budget_lines` scope `event`. New tables: `event_control` (fundraising switch,
  beneficiary, target %, venue drink terms), `event_ticket_tiers`,
  `event_drink_allocations`, `event_exec_updates`, all `is_admin()` and anon-revoked.
- **The production portion of a tier is DERIVED** (`price - to_mission`), never stored.
- **Drink tickets count once.** A sponsor's tickets handed to a guest (`gea.drink_tickets`
  on a row with `sponsorship_id`) are PART of the package: the ledger counts
  `max(package, handed)`. Per-person tickets on rows with no sponsor are added; tier
  tickets are tier × sold. Bar-minimum progress needs `event_control.drink_ticket_value`
  and is not shown until it is set (never 0%).
- **Mission money:** tier `to_mission` × qty at FACE value (DI #2 rule, even when RA paid
  out net of fees); `ms_diy` rows are wholly mission (the Society is paid directly);
  donations count except `Founder out-of-pocket`. "% to the mission" = to mission ÷ total
  raised. "Expense ratio" / "cost to raise" never appear on any page.
- **Imports (Zeffy XLSX/CSV, RA ticket list, MS DIY) dedupe on the source key** (RA
  barcode, same `resident_advisor` key as the hub importer; Zeffy receipt # or
  date+time+buyer+amount; DIY line), and `ticketing (event, source, external_id)` is
  unique since 222. People match on email, then name. Zeffy sponsorship lines are sponsor
  payments, never tickets (§99). A ticket with no tier is HELD until it is mapped (the
  mapping is saved as a tier alias). Past events take attendance only (§100).
- **Win-back sends only to `subscribed` addresses**; it tags a `<slug>-winback` segment
  that the Campaigns tab sends. It never subscribes anyone.
- **Money writes stay master-only** (existing RLS); a sub_admin sees a "financials not
  released" notice, not $0. **`amount_tbd` / `drink_tickets_tbd` mean "no number yet"**:
  any surface that renders those columns must honour the flag (§101).
- **RSVPs are a LAYER, not tickets (`event_rsvps`, 224).** Partiful RSVPs never count as
  attendance, tickets or revenue for DI. `guest_id` is set only on an exact full-name
  match; a partial match goes in `suggested_guest_id` for a person to confirm (never
  both). (The 7/11 "Partiful Going = ticket" rule was for a free party, not DI.)
- **`sponsorships.payment_refs` records which source payments a sponsorship absorbed.**
  The importer skips those keys, so a reclassified row (Savery's Zeffy "donation") is
  not booked twice on the next import (§102). When you reclassify a row, add its key.
- **ONE roster: `eventRoster()` in `assets/control-center.js`** feeds the Control Center
  (Command, Guest list, RSVPs) AND the event hub's Customers tab. People are keyed by guest
  record, actors join via `guests.actor_id`, roles come from `entry_type`. Change the rules
  there only, never in either page (§104). Link a DJ's guest record to their actor or the
  lineup shows them twice.
- **Comps count ENTRIES, not rows** (`quantity`): a comp party of 2 uses 2 of a sponsor's
  comps, in `sponsorStats` and `eventRoster` alike (§105).
- **Drink tickets: the TOTAL paid is stored (`event_control.drink_tickets_cost`, 243); $ per
  ticket is derived (total ÷ locked) in `controlFor()`.** `drink_ticket_value` is only a
  rounded copy when a total is set. Never compute bar-minimum credit from the rounded copy
  (§113). Sponsor packages are edited on the Drinks tab's steppers.
- **`owner_advances` (225) is owner money that may be owed back. It is NOT income or
  sponsor cash.** Master-only, outside % to the mission, and it never converts itself:
  a closed status requires `resolved_at`, so a conversion is always a recorded decision (§103).
- **Founder money is SPONSORSHIP, never a donation** (Keith, 2026-11-18). On a benefit a
  donation reads as money for the beneficiary. Keith's (or Come With's) money covering production
  is a `sponsorships` row, tier `Founder sponsorship`, separate from the paid sponsors. An
  unrepaid advance resolves to `converted_to_sponsorship`; money committed but not yet sent is a
  `confirmed` sponsorship. Never book it as `third_party_donations` (DI #1-#3 were moved, 253-254). §125.
- **Reconcile owner money against the bank export before closing an event** (§126). Entries
  typed in from memory were wrong 3 of 3 times on DI #3. The audit is the tie-out: processor
  recorded = paid out + pending.
- **Impact reports: one page per event, pinned by id** (`v_public_impact_report?id=eq.<event>`),
  every figure read from `impact_report.config`, no placeholders on a public page. A page that
  reads "the newest published report" gets re-skinned when the next one publishes. §127.
- **Remove a card-imported cost by soft-delete with its `external_ref` KEPT.** The unique index
  covers deleted rows, so the next import can't re-create it. §128.

## Come With Radio (episodes live outside `events`)

- **`station_no` is the SHOW counter; `edition_seq` is the episode number.** Two
  different numbers — do not render either as "EP n" generically. `station_no`
  counts **every broadcast ever**, across series, and is displayed as **`SHOW n`**
  everywhere (dashboard, radio.html, dj.html, index.html, social-post titles,
  and the DB strings reworded in 137). `edition_seq` is a series' own numbering
  (Elements Ep1–4) and is what an audience knows — so the **rendered video keeps
  "EP n" and uses `edition_seq`** (`make_episode.py`). Elements Ep1 is SHOW 3.
  `station_no` is assigned at CREATION, not airtime, so it can drift out of
  broadcast order — `scripts/renumber_shows.py` fixes that (dry by default; never
  moves a published episode; also remaps `played_station_no` / `passed_station_no`
  / `carried_from`, which store the NUMBER rather than a key).
- **Radio episodes are numbered stations in `sc_playlists`** (`station_no`,
  lifecycle `building → testing → live → archived`), **NOT rows in `events`**.
  Do not create an event for an episode. The scheduled release date lives on
  `sc_playlists.drop_date` (radio's own tracker); the site teases the next drop
  via `get-station ?list=1 → next_drop`. Only one `building` row exists at a time
  (partial unique index) — auto-created with the next number when all are live.
- **Song memory `sc_song_log`** is the permanent played/passed/carried record —
  finalize logs played, sync/remove logs passed, finalize carries passed-not-
  played songs into the next station. Keep it in sync when touching station tracks.
- **Listener accounts** are `customer`-role auth users; `listener_*` tables are
  owner-RLS'd + anon-revoked. Never grant anon on them. `sc_playlists` /
  `sc_playlist_tracks` were also anon-revoked in **103** — they had carried
  table-level anon grants since 079 (RLS was blocking the rows, so an anon GET
  returned `200 []`, never data; now it's `401`). Public station reads are
  function-only through `get-station` (service role).
- **RA, DICE and Ticketmaster are all MARKETPLACES — three of one kind, not three
  kinds.** An artist selling direct (own site, AXS, Tixr, Shotgun, Eventbrite,
  See) is invisible to all of them, and a fourth marketplace buys catalogue, not
  coverage. The kind that would close it is **artist-first** — ask "where is this
  artist playing" rather than "what is on sale in this city". LEARNINGS §65.
  ⚠ §65's *measurement* ("all 9 came from RA, DICE contributed nobody") was an
  artifact of the pagination bug fixed on 2026-09-10; see §66. DICE now covers 8
  of the 10 watchlisted artists who have a known NYC show, and **Lane 8 is
  DICE-only**. The rule about KINDS still holds; the urgency was overstated.
- **Bandsintown is a DEAD END — do not put it back on the list.** Settled
  2026-09-10: their API is issued per-artist to that artist, so there is no key
  that lets us ask about a watchlist we do not own. `supabase/functions/
  pull-bandsintown` is deployed but **permanently inert** and `BANDSINTOWN_APP_ID`
  will never be set. Do not re-propose it, and do not read the deployed function
  as work-in-progress. Songkick was the other artist-first candidate named in
  §65 and has not been tested.
- **`unified_search` (DICE) is PAGED, and the cursor is not optional.** Every
  response carries `next_page_cursor`; send it back as **`cursor`**. Page 1 of a
  tag reaches only ~16 days out, which is how Lane 8's Cross Pollination went
  missing while carrying a tag we already query. Paged, the 15-tag sweep is
  343 → 829 events for six extra calls. **An unpaged read is a query with an
  undeclared cap** — same rule as PostgREST `max_rows`, and it truncates just as
  silently. LEARNINGS §66.
- **DICE is reached THROUGH THE DATABASE, not `fetch()` (214, 2026-09-30).** DICE's
  Cloudflare 403s every request from the edge runtime, even with dice.fm's exact
  headers; the same request from pg_net gets 200. `pull-dice` queues calls with
  `dice_fetch_enqueue()` (host fixed to api.dice.fm, service_role only) and polls
  `dice_fetch_collect()`. DICE also now REQUIRES `X-Api-Timestamp` (set in 214) — if it
  403s again, re-read dice.fm's current JS bundle for that header before assuming the
  endpoint is gone. **Never invoke `pull-dice` itself via `net.http_post`**: pg_net's
  worker waits on its in-flight batch, so the function's own DICE calls queue behind
  the call that is waiting for them and it times out. Call it over plain HTTP.
- **A blocked source must never reach a delete.** `pull-dice` returns 502 and deletes
  nothing when no search page or no detail call answers; before that, a 403 read as
  "zero shows" and a Refresh wiped every upcoming DICE event while reporting OK.
- **A puller SAVES, then prunes - never deletes, then saves.** The delete and the upsert
  are two PostgREST calls, not one transaction, so a save that fails after the delete
  leaves the window empty. `pull-dice` did exactly that on a 90-day pull (one ~900-row
  upsert, row triggers, statement timeout: DICE went to zero). v30 upserts in batches of
  150, returns with nothing deleted if any batch fails, then deletes only rows in the
  window with `fetched_at < runStart`. `pull-ra-market` (v35) and `pull-ticketmaster`
  (v27) do the same since 2026-10-12, for events AND artists. Any new puller must too.
  LEARNINGS §90.
- **A prune runs only on a pull that PROVES it saw the whole range** (RA v36, TM v28,
  DICE v31). Empty result -> 502, no writes. A failed page/borough/search tag, a page
  cap, a custom `cities` list or a non-home RA `area` -> save, skip the prune, say why
  in `prune_skipped`. DICE cut short by its cap/deadline prunes only before the first
  candidate it did not reach. Under half of what is stored -> no prune. And **artist
  rows are RETIRED (show fields nulled), never deleted** - the row carries the sc-match
  link, city and partner flag. Keep all of this in any new puller. LEARNINGS §92.
- **A puller never sends a column it has no value for.** An upsert overwrites every
  column in its payload, so `soundcloud: null` from `pull-dice` / `pull-ticketmaster`
  wiped every link `sc-match` had found, on every Refresh — DICE headliners (Vintage
  Culture, Purple Disco Machine) never stayed linked long enough to be scanned. Omit
  the key: a new row defaults to null and an existing row keeps what it has.
- **`ra_artists.follower_count` means RA follows ONLY on `source='ra'` rows.** Elements
  and hand-added rows store a SoundCloud count there; DICE/TM leave it null. So
  "followers" for sorting is the SCAN's `sc_artist_cache.followers`, and an "RA
  followers" label/sort only reads `follower_count` where `source='ra'`. Sorting on it
  raw put 50 Cent (2.2M on SoundCloud) under RA acts with a few thousand.
- **`sc-match` writes a SoundCloud link only when it can stand behind it (v22).** The
  handle or display name must equal the name as-is (never `full_name`, which is a real
  name, and never only after stripping "DJ"/"music"), the profile must have tracks, and
  be verified or have 500+ followers, with no exact-name rival of similar size.
  Anything else returns `needs_review` and is NOT written. Do not loosen this to raise
  the match rate: a wrong link puts a stranger's songs in the crate. LEARNINGS §93.
- **Buzz lives in `assets/buzz.js` — one copy, imported by `dashboard.html` AND
  `dj.html`.** `dj-station` sends the raw inputs (`buzz_in`) and the page scores them,
  so the guest crate ranks exactly like the dashboard. Change the formula there only;
  if you change how an INPUT is derived in `scArtistData()`, change `dj-station` too.
- **The dashboard reads the scan cache WITHOUT song lists (229/230).** `sc_artist_cache`
  whole was 32 MB of JSON on every open of Radio / Market / Scene Map. Those now read
  `v_sc_artist_summary`, whose `top_title/top_url/top_plays/med_plays/latest_song_at`
  are STORED on the table by the `sc_artist_cache_summarize` trigger whenever `songs` is
  written. Full `songs` load only when the Build view opens (`raEnsureSongs()`: the
  window's artists, once, topping up on a window change) — never per artist on click.
  The trigger mirrors the derivation in `scArtistData()` exactly (incl. the tie-at-0
  quirk); **change one, change the other**, and re-run the parity check (JS rules over
  every row vs the view: must be 0 mismatches). Never select `songs` in a list loader.
- **The Scene Map defaults to RADIO HISTORY, and OUR TRACKLISTS are its primary
  source (2026-11-05).** Every aired song (station `live`/`archived`) records the
  show it was picked for (`show_venue/show_date/show_url`); `v_radio_track_shows`
  (233-235) resolves that to a room (`resolve_venue_name`, never fuzzy) and a party
  (ticket link → lineup on that date → sole show in that room that day). Lineup-name
  matching across all listings is a SECONDARY layer ("songs at other shows", on by
  default) that only adds, never replaces: those nights are dimmed with a dashed
  edge, labelled "other show · from the listings", every song names the show it was
  really picked for, they start UNTICKED for export, one card per club per date
  (RA/DICE/TM list the same night), and a listing that is the same night as a
  tracklist night joins it as "also on the bill". Lineup entries with
  `via:'title'` (211's title fill) are ignored there - "Panama Independence Weekend"
  is not the act Panama. The Explore table under the map (clubs / artists / radio
  shows / songs, search, source) drives the map: whatever it is narrowed to is lit,
  the rest dimmed. An open club draws its web (animated lines, labels, fit to view).
  **Whatever is being looked at - an open club or any filter (radio show, artist,
  song, search) - renders ONE master tracklist under the map** (`sceneCtx()` →
  `renderSceneList()`): one row per song, show-date order, other-show songs dimmed
  with "picked for X", one export bar. Don't reintroduce per-night grouping. The artist split `RADIO_SPLIT_RE` exists
  in the view AND the dashboard - change both. Clubs are keyed by `venueIdent`
  (`v:<venue_id>`), never the label. Unlocated clubs and songs with no show are
  LISTED, not dropped: clubs outside the NYC view (Elements Festival = Pocono
  Raceway) or with no location sit in the map's "Off this map" tray.
  **A room inside a building is ONE club** (Keith, 236): Elsewhere Rooftop/Hall/Zone
  One → Elsewhere, Ruins → Knockdown Center, etc. `venue_name` keeps the room. A
  separate BUSINESS at the same address (BASEMENT in Knockdown's building) is not a
  room and stays its own club. Pins were checked against RA's venue address on
  2026-11-05; the old July geocodes were off by up to 13 km for several clubs.
- **Rekordbox / hand-added radio songs get a SoundCloud LINK, not a new id (236).**
  `sc_link_id/sc_link_url` on `sc_playlist_tracks`, filled by
  `scripts/link_radio_tracks_soundcloud.py` (artist's own uploads in the scan cache,
  then SoundCloud search via `sc-connect search_tracks`; equal core title AND equal
  version, uploader must be a credited artist). `sc_track_id` stays the identity.
  The view's `sc_export_id`/`sc_url` use it, and so do the one-shot "Copy to my
  SoundCloud" exports. **Not** ⇪ push / ↺ sync: sync-back keys on sc_track_id and
  would read a linked id as a new song. Re-run the script after a Rekordbox import.
  A song with no link shows a 🔍 SoundCloud search, never "not on SoundCloud".
- **Map tiles are Esri's dark canvas (keyless).** CARTO `dark_all` started answering
  every tile with an "API KEY REQUIRED" image at HTTP 200 - nothing errors, the map
  just loses its streets. Check a tile's pixels, not its status. A club's songs export through the
  same one-shot "Copy to my SoundCloud" flow as a station: `sc_dj_exports` carries
  `track_ids` + `title` instead of `playlist_id` (231; exactly one of the two).
- **A guest DJ exports to THEIR OWN SoundCloud (215).** `dj-station sc_export_start`
  stores a PKCE verifier in `sc_dj_exports`; `sc-oauth` recognises that state,
  exchanges the code and calls `sc-connect export_as` (service role only), which
  builds a NEW private playlist in the DJ's account through the same
  `scBuildPlaylist()` as Keith's export. **The DJ's token is never stored.** It never
  touches the station's own `sc_playlist_id` / `sc_playlist_url`.
- **Anyone on the team can do the same from the dashboard (216): "☁ Copy to my
  SoundCloud".** `sc-connect export_mine_start` writes an `sc_dj_exports` row with
  `origin='dashboard'` + `requested_by`, and `sc-oauth` returns them to
  `dashboard.html?sc=myexported`. Two people exporting one station get two playlists
  in two accounts. The stored singleton connection (⇪ push / ↺ sync) is separate and
  unchanged — do not route "my SoundCloud" through it.
- **The guest crate (`dj.html`) uses the dashboard's ROW layout** (`.hub-li`: name +
  chips, "Playing · date · genres · city" line, actions right, songs inline, zebra).
  That is the standard for external links; do not bring back the card layout.
- **Widening an input means re-checking every cap below it, in the same change.**
  Paging DICE took the 42-day pool 277 → 555 and pushed the Lane 8 show to
  position 319, past the old `maxDetail` default of 240 — fixing only the paging
  would have moved the blind spot, not removed it. `pull-dice` now defaults to 600
  (ceiling 900), bounds every call, stops at a 110s deadline, and reports
  `status: OK|PARTIAL` with `dropped_over_cap` / `timed_out` / `not_reached`.
- **An empty `lineup` is normal — 62% of future DICE events and 35% of RA ones.**
  Migration 211 fills a blank lineup from the event TITLE, but only ever
  **CONFIRMS a name we already track** (watchlist / partner / played on a station);
  it never DERIVES one. Most of these titles are party names, and matching the
  full artist pool links "Stone Street Oktoberfest" to an artist called Stone.
  Entries added this way carry `"via": "title"`. A lineup a feed actually sent is
  never touched. It is a TRIGGER on `ra_events`, beside `ra_events_resolve_venue`,
  because the problem spans all three sources — do not move it into a puller.
  LEARNINGS §67.
- **`ra_artists.next_event_date` is a stale cache. Do not read it.** 183 artists
  carry a wrong one while genuinely having an upcoming NYC show (169 in the past).
  `ra_events.lineup` is the index — join through it. Same trap as `next_venue`
  (§62): a singular field cannot answer a plural question. LEARNINGS §68.
- **A show the feeds miss goes in by hand: `source='manual'`.** It is a normal
  `ra_events` row (`ra_id = 'man:<slug>'`) so it flows through the window, venue
  filter, artist pool and buzz with no special cases, and every puller scopes its
  delete by `source`, so a refresh never wipes it. **Leave `attending` NULL** — we
  have no RSVP number and a 0 reads as "nobody is going". A brand-new artist also
  needs an `ra_artists` row or they never enter the pool; an artist already tracked
  picks the show up through the lineup index on their own.
- **Venue identity lives in the DATABASE now (208), in two mechanisms with
  different authority.** `public.normalize_venue_name()` folds accents, case,
  `&`/`and`, punctuation and whitespace — that is applied **automatically**,
  because two names equal after it are the same room by construction.
  Trigram similarity **only ever suggests**, in `v_venue_name_review`: no cutoff
  separates `randall s island`/`randalls island` (0.97, same) from `green room`/
  `green room 42` (0.87, different), so a person rules and `venue_aliases` stores
  the decision. **Never auto-apply a fuzzy match** — a wrong merge rewrites
  history, which is what this exists to prevent. LEARNINGS §63.
- **`ra_events.venue_name` keeps what the feed sent; `venue_id` is the room.**
  Never normalise in place — the raw string is the only evidence of what the
  source said, and the only way to re-derive a ruling that turns out wrong.
  `link_venue_alias()` writes the alias AND re-points the history in one
  transaction; do not split it into two client calls.
- **Do not invent new folds.** A leading "The" and the feeds' "TBA - " prefix are
  plausible and are deliberately NOT folded — neither is a real collision in the
  data, and a fold ahead of evidence merges rooms that differ, silently.
- **`venueKey()` in `dashboard.html` MIRRORS `normalize_venue_name()`** and is only
  for spellings the database has not resolved. The SQL is the source of truth;
  change one, change the other. Prefer `venueIdent(e)` (the resolved `venue_id`
  when present) for grouping. **`dj.html` carries a third copy** (its venue filter,
  2026-10-01) — change all three.
- **Why any of this exists (the evidence, kept because it is the argument):**
  venue names arrive as FREE TEXT from three feeds and prod held `'Refuge'`,
  `'REFUGE'` and `'REFUGE '` (trailing space) as three strings — 155 of them for
  149 real rooms, alongside Alphaville/ALPHAVILLE, Drom/DROM, H0l0/H0L0,
  public records/Public Records and `Dead Letter No. 9`/`No.9`. A `Set` of raw
  names dedupes nothing, so a dropdown listed the same room three times with the
  artists split between them — which is how a room with two dozen artists showed
  **one**. **Never group or filter on a raw venue string**; use the resolved
  `venue_id`, or `venueKey()` / `venueLabelPicker()` where one does not exist yet.
- **`next_venue` is ONE show. Never filter a venue on it.** `raWindowPool()` pins
  each artist to their soonest show in the window, so matching `next_venue` shows
  only artists whose *first* show is at that room — it hid 271 of 1,499
  artist-venue pairs. Filter on `venueKeys` (every room they play in the window).
  The tell is a singular field backing a plural question. LEARNINGS §62.
- **A filter that is on by default must say what it removed.** `Producers only`
  silently dropped a third of every room (Industry City 38 → 23). And when a room
  is isolated, show its lineup coverage — 35% of future RA events and 61% of DICE
  ones carry no lineup, so the filter gets blamed for a gap that is upstream.
- **Buzz is scored on what could be MEASURED, and the denominator moves.** Four
  inputs — top-track plays (.30), reach (.30), RSVP demand (.25), catalogue (.15) —
  each mapped 0–100 against a **fixed** anchor, never against the pool maximum: a
  pool-relative score changes when somebody else is scanned, so it cannot be
  compared week to week. An input that could not be measured is **dropped and the
  remaining weights renormalised**, never entered as 0, and the coverage % rides
  next to the number. Three absences look identical in JS and must not be conflated:
  **DICE and Ticketmaster publish no `attending` at all** (RA populates every one),
  a scan with `ok = false` **failed** (select `ok`, or a failure reads as "no
  music"), and **plays on an empty catalogue are undefined, not zero** — gating
  that wrong buries the selector DJs who upload nothing, which is who a radio show
  most wants (Ben UFO scores 56 vs 76). Catalogue size already records "uploads
  nothing"; do not charge an artist twice for it. LEARNINGS §61.
- **Rekordbox is the arrangement tool, not SoundCloud** (decided 2026-07-22).
  The set is bought and arranged in Rekordbox because SoundCloud isn't
  record-quality. The ① test push to SoundCloud + ↺ sync-back still exist for the
  first pass, but the **Rekordbox import owns final order**: dashboard
  "🎛 Import Rekordbox order" parses the playlist export (UTF-16 tab TSV, columns
  located BY HEADER NAME; also .m3u8/CSV/pasted lists), fuzzy-matches to the
  station, applies the order and pulls BPM/key. A station therefore holds songs
  that never came from SoundCloud — see `source` in migration 102 and the
  synthetic `man_…` `sc_track_id`.
- **Store metadata never overwrites Rekordbox.** `track-sources` only FILLS IN a
  missing bpm/song_key/camelot. Your own analysis of the file you own beats a
  store's tags. Matching must keep the **remix guard**: if either side names a
  remix/edit, the remixer has to match too, or the original mix matches
  "(X Remix)" and you buy the wrong track.
- **Beatport = PASTE-A-TOKEN, not a stored credential** (settled 2026-07-22 after
  testing against the live API). Hard facts, verified — don't re-litigate:
  - Access tokens live **600 seconds** (`exp - iat` on a real token). Ten minutes.
  - The **refresh token is unreachable from the browser**: not in localStorage
    (which holds only `token-refresh-result` → `{accessToken,…}`), and their site
    refreshes via a cookie JS can't read. Watching the Network tab for 30 min
    produced nothing; background tabs throttle the auto-refresh timer anyway.
  - `client_id` is in the **JWT payload** (`client_id` claim) — no hunting needed.
    `BEATPORT_CLIENT_ID` is set as a project secret.
  - So: a bookmarklet copies the current token from beatport.com, the "🛒 Where to
    buy" modal takes a paste, and `track-sources` caches it in
    `public.beatport_oauth` **only until its own JWT `exp`**. No standing
    credential at rest. Never `site_content` (anon-readable).
  - API shape confirmed: `tracks[]`, `key.camelot_number`/`camelot_letter`,
    `release.label.name`, `slug`+`id` → `beatport.com/track/<slug>/<id>`, and
    **`price.value` is in DOLLARS (1.49) not cents** — do not divide by 100.
  - Search "artist title" then **retry on title alone whenever nothing clears the
    match threshold** (not only on zero results): "Deeper Purpose Cigarettes"
    returns three confident-looking wrong hits, so a zero-results guard never
    fires and the real release is never searched for.
  **Where to buy -> "Add to my Beatport cart" fills the cart** (`track-sources` `cart_add`); it never checks out, and only sure matches start ticked. Matching = `bpmatch.ts`, tests `cart.test.ts`.
- **Bandcamp has no official API.** `track-sources` uses the endpoint their own
  search box calls: `POST bandcamp.com/api/bcsearch_public_api/1/autocomplete_elastic`
  with `{search_text, search_filter:"t", full_page:false, fan_id:null}`. The older
  `fuzzysearch/1/autocomplete_elastic` path is DEAD — and it answers **HTTP 200**
  with `{"error":true,"error_message":"bad function"}`, so checking `r.ok` alone
  silently reported every track as "not on Bandcamp". **Validate the payload, not
  the status**, and throw so the caller can say "couldn't reach Bandcamp" — never
  let an outage render as a definitive "not available".
- **Store matching is adversarial** — Bandcamp is full of DJ rips, bootlegs and
  flips of the track you actually want. Three guards, all regression-tested:
  (1) remix words are detected **anywhere**, not just in brackets ("Artist. Title.
  Pat Lok Flip." has none); (2) `(Radio Edit)`/`(Extended Mix)` are standard
  qualifiers, NOT remixes, and must still match their own release; (3) substring
  containment is **length-aware** — a flat score let "If U Need It" match
  "Sammy Virji: If U Need It (Callto Speed Garage Dub)". Returning "not found"
  beats sending Keith to buy the wrong file.
- **The public page never links the source playlist.** `get-station` deliberately
  does not select `sc_playlist_url`. Listeners get the FINAL MIX only
  (`mix_sc_track_url` / `mix_youtube_url`); to get the songs they come to the
  episode page and export the tracklist. Per-track links are fine. Don't
  "helpfully" re-add a playlist link.
- **Phase 1.1/2 pending:** YouTube auto-post at finalize; listener "export my
  saved playlist to my own SoundCloud" (OAuth per listener — designed, not built).

## Nightly radio refresh + the DJ Music tab (323-324) — added 2026-12-30

- **We never look inside a DJ's account (Keith, 2026-12-30): only when there is no other way to solve a problem.** `dj_sets` / `dj_set_tracks` / `dj_watch` have an OWNER policy
  and nothing else. Never add an admin policy, view, function or screen that reads them. The Settings page says this to the DJ: keep it true.
- **The tool is free to the collective's DJs.** Listings are presented as public data that can be incomplete, with "Report something missing" beside them (goes to Notes, page `DJ tool: Music`).
- **`dj_listing_adds` is the one door**: a DJ's own show or artist is theirs at once, everyone's after `decide_listing()` (master admins). Approved = `source='manual'`, `ra_id 'man:dj-…'`, which no pull deletes.
- **DJs read listings only through `dj_music_pool()` / `dj_music_songs()`**, never `ra_events` / `ra_artists` directly. Screen = `assets/dj-music.js`; its `fold()` is a third copy of `searchFold` (a test compares them).
- **The refresh is `radio_refresh_kick()` -> `radio-nightly`, one slice per 5-minute tick, 5-7 AM New York.** Rules in `radio-nightly/steps.ts`. A new source = a step there plus `SOURCES` in dj-music.js. Run it by hand:
  `select public.radio_refresh_kick(true)` (one slice each call). It reads its URL and key from the gear-watch vault secrets.
- After any change: `node --test scripts/test_dj_music.mjs supabase/functions/radio-nightly/steps.test.ts`, then `node scripts/e2e_dj_music.mjs`. Never run two live e2e suites at once.

## The radio production run (per episode) - 265-267, 2026-12-11

- **FOUR tasks per episode, anchored on the Thursday 3 PM drop:** Mon tracklist final -> Janelle (DJ),
  Tue record + highlights / episode copy on the site (DJ), Wed render, upload + schedule the release (Keith),
  Thu post + YouTube Premiere (Janelle + Keith). `RADIO_CADENCE` in `dashboard.html` is the list; titles are
  prefixed with the episode (`Ep11: ...`). Keith cut it from 12 on purpose - do not add steps back as tasks.
- **Every episode's posts are planned by ONE planner, behind a tick-box confirm (2026-12-21).** `raSocialPlan()` builds
  all 5 from `RADIO_SOCIAL_RUN`: the release [both] = the Thu 3 PM YouTube Premiere + the IG post, 3 Shorts
  [Keith], ONE shared Tuesday recap [both]. No pre-drop poll or teaser (Keith, 2026-12-21, 291: no capacity) -
  don't add steps back; ONE evergreen pinned YouTube poll serves every episode, and each episode VIDEO (release +
  Shorts) carries a "pin a comment linking the poll" step in its brief (`RADIO_PIN_STEP`, 294), never its own item;
  `raSocialExisting()` marks what is already on the calendar (same step for the episode, or same step on the same day
  under another number - a title belongs to its LONGEST step); `raSocialCreate()` re-checks at write time. "Plan a future
  episode" opens the checklist automatically; "Generate episode tasks" shows it under the tasks. Never add a third path.
- **Janelle is listed first wherever she is listed** (Keith: she delivers content first): badges ◎J ▶K, owner text,
  legend, filter chips, the editor's owner rows, her items first in a calendar day, connector `owners`.
- **A public posting is a Social Calendar CARD, not a task** (release, 3 Shorts, recap). The
  generator creates them from `RADIO_SOCIAL_RUN`, skipping any title that already exists, with the same titles
  265 seeded for Ep11-16. LEARNINGS §145.
- **A milestone (the calendar grid) is a PUBLIC POSTING ONLY.** Production steps never get `milestone = true`.
  The calendar's Social layer is on by default so the cards show beside it.
- **No task for anything the platform notifies about** (comment replies, being in the Premiere chat).
- **"Keith" on a task is the actor linked to the owner's login - today named "Berky".** Every task of his is
  assigned to it; the "Keith Berkman" actor has none. The generator resolves it via `profiles.is_owner`.

## The DJ workspace (`dj.html` — the link a guest DJ opens)

- **The link is LIVE-READ, never a snapshot.** `dj-station` rebuilds the crate from
  `ra_events`, `ra_artists` and `sc_artist_cache` on **every request**; `dj_token` is
  only a credential. So a pull, a scan, or a change to the genres / date / weeks
  shows up on the DJ's next load with no new link. **Never regenerate a link to
  "refresh" it** — that only kills the one the DJ already has. The page itself
  fetches once on load, so it carries ↻ Refresh plus a quiet re-fetch when a
  backgrounded tab comes back after 10 minutes.
- **The crate window defaults to the episode's DROP DATE, not today.** Resolution
  order: explicit `dj_search_params.start` → `drop_date` → today; a start already in
  the past is ignored. The mix's promise is that every artist in it is playing NYC
  *soon*, counted from the day it airs. LEARNINGS §78.
- **That window is implemented TWICE** — `dj-station`'s resolver and `raDjWindow()`
  in `dashboard.html`, which draws the live echo in ✎ Episode details. **Change one,
  change the other**, same standing tax as `v_plan_monthly` / `planModelMonth`.
- **A crate is only as good as what has been SCANNED, and scanning runs off a
  DIFFERENT window** — the Build tab's date range, not the DJ's. Moving an episode's
  window to its drop date took SHOW 10 to 327 artists of whom **57** had any music
  read. Use **🎯 Point the artist window here** → **↻ Refresh music & data** before
  sending a link, every time.
- **Reach is reported, not assumed.** `scope.pool_last` (per feed) and `pool_short`
  say how far the listings actually go, and the page renders it. A window at the
  drop date routinely runs past DICE's horizon; without the note a thin crate reads
  as "that's all there is". Same rule as §18 / §66.
- **A hand-added track may carry the DJ's show tip-off, but it goes in `comment`,
  prefixed `DJ says they're playing:` — never in `show_date` / `show_venue`.** Those
  render on the public episode page as a checked fact. A show the feeds missed
  belongs in `ra_events` with `source='manual'`. LEARNINGS §80.
- **Hand-added tracks get the synthetic `man_…` `sc_track_id`** (migration 102), so
  dedupe, `sc_song_log` and the carry-over at finalize keep working. `source='dj'`
  marks the DJ's own picks — the only rows they are allowed to remove.
- **View state survives a refetch only if it is keyed by IDENTITY.** Which cards are
  expanded is keyed by artist name; it was an index into `DATA.artists`, which a
  refresh reorders. A position is not an identity. LEARNINGS §79.

## Public artist profiles (`artist.html`) — added 2026-08-27

- **"Is this event public?" is TWO flags, and one of them is date-scoped.**
  `is_public` means *on the upcoming-events feed* — both consumers
  (`v_public_events` 030, `v_public_events_hero` 064) also filter
  `event_date >= current_date`, so setting it on a past event does nothing else
  anywhere. The past-facing flag is **`is_featured`**, which drives Recent Rooms
  via `v_public_recap`. Any "does the public see this event" gate needs
  **`is_public OR is_featured`** — `v_artist_gigs` (205) is the worked example.
  Gating on `is_public` alone took gigs from 60 to 24 and removed Dance Infusion
  #1 and #2 from every DI artist's page; only a pre-apply row count caught it.
  **Never gate a gig on `status = 'completed'`** — that was the original leak
  (065), publishing the lineup of every private booking. LEARNINGS §54.
- **An episode links on the name PRINTED, `sc_playlists.mix_by`, never on
  `assigned_actor_id`.** The FK is only whoever was given access to *build* the
  episode (130); linking on it renders "Mixed by \<guest\>" pointing at somebody
  else's profile. It is the fallback only when nothing is credited — at which
  point there is no name on screen anyway. Two public actors sharing a display
  name resolve to **neither**: no link beats the wrong link. One helper,
  `creditedArtist()` in `get-station`, decides both directions, so the episodes
  linking to an artist are exactly the episodes that artist's page lists back.
  LEARNINGS §55.
- **A profile page is only ever `public_profile = true`.** Everything public —
  the collective grid, the gigs list, the radio list, `?artist=` on `get-station`
  — gates on it, and a non-public actor must get the same empty answer as an
  unknown id so the endpoint never confirms a private profile exists.
- **The page is live-read, so a self-edit needs no deploy.** `artist-self`
  (token = `actors.edit_token`, no login) writes exactly the fields `artist.html`
  renders — bio / instagram / soundcloud / tiktok / website + photo. It cannot
  write `display_name` or `public_profile`; publishing stays Keith's toggle.

## Link-in-bio pages (`links.html`, `/links/<slug>`) — added 2026-08-31

- **Socials are the point of a links page — `emphasis = 'primary'` makes one big.**
  A primary social renders as a branded tile under the bio (platform colour, name,
  and its action verb: YouTube → Subscribe, SoundCloud/Instagram → Follow);
  everything else stays a small pill and drops to the footer with the contact
  links. Which platform matters is **per link, not hardcoded** — Come With grows on
  YouTube and SoundCloud, but `/links/keith` may want Bandcamp. A link's own
  `subtitle` overrides the verb.
- **Adding a column to `link_items` is FOUR changes, not one.** The table, then
  `v_public_link_items` (an explicit column list — the page reads nothing else, so
  a column missing there is set-but-invisible), then `saveLinks()`'s upsert field
  list (**omitting it does not preserve it — the upsert resets it to the default on
  the next Save**), then the editor control if its widget type differs from the
  stored type. LEARNINGS §64.
- **The renderer is `links.html` and there is exactly one of it.** The dashboard
  editor's live preview is that same file in an iframe (`?preview=1`), fed unsaved
  form state over same-origin `postMessage`. **Never add a second renderer to
  `dashboard.html` "just for the preview"** — the planner already carries one
  deliberate duplicate (`v_plan_monthly` vs `planModelMonth`) and pays a standing
  change-both-or-drift tax for it; here there is no reason to. LEARNINGS §59.
- **The preview must show LESS than the editor holds, never more.** Inactive rows
  and rows outside their `starts_at`/`ends_at` window are dropped before posting,
  because that is what `v_public_link_items` does. A preview that flatters the page
  is worse than no preview.
- **`is_published` is a deliberate toggle and defaults false.** Publishing is never
  a side effect of editing, and an unknown slug and an unpublished slug return the
  same empty answer — the endpoint must not confirm a draft exists.
- **The schedule window is enforced in the VIEW, not the browser.** A link that
  should be gone must not ship to the page and get hidden by CSS.
- **Every rendered link carries `data-track="link:<uuid>"`.** The beacon then
  records the link's IDENTITY, not its URL, which is what `v_link_click_stats`
  matches on. Match on `link_url` instead and an edited URL silently inherits the
  old one's history, while a relative internal path never matches at all.
- **`link_pages.theme` is jsonb on purpose** — a new theme knob is a UI change, not
  a migration, which is the whole point of "customisable without Claude". Every
  key falls back to the Come With palette when absent, so a half-set theme still
  renders. A preset **fills the boxes and nothing else**: it must not wipe a
  background photo or a radius the user chose.
- **`_redirects` exists solely for these pages.** `/links` and `/links/*` rewrite
  (200) to `links.html`. Adding rules there affects the whole site — check it
  before assuming it is a links-only file.
- **Social link previews are still generic** (client-side render; crawlers do not
  run JS). `og_image_url` / `seo_description` exist on the row with nowhere to go
  until something server-renders the `<head>`. Do not add a per-page OG field to
  the editor before that exists — it would be a control that changes nothing.

## Weekly radio release (see `COMEWITHRADIO/NOTES_WEEKLY_RELEASE.md`)

- **The radio folder is `COMEWITHRADIO/`** (renamed from `Radio/` on 2026-10-19, on
  purpose). Older docs and comments saying `Radio/...` mean this folder. Tools resolve it
  through `_paths.radio_dir()`, which also accepts `Radio/` because the guest-DJ tool
  packet still unpacks that way. Its `.gitignore` media guards are under the new name;
  never `git add` an Episode folder wholesale.
- **Dry-run the scheduled publish before every drop**:
  `radio-publish-due?dry=1&station=N` (secret: read it from the `radio-publish-due` cron
  command, never print it). It touches nothing and reads what the stored link actually
  IS. SHOW 11 looked ready while its SoundCloud field held the YouTube URL and no
  go-live was set. LEARNINGS §97.
- **A track card names EVERY upcoming show** (`all_shows.py` → `cues_with_shows.py`),
  and a "Dance Infusion" show makes it an orange spotlight card. The card rule lives once,
  in `preview_cards.card_for()`. LEARNINGS §96.
- **Radio Shorts are YOUTUBE ONLY (Keith, 2026-12-25).** Instagram gets the recap carousel, and Keith does Stories himself. Shorts =
  `short_cards.py` + `make_card_short.py`; carousel = `recap_slides.py`. Preview cards and slides to Keith before rendering or attaching.
- **An episode's covers live in `radio_episode_art` (305); the one on the site is `sc_playlists.cover_url` and nothing else.** Never
  add an "active" flag. Uploading never changes the site unless the episode has no cover. Nothing automatic (SoundCloud import
  included) may replace a cover that is already set. Code: `assets/radio-art.js`. §169.
- **The video's subscribe callouts are FITTED TO YOUTUBE, not drawn where they look nice (Ep11, 2026-12-24).**
  `render_episode.py`: `comewith.org` bottom-LEFT; bottom-right is kept clear for the channel's clickable
  subscribe watermark, with a narrow lime frame + "▸ SUBSCRIBE" hugging it for the first 60 s, 20 s at 15/30/45 min
  and every reveal step of the intro and closing. The closing is 30 s: 10 s thank-you, then 20 s end screen whose
  WATCH NEXT frame (bottom-left) and SUBSCRIBE circle (far right) sit where Studio puts "1 video, 1 subscribe".
  Positions were measured from Keith's Studio screenshots (`Episode 11/Youtube_Conversion/`); the first guess missed
  both. Move them only against a new screenshot. All calls to action are lime; no arrows across the screen. §168.

- **A private SoundCloud track will NOT embed.** `oembed` 404s on it, so the site's
  player renders nothing — and a `200` on the track PAGE proves nothing. EP 1 shipped
  with a dead embed this way. The link being saved early is fine; the track must be
  **public at publish time**.
- **The scheduled release goes through the `radio-publish-due` EDGE FUNCTION**, not
  the SQL function directly — SQL can't make HTTP calls, so it could never check the
  embed. It oembeds, flips `sharing=public` if needed, then publishes. A SoundCloud
  failure NEVER blocks the drop; it's written to `station_notes`. `cron
  radio-publish-backstop` still calls the SQL path so a broken function can't hold a
  release.
- **`/resolve?url=` does not return a PRIVATE track** from its plain permalink. Only
  `/me/tracks` lists an account's own private uploads. Env: `SC_CLIENT_ID` /
  `SC_CLIENT_SECRET`.
- **Never ask for a SoundCloud link** — retrieve it (`sc-connect` action `find_mix`,
  or ☁ Find my upload). A private upload has no shareable URL to give.
- **The Rekordbox export is the tracklist, not the dashboard.** The dashboard holds
  what was planned; the export holds what was played (EP 2: 19 planned vs 23 played,
  different order). Build cues from the export, then sync the dashboard. Export is
  UTF-16, tab separated, columns located BY HEADER NAME, and the Artist column is
  sometimes empty with the artist folded into the title.
- **Rekordbox owns bpm/key.** Store metadata only fills what's missing.
- **A missing cues column fails silently.** `render_card` needs `genres`,
  `release_date`, `show_date`, `show_venue` or that part of the card just isn't drawn.
- **Verify a render by pulling a real frame** (`ffmpeg -sseof -1.2 … -frames:v 1`),
  never by reading the code — a hardcoded stage cap silently dropped a new closing
  line from a finished 65-minute video.
- **Beatport access tokens live 600s FROM MINT**, not from copy; take one off a live
  request header, not `localStorage`. The **cart API works** — see the APIs map for
  the item shape.
- Episode material lives in **`COMEWITHRADIO/Episode N/`**, MP4 included (git-ignored). Show name in the video
  header is **Come With NYC Radio**.

## Public site shell (321) — added 2026-12-30

- **One menu: `assets/site-nav.js`** on home, Watch, Radio, event, artist and Dance Infusion. Change a link there only; never write a `<nav>` into a page.
- **Link previews: `netlify/edge-functions/share-preview.js`** fills the title, text and picture for robots only (event, artist, radio `?s=`), from public views. People's requests skip it.
  Default picture `assets/share.jpg`.
- **Logo = `assets/come-with-logo.svg`** (Site Editor's `brand.logo` wins). Homepage photo = `assets/home-hero*.webp`, by Dozen Fingers Photography: keep the credit.
- **Follow links (Instagram, YouTube, SoundCloud) live in `assets/site-nav.js` too**: menu icons, every footer, any `[data-follow]` slot. Dance Infusion pages use @danceinfusionnyc.
- **Recent rooms and Watch = nights with a set, video or photos (Keith, 2026-12-30)**; Dance Infusion always counts, `type = 'showcase'` shows on Watch only. The homepage radio card shows no SHOW number.
- **The homepage shows 3 past events**, and the Upcoming box is a signup form while nothing is public.

## Dance Infusion page (`danceinfusion.html`, 320-321) — added 2026-12-30

- **The address is comewith.org/danceinfusion, no hyphen (Keith, 2026-12-30).** `/dance-infusion*` forwards to it. $10,000 is a "Milestone", never a goal.
- **Live-read, nothing typed in:** numbers and buttons are `site_content` `di.*` (shared with the homepage), its own copy is `dip.*`, the nights are `v_public_recap`, the next date appears when an event is public.
- **A new impact report = one line in `_redirects`** (`/danceinfusion/<n>`). The homepage and the page link to the published ones by number.
- **`v_public_impact_report` is a WHITELIST of keys.** A field a report page needs is added there, or it is not public. Never return the whole jsonb. §183.
- **Never publish or email "$X to the MS Society" before that payment is made.** Publishing and sending are Keith's.
- **Style a link with a class, never quotes inside an inline style**: Netlify rewrites `<a>` tags on deploy and breaks them.

## Media / recap links (must be publicly embeddable)

- **Validate every recap/media URL through `resolve-media` before storing.**
  SoundCloud share short-links (`on.soundcloud.com/…`) are redirects the embed
  player can't follow, and private/secret/wrong tracks oembed-404 — both fail
  **silently** on the site. The event editor already does this on save (resolves
  short links, strips `utm_*`/`si`, verifies oembed). Store only canonical,
  public URLs. `mediaKind()` matching "soundcloud.com" is NOT proof it embeds.
- **CSS: never use the `background:` shorthand on a variant/state class** (e.g.
  `.benefit`, `.audio`) layered over a base that set `background-size/position/
  repeat` — the shorthand resets them and breaks hero photos. Use `background-image:`.

## Editing `dashboard.html` (1.3 MB, one inline `<script type="module">`)

- **Never read the whole file into context.** It is ~1.3 MB and effectively all one
  inline module. Reading it once costs more than an entire ordinary session, and it
  gets read on nearly every dashboard PR. Locate the region with `grep -n`, pull only
  that window with `sed -n 'A,Bp'`, then `Edit` on an exact unique string. To review a
  change, `git diff` it — never `cat` the file.
- **Syntax-check by extraction, not by re-reading — and there is now a command for it:
  `python scripts/check_inline_js.py dashboard.html`.** It extracts the inline module,
  parses it, and runs the **same extraction against the pre-edit version**
  (`git show HEAD:<file>`) as a control, so an artifact of the extraction cannot read
  as an error the edit introduced. It uses `esprima` (pure Python) because not every
  machine here has a JS runtime — the laptop has neither node nor deno — and
  downgrades ES2018+ syntax before parsing. `dashboard.html` ends on a top-level
  `await`, so BOTH sides stopping on that same final line is the pass; the exit code
  already knows that. `node --check` on an extracted `.mjs` is the same idea where a
  runtime exists.
- **⚠ Where node exists, `node --check` on the extracted module is THE gate — not the
  esprima check.** esprima stops at an early construct on BOTH sides and checks nothing
  after it, so it reported OK on 2026-11-16 while a stray apostrophe 25,000 lines in took
  the live dashboard down for ~15 minutes. Extract the largest `<script type="module">`
  to a `.mjs`, `node --check` it, and do the same to `git show HEAD:dashboard.html` as the
  control. After a dashboard deploy, load the live page in headless Edge with
  `--enable-logging=stderr` and grep for `Uncaught`: zero, plus the sign-in screen, is the
  pass. User-facing apostrophes are written `’`, which needs no escape. LEARNINGS §120.
- **Stage by path. Never `git commit -a` in this repo.** The working tree routinely carries
  other machines' uncommitted changes (deleted receipts, a deleted DI page, radio renders);
  `-a` committed 17 of them into a two-line migration edit, one push from deleting them on
  the live site. Read `git show --stat` before anything reaches `master`. LEARNINGS §119.
- **`control.html` has a local render check (§106):** `SBP_REF=yaytdosxfhcqatmhctzk python
  scripts/control_harness/render.py [slug] [sections]` screenshots it from a prod snapshot via
  a stub client + headless Edge. Headless Edge will not go narrower than ~477px; the phone shot
  uses a 390px iframe. `_build/` holds guest PII and is gitignored. `dashboard.html` still has
  no local check; the Browser pane can't open `file://` URLs.

- **Patch scripts must write atomically.** `open(path, "w")` truncates *before* it
  writes; on 2026-08-19 an encoding error mid-write left `dashboard.html` at zero
  bytes. Write to `path + ".tmp"` then `os.replace()`. Commit before any scripted
  sweep, because that is what recovery depends on.
- **Non-BMP characters in patch scripts:** write the literal character, never a
  surrogate-pair escape — Python turns those into lone surrogates and the write fails
  *after* it has already truncated. Use `chr(0x1F4F7)` if the literal is awkward.
- **NEVER pipe a patch script through a shell heredoc if it contains backslash
  escapes.** Even a quoted `<<'PY'` heredoc processes them here, so a `\n` written for
  a JS string arrives as a REAL newline and silently breaks the string literal it was
  meant to sit inside — which is what happened to a `confirm()` in `dashboard.html` on
  2026-09-12, and the syntax check did not catch it because the parse stopped earlier
  on an unrelated artifact. A `\b` in a regex arrived as a backspace the same day.
  Use the editor tools (Write/Edit) for anything containing escapes, and run
  `scripts/check_inline_js.py` afterwards.

## Bulk-edit surfaces (any tab with checkboxes)

- **A selection may only ever contain rows the current filter shows.** Prune on every
  render via `pruneSelection(sel, visibleRows)` and tell the user how many were
  dropped. Before this existed, narrowing a filter and applying a bulk change wrote to
  rows that were off screen — see LEARNINGS §28.
- Naming the count on the button is not enough; the count can be right while the
  membership is wrong.

## Money that leaves the business

- **Reportability (1099) is a stored decision on `actors.tax_1099_status`, never
  inferred from an expense category.** The $600 threshold is per payee per calendar
  year across every category. Payees with no actor row read `'no vendor'`, not
  `'undecided'` — they need linking before they can be ruled on. LEARNINGS §30.
- **A business invoicing us is not a 1099 contractor** (Keith, 2026-11-16). When a W-9
  shows a corporation (C or S, including an LLC taxed as one) sending its own invoice,
  the default is `exempt`. It is still recorded per payee with the reason in
  `tax_1099_note`, and the W-9 is filed on the event (Files -> W-9 / Tax, vendor set).
  Emmy Adelle Music LLC is the worked example. LEARNINGS §123.
- **A founder who works an event is paid as a CONTRACTOR for that event (Keith, 2026-12-21).** They bill Come With
  from the booking tool (an invoice to Come With -> one Contractors bill on the event, 276), so founder labour is a
  cost on the event and never inflates Come With's profit. Berky's actor is `tax_1099_status = 'due'` on that basis.
  Do not book founder event work as an owner draw, and do not leave it unbilled.
- **Never seed a payment rail as an actor.** `Venmo`, `Sq *`, `Ubr `, `In *` and the
  like are statement descriptors describing how money moved, not who received it. One
  actor per rail silently merges unrelated payees. LEARNINGS §31.

## Pipeline / speculative work

- **Blue Sky = `events.stage = 'idea'`** with `expected_revenue` + `confidence`; there
  is no separate prospects table. `v_pipeline` returns the weighted number, and
  `needs_revenue_estimate` lists upcoming events with no money attached. Promote by
  moving the stage and booking real income; drop via `status = 'cancelled'`. Never let
  a speculative number reach the P&L. LEARNINGS §33.

## Photos

- **A photo needs an event *or* a subject, enforced by CHECK** — press shoots have no
  event, and inventing one puts a photo session in the events list and the P&L.
- **`is_public` defaults to FALSE.** The bucket itself is public, so never put
  documents there; publishing an image is a deliberate toggle. LEARNINGS §32.

## Secrets and third-party credentials

- **A Supabase secret is WRITE-ONLY. The Management API returns a SHA-256 DIGEST
  in the `value` field, not the value.** Every secret reads back as 64 hex
  characters whatever it holds. So: you cannot rename a secret, cannot copy one to
  another name, and **cannot judge a credential from what you read back** — length,
  charset and prefix are all properties of the digest. On 2026-08-25 that misread
  produced a confident accusation that Keith's eBay keys were "not an eBay keyset"
  (they were fine), then a test that authenticated with the *digests* and reported
  eBay's `invalid_client` as proof. **The only legitimate test of a credential is
  to send it to the system that owns it.** If an inspection contradicts what Keith
  says he entered, distrust the inspection. LEARNINGS §52.
- **`401 invalid_client` from eBay usually means the KEYSET IS DISABLED, not that
  the key is wrong.** eBay disables a production keyset until the account has a
  working Marketplace Account Deletion endpoint. `supabase/functions/ebay-account-deletion`
  is that endpoint, deployed **`--no-verify-jwt`** (eBay calls it unauthenticated; a
  gateway 401 reads to them as a dead host). It answers the challenge with
  `sha256(challengeCode + verificationToken + endpoint)`, and the endpoint in that
  hash comes from the `EBAY_DELETION_ENDPOINT` **secret, not `req.url`** — behind a
  proxy they differ and the mismatch yields a valid-looking hash eBay silently
  rejects. The shared token lives in `EBAY_VERIFICATION_TOKEN` and in the gitignored
  `ebay_verification_token.txt`; rotate BOTH sides together or verification breaks.
- **Supabase edge-function logs are empty on this plan.** `function_edge_logs`
  returns zero rows for every function, including ones invoked minutes earlier.
  Never read an empty result there as "it was never called" — run the control
  query first. §52.

## A source that costs money does not share a button with sources that don't

- **Split manual actions by COST and LATENCY, not by category.** Gear Watch had one
  "Run scan now" covering four sources. Three are API calls totalling ~6s; Facebook
  is an Apify scrape that BLOCKS until it finishes, once per target. Four of those
  never fit the edge runtime's **150s wall clock**, so the button returned 546 — and
  because the run row is written last, every press since it shipped left **no trace
  at all**. `manual` is now the free three; `facebook` is its own button behind a
  confirm naming the price. LEARNINGS §53.
- **Bound any blocking third-party call** (`AbortSignal.timeout`), leave room after
  it to finish the work, and **refuse to start one you cannot finish** — that wastes
  the credit and the wall clock together.
- **If only part of the list fits, ROTATE and say what you missed.** Starting at
  item #1 every press means the tail is never processed however often it is pressed
  — a permanent blind spot reporting itself as a clean run. Name the items skipped,
  not a count, and make `PARTIAL` its own state that the UI shows as a problem.

## Scheduled work (pg_cron → edge functions)

- **pg_cron cannot mint an admin JWT.** A scheduled job that needs an edge function calls
  a `security definer` helper that reads the function URL + **service-role key from
  `vault.decrypted_secrets` at call time** and posts via `net.http_post`. The key never
  goes in a migration. Settled 2026-08-18 (`146_gear_watch.sql`, `gear_watch_kick()`),
  closing the question `014_cron.sql` deferred in Phase 10. LEARNINGS §25.
- The edge function must accept a **service-role bearer OR an admin JWT** — the pattern
  `pull-ra-market`, `send-notice` and `send-push` already use.
- **A missing secret must be a documented no-op**, not a silent error: write the reason to
  the feature's own `last_status` and return.
- `search_path` on the helper must include `net`, or `http_post` is not found.
- **A source that is blocked or down must be reported as such — never as "nothing found".**
  Validate the payload, not the HTTP status; report per source; and mark a known-dead
  source DISABLED rather than letting it cry FAILED forever. LEARNINGS §24.
- **Never default a field that feeds a score, filter or sum.** A placeholder that flows
  into a computation stops being a placeholder and becomes invented evidence — prefer
  null and lose the signal. LEARNINGS §26.

## Scope

- This codebase is **Come With only**. Do **not** add anything Come With Fitness
  (CWF) anywhere — not in the dashboard, schema, or pages.
