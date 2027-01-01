# LEARNINGS.md — Come With

**Owner:** Keith Berkman (Berky)
**Created:** 2026-05-29
**Status:** Living document — append as understanding deepens.
**Read this before changing anything fundamental.**

---

## A note on what this document is

This records the **WHY** behind Come With's design decisions, so they outlive the chat.
How-to-work conventions live in `CLAUDE.md`; the migration history lives in
`supabase/migrations/`; current state lives in `CARRYOVER.md`. This file is the rationale.

**Append, supersede, preserve history — never delete.** If a decision changes, add a new
superseding section rather than editing the old one in place.

---

## Section 1 — Canonical event revenue / P&L model (migration 022)

One revenue basis for every event; the two workstreams differ only in framing.
- `gross_revenue = ticket_revenue + other_income (bar/vendor/merch) + donations + sponsor_cash`
- **Every event:** `net_pl = gross_revenue − total_expenses`
- **Dance Infusion also:** `total_raised = gross_revenue + sponsor_in_kind`; `cost_to_raise = total_expenses ÷ total_raised`

**Why:** Parties net P&L previously summed only the `income` table, **excluding ticket
revenue** (a 50×$20 event showed $45 net). DI counted tickets+donations+sponsors but not
other income. Now both read the same base; bar/vendor/merch counts toward DI "raised" (every
$). In-kind counts toward `total_raised` but **not** `net_pl` (it isn't cash). Implemented by
splitting `sponsor_cash` vs `sponsor_in_kind` in `v_event_summary` and computing
gross/net/raised in the `v_kpi_event_financials` rollup.

## Section 2 — "Other income" never holds ticket sales (double-count guard)

The Log Event "Other income" field is **bar / vendor / merch only**; ticket money lives
**only** in the ticketing tier section. Since `net_pl` now includes both `ticket_revenue` and
`other_income`, entering tickets as income would double-count. The field is labeled to say so.

## Section 3 — Every computed metric carries a formula hover-tooltip (standing requirement)

All computed KPIs/metrics (net P&L, sell-through, cost-to-raise, total raised, gross revenue,
card progress/trend) show a plain-language formula on hover (ⓘ), via a reusable `infoTip()` +
`FORMULAS` pattern. **Future metrics must ship with one by default.**

## Section 4 — RLS + grants rules

Roles are `master_admin` / `sub_admin` / `customer`, checked via `public.is_admin()` — there
is **no `admin` role**. New migrations must **never** blanket-`grant ... to anon` (013's
`ALTER DEFAULT PRIVILEGES` already covers new tables); a broad grant silently re-exposed the
financial views — the **016/017 regression, fixed by 019**. The five financial views stay
anon-revoked; verify **401** at every close-out. (Also enforced in `CLAUDE.md`.)

## Section 5 — CWF scope (HARD RULE)

Nothing Come With Fitness in the Come With dashboard / schema / pages until the CWF BRD is
done and there is an explicit go decision. Come With is maintenance-only until then.

## Section 6 — Soft-delete over hard-delete (events & income)

Deleting an event or income row stamps `deleted_at = now()` (reversible; preserves financial
history); all views filter `deleted_at is null`. Child tables without a `deleted_at` column
(ticketing / donations / sponsorships) hard-delete in the Money panel.

## Section 7 — Income-cleanup events use placeholder series

The 5 events created during the 2026-05-29 income reconciliation use the two existing `series`
values as **placeholders** (e.g. showcases / Production tagged "Come With Parties" so they
don't pollute the DI fundraising trend). They will be reassigned once the event model is
redesigned — see `CARRYOVER.md` "Parked / next" and `ROADMAP.md`.

## Section 8 — Public metric is "% to the mission"; expense ratio is internal-only (2026-06-02)

Same data, opposite framing. **Public** (impact report + audit) always says **"% to the mission"**
= donated ÷ total raised (positive, donor-native). DI #2 = **31%** ($3,000 of $9,557). The words
"expense ratio" / "cost-to-raise" and the dashboard's inverse (~70% / $0.70-per-$1) are **internal /
dashboard only — never on a public page.**

- The **60%-to-mission target is a FORWARD commitment from DI #3 on**, not a bar DI #2 was measured
  against. Render the figure and the target together or not at all. Exact public line:
  *"Of every dollar raised at Dance Infusion #2, $0.31 reached the mission. Our commitment from
  Dance Infusion #3 forward: 60%."*
- **DI #1 → DI #2 is an ABSOLUTE-GROWTH story, never an efficiency story:** donated **2.6×**
  ($1,140→$3,000), raised **3.3×** ($2,940→$9,557). % to mission actually *fell* 39%→31% because
  DI #2 scaled up (prime-time, full production) — that's truthful and stays on the audit as
  baseline+forward-target; **never imply % to mission rose.**
- **Why:** avoids the raw $9K-vs-$3K optics (Liz feedback) while staying honest. **Open thread:**
  update the dashboard's internal `di.cost_to_raise` target to 40% expense / 60% to mission so the
  dashboard and the public audit reconcile to one goal.

## Section 9 — DI #2 "total raised = $9,557" reconciliation (2026-06-02)

The public audit's total raised is **$9,557 = expenses $6,557 + donated $3,000** (whole-dollar).
It reconciles as: **$9,264.89 gross from others + $130 Crossroads partner donation (routed directly
to MS, never through event accounts) + ~$162 founder contribution that covered remaining event
costs** — all counted as "raised" because money is fungible. The audit carries one understated,
public-facing line: *"Total raised includes a founder contribution that covered remaining event
costs."* Note the locked **$9,557 framing figure differs from the actual gross cash inflow
($9,264.89)** — the difference is the externally-routed $130 + the founder top-up; the audit uses
$9,557 deliberately (it's the costs+donated framing, not the bank inflow).

## Section 10 — Staging is a reusable client-side admin gate (2026-06-02)

`/staging/` gates review-before-publish pages by **reusing the dashboard's Supabase session auth** —
same project + publishable key, `getSession()` → `profiles.role` ∈ {master_admin, sub_admin}
(= `public.is_admin()`). **No second password system.** One front door: sign in at
`/dashboard.html`, the session persists, every `/staging/` page sees it.

- **Reusable pattern:** a single shared `staging/guard.js` + a **2-line include** in any page's
  `<head>` (`visibility:hidden` flash-guard + the module). Adding a report needs no auth rewiring;
  list it in the `REPORTS` manifest in `staging/index.html`. To publish a page publicly, delete the
  2 lines.
- **No session → redirect to `/dashboard.html`**; signed-in non-admin → "admins only" notice;
  admin → reveal. Fail-closed (stays hidden if the guard can't load).
- **Honest caveat (load-bearing):** this is **client-side gating on a static host — NOT real
  security.** Good for keeping low-sensitivity review pages out of public view. **Genuinely
  sensitive data (financials, rosters, venues) stays in Supabase behind RLS — never as static files
  in staging.** Staging is a review surface, not a data store.

## Section 11 — Guests are a lighter layer than actors (2026-06-02)

Ticket buyers / RSVPs stay in the lighter `guests` table — **not** promoted to `actors` by default
(privacy + volume: thousands of attendees we won't otherwise track). **Promote a guest to an `actor`
only on recurrence** (a guest who becomes a sponsor / vendor / performer / repeat). Keeps the actor
graph meaningful instead of bloated.

## Section 12 — Founder out-of-pocket = a donation attributed to Keith-the-actor (2026-06-02)

Keith's out-of-pocket spend on his own events is modeled as a **donation from Keith-the-actor** (role
`donor`), counted normally in `total_raised` — **not** a special "exclude-from-aggregates" category.
Money is fungible; it made the raise possible, so it IS money raised, attributed to the donor like
any other donor (DI#1 $1,800; DI#2 $162.44). Stored in `third_party_donations` with
`donor_name='Keith Berkman'`. (Donations have no actor FK yet — §14 / backlog.)

## Section 13 — Attendance = ticket-sales proxy, basis-tagged (2026-06-02)

No scan/headcount data exists, so **RSVP ≠ attendance — never report RSVP as attendance.** Where a
count is needed, use **ticket sales as the attendance proxy and tag the basis** ("tickets issued",
"RA tickets"); leave true `attendance` null unless a real count exists. (DI#1: "42 RA tickets",
attendance null.)

## Section 14 — "% to mission" is derived, not stored (2026-06-02)

The relational model has no native "donated" / "% to mission" field. It reconciles as
**% to mission = 1 − cost_to_raise_per_dollar**, which holds because we model **net_pl = donated**
(total_raised − expenses = what reached the mission: DI#1 2940−1800=1140; DI#2 9557−6557=3000).
`v_kpi_dance_infusion.cost_to_raise_per_dollar` = expenses ÷ total_raised; public "% to mission" =
1 − that. Headline figures also kept in `events.notes`. **Backlog:** add an actor FK to
`third_party_donations` (donations currently attributed by text `donor_name`, not linked to actor rows).

## Section 15 — A cache row that answers a different question than the one you're asking (2026-08-15)

`ra_artists` holds one row per artist carrying `next_event_date` — their **soonest**
upcoming show. It reads like "when this artist plays". It is not: it's "the first
time this artist plays, counting from whenever the pull ran". The Come With Radio
window filtered on that column, so an artist playing the 16th **and** the 25th
dropped out of a window starting on the 18th. On the 2026-08-18 + 4-week window that
hid **77 artists, 70 of them with a SoundCloud link** — invisibly, because a shorter
list looks exactly like a quieter month.

**Decision:** a date window over artists is evaluated against **`ra_events.lineup`**,
which carries every date, and the artist is re-pointed at the show they actually play
*inside* the window. The artist row's own date is one more candidate, not the source
of truth — partners and manual adds have no event row at all. One shared pool
(`raWindowPool()`) now feeds the list, the counts, the venue filter and all four
scan/match passes; each had re-derived the window separately, so they could disagree.

**The general rule:** a denormalized "next/latest/current X" column is a **summary of
the pull**, not a fact about the entity. Filter on the underlying rows. If you must
filter on the summary, the window has to start at the same instant the summary did.

Two more of the same family, found in the same audit — a bound that fires silently
reads as an empty result, and an empty result reads as truth:

- **DICE** detail-fetched the first 160 candidates *in tag order* and saved 159. The
  cap was binding exactly, so a 90-day request returned 7 days: weeks 2–4 of a 4-week
  window had zero DICE shows. Now it drops out-of-window candidates before spending a
  fetch, takes the rest soonest-first, and returns `dropped_over_cap` + `last_date`.
- **Ticketmaster's `city` is a literal string match.** "New York" is Manhattan — 27
  future shows across 11 venues, nothing in Brooklyn or Queens, so Brooklyn Steel /
  Kings Theatre / Avant Gardner did not exist as far as the pull was concerned. Now
  all five boroughs are queried, and only a dead *first* call is fatal.

**Standing requirement:** any pull that truncates, caps or samples must **report what
it dropped**, and the caller must surface it. "↻ Pull shows" was also swallowing TM
and DICE failures entirely — an outage and a genuine zero rendered identically. A
source that didn't answer is now named in the toast. Silent truncation is the failure
mode here, not the truncation itself.

## Section 16 — Internal work assigns to `profiles`; work touching outside people assigns to `actors` (2026-08-15)

Notes (`feedback_log`) gained an assignee in migration 138, and the obvious move was
to copy `task_assignments`, which points at **`actors`**. That would have been wrong.

The two tables answer different questions. A **task** can land on a DJ, a vendor, or a
venue contact — people who have no login and may never have one — so `actors`, the
people-and-orgs graph, is right for it. A **note** is the internal build log; its
readers are the five `profiles` with logins, and the notification bell (121) keys on
the **auth user id**. Assigning a note to an actor would mean maintaining an
actor→user mapping that does not exist, purely to send a notification.

**The rule:** if the thing being assigned is internal team work and needs to notify,
assign to `profiles`. If it can land on someone outside the team, assign to `actors`.
Don't unify them for symmetry — they have genuinely different populations.

Two related decisions from the same build, recorded so they aren't re-litigated:
- **One assignee on a note, not a link table.** The entire point is a single owner;
  the double-work problem is not solved by a note with three owners.
- **Quick capture defaults to unassigned.** Logging something you spotted is not the
  same as committing to build it. Claiming is one click in the table.
- **A converted note keeps a back-link** (`tasks.feedback_note_id`, 139, mirroring
  `meeting_note_id`). Without it a converted note simply goes `done`, and nothing
  distinguishes "we did this" from "this became work that is still open."

## Section 17 — An empty error body means the request was rejected before the SQL ran (2026-08-15)

Applying migration 139 through the Management API returned **HTTP 400 with an empty
body**, while the identical endpoint answered read-only queries fine. Half an hour
went into the SQL. The SQL was never the problem.

PowerShell 5.1's `Get-Content -Raw` decodes using the **system ANSI codepage**, not
UTF-8. The migration's comments contain em dashes; each came back as the three
mojibake characters `â€"`, which were then re-encoded into a payload the API rejected.
Reading the same file with `[IO.File]::ReadAllText(path, [Text.Encoding]::UTF8)`
applied it first try — `201 []`.

**The diagnostic that mattered:** a *SQL* error from this endpoint comes back as JSON
with a Postgres message and code (`{"message":"Failed to run sql query: ERROR: 42703
…"}`). An **empty** body means the request was rejected before execution — so
interrogate the payload, not the statements. Bisecting confirmed it: comments stripped,
the migration applied; every SQL construct in it (multi-statement, `begin/commit`,
dollar-quoting, comments) passed individually.

**Standing rule:** read any file whose bytes are going over the wire with an explicit
encoding. The same trap is why `ROADMAP.md` prints as `Come With â€" Platform Roadmap`
in a PowerShell console while being perfectly fine on disk — use the editor/Read path
for files, not `Get-Content`, when the content matters.

## Section 18 — A row limit you did not set is still a row limit (2026-08-15)

PostgREST answers with at most `max_rows` and says **nothing** when it truncates. On
`comewith-prod` that is **1000**. Every radio load in the dashboard was already past it —
1,327 future `ra_events`, 1,594 future `ra_artists`, 1,956 `sc_artist_cache` — and none of
them carried an `.order()`, so *which* thousand came back was arbitrary and could change
between two identical calls.

The damage was invisible in exactly the way Section 15's was. A shorter artist list looks
like a quieter month. Scanned artists read as unscanned, because a third of the cache was
never delivered. And it got worse the further out you looked: a window set two months ahead
could miss its own shows while the panel looked perfectly healthy.

**The rule:** a `.select()` with no `.range()` is a query with an undeclared cap. Page it,
and order by a **primary key** — ordering by a non-unique column (`event_date`,
`next_event_date`) lets a tie straddle a page boundary and silently skip or repeat rows.
The dashboard does this through `sbAll(build, pk)`; edge functions page inline. Same rule
for any new radio surface.

**The corollary, which is the more general lesson:** *every* bound in this pipeline was
written when the data was smaller than the bound, and every one of them became a silent
filter as the data grew — the 1000-row default, `dj-station`'s `.limit(160)`, DICE's
160-then-240 detail cap, RA's page budget. A cap is only safe if exceeding it is
**reported**. Where a cap is genuinely needed, return the count it dropped and surface it
in the UI; where it is not, page.

**And the trap that nearly shipped with the fix:** all three pull functions delete their
own source's rows before re-inserting, bounded only at the bottom (`gte(from)`). That is
correct exactly as long as every pull covers "today through the end of what we keep". The
moment a pull can be *narrower* — which is the whole point of aiming it at a window — that
delete throws away everything past the window it just fetched. Bound a delete at both ends,
or don't scope the fetch. Widening a read is never just a read change if a write is keyed
to the same range.

## Section 19 — The site owner is a row, not a role (2026-08-15)

Martin and Henry were promoted to full `master_admin`. The one thing they must not be
able to do is unseat Keith. That could not be expressed in the role system, because
`master_admin` was the top of it: the policy `"Master admin can manage all profiles"`
is `for all using (is_master_admin())` **with no WITH CHECK**, so any master_admin
could `PATCH /profiles?id=eq.<keith>` straight through PostgREST. There is no
role-change control in the dashboard at all — the UI was never the boundary.

**Decision:** ownership is a flag on a row — `profiles.is_owner`, exactly one — with a
`before insert or update or delete` trigger (`protect_site_owner()`) rather than an
RLS predicate. RLS on `profiles` would have to allow master_admins to write the table
generally; the trigger can allow the write and refuse the *specific column changes*
that matter, which is the actual requirement. Ownership can be **given** by the owner
and never **taken**.

**The vector that isn't obvious: `deleted_at`.** Under the 098 deactivation contract,
`is_admin()` / `is_master_admin()` / `user_can_access_module()` all treat a profile
with `deleted_at` set as no-role. So deactivating the owner locks them out completely
while `role` still reads `master_admin` — a guard that only watched `role` would have
looked correct and protected nothing. The guard covers `role`, `deleted_at`, `is_owner`
and `DELETE` as one unit.

**The deliberate hole:** the trigger exempts callers with no JWT (`auth.uid()` is null)
— service role, Edge Functions, and Management-API sessions. Without that exemption a
bad row could only be fixed by Supabase support. The honest consequence is that this
protects the **app**, not the **project**: the service-role key, an `SBP_PAT`, the
Supabase dashboard, GitHub and Netlify all still sit above it, and they are what
ownership actually means. Keep them Keith-only.

**Corollary, and it generalises:** a service-role Edge Function bypasses every trigger
guard, so it has to re-enforce the rule itself. `invite-user` now refuses the owner's
email — Supabase happens to error on an already-registered address, but that is its
behaviour, not our guarantee. Any future function that writes `profiles` inherits this
obligation.

**What this does NOT do**, stated plainly because it's easy to assume otherwise: the
two remaining master_admins can still remove *each other*, invite further
master_admins, read and write all company money, and flip `financials_released` on any
event. The 041–043 financial gate now applies only to Janelle and Liz. That was the
accepted trade of "same full access as me, except ownership".

---

## Section 20 — A prior value nobody writes is not a trend (2026-08-15)

The Strategy board rendered `– no prior reading` on every live-computed card since it
shipped, and nobody noticed *why*. `v_kpi_dashboard` took `current_value` from
`coalesce(computed, snapshot)` but `prior_value` **only** from `v_metric_prior` — the
second-latest **hand-logged** reading. Nothing hand-logs net P&L or subscriber counts,
so the metrics that mattered most were precisely the ones that could never show a trend.
Prod introspection settled it: `metric_snapshots` held readings for `youtube.*`,
`instagram.*` and `tiktok.*` and nothing else.

**A computed value has no history unless something writes one down.** `snapshot_kpis()`
plus a 06:30 UTC cron (after the 06:00 YouTube pull) now writes `v_kpi_computed` into
`metric_snapshots` as `source='computed'`. 27 metrics build history the same way YouTube
already did.

**"Prior" is not one thing, so it lives in one place.** `v_kpi_prior` defines it per
metric: the **previous completed event** for event metrics, the **previous 5 uploads**
for recent content, and the reading **nearest 30 days ago** for everything else. The
fallback when history is shorter than 30 days is the **earliest** reading on record,
never the latest — falling back to the latest compares a number to itself and renders a
permanent, confident "no change".

**A delta must say what it is measured against.** The old card showed `▲ 47`, which
never said *47 since when*. `prior_basis` now travels with the number, so the card reads
"▲ +47 vs about 30 days ago".

**Corollary — a nightly snapshot destroys "as of".** Once something writes daily,
"last captured" is always today and means nothing. `v_kpi_changed` walks the history and
returns when the value last actually **moved**, so a card can say "unchanged since Jul 2"
instead of "updated today" every day forever.

---

## Section 21 — The board's categories come from the metric key, not a column (2026-08-15)

The rebuild needed six categories where `kpi_targets.workstream` had four (Radio was
seven cards buried inside Audience; Site was a section of its own). The obvious move —
`update kpi_targets set workstream = 'radio' where metric_key like 'radio.%'` — is a
**silent production break**: the deployed renderer only resolves four workstreams, so the
instant that migration landed, nine cards would have vanished from the live board with no
error anywhere. The database and the front end deploy on different clocks, and a
migration cannot wait for a merge.

**So membership is derived from the metric key prefix in the client.** `radio.*` → Radio,
`site.*` → Site, and so on. Three things fall out of it: the DB change disappears
entirely; a new `metric_key` lands in the right category with no migration at all; and
anything matching nothing renders under **Other** rather than disappearing.

**The general rule:** when a schema change would alter what already-deployed code
renders, prefer deriving the same fact in the client. Ship the two halves on the same
clock, or don't couple them.

---

## Section 22 — A lifetime average cannot answer "did the last one work" (2026-08-15)

Almost every money card was an average across **every completed event ever**:
`parties.net_pl`, `parties.sell_through`, `di.cost_to_raise`. Those numbers blend a 2024
loss into a 2026 win and barely move, so the board could not answer the only question
anyone actually asks — *was the last one better than the one before?*

`v_kpi_event_series` now gives per-event values, and the `*_last` metrics read event 1
against event 2. The lifetime averages **stay**, in the drill-down, where they belong.

**Cost to raise $1 is the Dance Infusion health metric** (Keith's call, 2026-08-15): it
is what a DI event is judged by, over raised-per-event or cumulative-to-MS, which are
outcomes rather than efficiency. It is `comparison = 'lte'`, so **colour follows the
comparison, not the sign** — a falling number is the good one, and any renderer that
assumes "up is good" gets this backwards.

**Same trap, content edition:** `youtube.avg_views` is lifetime views ÷ all videos. Its
own tooltip admitted it "is NOT a read on recent performance", and it was still the
Content headline. `content.avg_views_recent` (last 5 uploads vs the 5 before) replaced
it, and immediately said something the old card structurally could not: 103 against 274.

---

## Section 23 — "0" and "cannot be measured" are different claims (2026-08-15)

A blank hand-logged card and a genuine zero rendered identically on the old board. They
are opposite statements — one is *we have no idea*, the other is *we checked and it is
nothing* — and conflating them makes the board quietly dishonest. Source badges
(`live` / `api` / `logged`, with a stale flag past 60 days) now sit on the card face
rather than inside a hover, progress bars render only where a value **and** a target
exist (0% for an untargeted metric read as failing badly rather than untracked), and
funnel conversion rates return **null, not 0**, when the denominator is missing.

**The funnel is where this matters most.** `v_event_funnel` measures site exposure →
ticket click → ticket sold → attended. It reads empty, and the empty state had to
explain itself: the beacon started 2026-07-24; the only two events that ever carried a
`ticket_url` (Knicks G5, Come With 7-11) finished before that; and **neither upcoming
event has one set**. Showing "0 clicks" would say *nobody clicked*. The truth is *nothing
was ever measurable*, so the UI names the missing field and raises a dated alert instead.

**Where the ticket CTA actually lives, because it is not where you would look.** The
ticket link is on the **homepage** — `index.html` renders one per upcoming event plus the
`#nsBtn` hero button. `event.html` reads `v_public_recap` and is a **retrospective
archive page with no CTA at all**. So a ticket click is recorded with `path='/'`, and
attributing by page path returns exactly zero forever. Clicks are matched to an event by
comparing `link_url` to `events.ticket_url`, **query string stripped on both sides** —
one stored URL is a Partiful link carrying an `fbclid` that whole-string equality misses.

**The operational consequence:** the beacon cannot backfill. A `ticket_url` added after
promotion starts loses every click that came before it, so it has to be set *first*.

---

## Section 24 — "Blocked" and "nothing found" are different answers (2026-08-18)

> ⚠ **Partly superseded the same day — see §27.** The reasoning below stands; the
> *conclusion drawn from it about Craigslist* was wrong. Craigslist RSS is dead, but
> Craigslist itself is scannable through the JSON endpoint its own search box calls, and
> Gear Watch now uses it. Do not cite this section as "Craigslist cannot be pulled".

Gear Watch was designed with Craigslist as a source. Testing it against the live endpoint
returned **HTTP 403 "Your request has been blocked"** on every search-RSS path, under a
browser user-agent and a bot one alike, while the Craigslist homepage returned 200 from
the same machine — proof of a deliberate block rather than a network problem. The HTML
search page returns 200 and contains **zero** listing markup; it is a JS shell that loads
results from an internal API.

This is §-worthy not because a source died, but because of what a dead source *renders as*
if you let it. A scan that reports "0 listings" when it was actually blocked tells the
reader **"your stolen gear is not being resold"** — the single most harmful sentence this
system could produce, and indistinguishable from good news. Same failure the Bandcamp
`fuzzysearch` endpoint produced when it answered HTTP 200 with `{"error":true}` and every
track came back "not on Bandcamp".

So the rule, now applied in both places:

- **Validate the payload, not the status.** `parseCraigslistRss` throws on a body that is
  not a feed, rather than returning `[]`.
- **A source that fails is reported as FAILED**, per source, in the digest and the panel —
  never folded into the total.
- **A source that is known-dead is reported as DISABLED, not FAILED.** Craigslist sits
  behind `CRAIGSLIST_ENABLED` (default off) with the 403 evidence in the header comment.
  A source that cries FAILED three times a day forever trains the reader to skim past
  failures — which defeats the point of reporting them at all.
- **What cannot be automated is handed back as a manual link.** OfferUp and Facebook
  Marketplace have no public API and prohibit scraping; the digest ends with saved-search
  links so they stay a 60-second human check instead of a scraper that rots.

## Section 25 — pg_cron gets a service-role bearer from vault, not a stored JWT (2026-08-18)

`014_cron.sql` deferred scheduled campaign sends in Phase 10 with an honest note: pg_cron
cannot construct an admin JWT, and the two ways out were "cron-secret header" or "vault +
service_role token in pg_net headers". Every cron job since has been inline SQL, so the
question stayed open for two months. Gear Watch needed an edge function on a schedule, so
it is now settled.

**The pattern:** `public.gear_watch_kick()` is `security definer`, reads the function URL
and the service-role key from `vault.decrypted_secrets` **at call time**, and posts via
`net.http_post`. The edge function accepts a service-role bearer OR an admin JWT — the
same door `pull-ra-market` already opened for exactly this purpose.

Three properties worth keeping in any repeat:

1. **The key never enters git.** The migration creates the *caller*; the secrets are
   stored once by hand with `vault.create_secret`.
2. **A missing secret is a documented no-op, not a failure.** With no secret the function
   writes `skipped: secrets not set` to `gear_watch_config.last_status` and returns. A
   cron job that errors silently every eight hours is worse than one that says why it did
   nothing.
3. **`search_path` must include `net`.** pg_net's functions are not in `public`, and a
   `security definer` function with a pinned search_path will not find `http_post`
   otherwise.

## Section 26 — A field you default is a signal you invented (2026-08-18)

The Craigslist parser had no per-listing location, so it filled in the obvious-looking
constant: `location: "New York (craigslist)"`. The feed is the NYC board, after all.

Then the scorer awarded **+20 for "local"** — and every listing on the board became local,
including the Philadelphia one in the fixture, which scored 55/100 and would have been
emailed as a candidate. The default did not read as missing data. It read as *evidence*.

The fix is to parse the neighbourhood out of the title's trailing parenthetical and leave
it **null** when there isn't one, because null scores nothing while a guess scores twenty.
The NYC board carries plenty of Philadelphia, Connecticut and New Jersey posts.

Generally: **a placeholder that flows into a computation stops being a placeholder.** It is
safe to default a field that is only ever displayed; it is never safe to default one that
is scored, filtered, summed or compared. Prefer null and lose the signal.

Caught by running the pipeline on a fixture before deploy — which is the argument for
having a fixture at all, given the live source was unreachable.


## Section 27 — "I couldn't reach it" is not "it can't be reached" (2026-08-18)

§24 concluded, from a real test, that Craigslist could not be scanned. Keith pushed back:
his brother had built a Craigslist car-listing puller with Claude. He was right and §24's
conclusion was wrong — and the gap between the evidence and the conclusion is the lesson.

**What the test actually proved:** the `format=rss` search paths return 403 to this
machine. **What was concluded:** Craigslist cannot be pulled. Those are different claims,
and the second does not follow from the first. One dead door is not a locked building.

**What works, verified 2026-08-18:** the internal JSON endpoint the site's own search box
calls —

```
https://sapi.craigslist.org/web/v8/postings/search/full?batch=<areaId>-0-360-0-0&cc=US&lang=en&searchPath=sss&query=<q>
```

200, with 47 live NYC results for "cdj". This is precisely the technique already written
down in CLAUDE.md for Bandcamp — *use the endpoint their own front-end calls* — and it was
not tried before declaring the source impossible. **When one access path fails, open the
site's own network tab before writing the obituary.**

Three decoding traps, all found by running it against live data rather than reasoning
about it:

1. **The payload is delta-encoded.** Posting ids accumulate from
   `decode.minPostingId`; dates are seconds after `decode.minPostedDate`; `price: -1`
   means "no price stated", and storing that as a number makes every unpriced listing the
   cheapest thing on the board.
2. **The geo string carries TWO indexes into TWO arrays** —
   `"<locationIdx>:<descriptionIdx>~lat~lon"`. Using the first for both put a Schenectady
   listing in Bushwick and handed it a local bonus.
3. **A query with no results returns `decode: 0`** — the number, not an object. Validating
   `!decode` as a bad payload reported *"nothing listed"* as *"we were blocked"*, which is
   §24's own mistake pointed the other way. Both directions are harmful; both are now
   tested.

And one that was not a Craigslist problem at all: geo terms were matched by substring, so
`"ny"` matched **albany**, and every upstate listing scored as local. Short tokens are
exactly the ones that need word boundaries. Now `isLocalTerm()`, with regression tests.

The canonical posting URL is `https://www.craigslist.org/view/d/<slug>/<token>`, built
from the `[6, …]` slug and the `[13, …]` token; the older
`/<area>/<cat>/d/<slug>/<id>.html` form 404s unless the category segment is exactly right.

**The habit worth keeping:** when a user says "I know for a fact this works", that is
evidence — usually of a path not tried. Test it before defending the earlier finding. Four
of the six bugs in this feature were found by running it against something real; none of
them were visible from the code.

---

## Section 28 — A selection the filter cannot see is a mass update with no blast radius (2026-08-19)

The Expenses tab kept selected row IDs in `expDash.sel` and never reconciled them
against the active filter. Select 30 rows, narrow the filter to 5, apply a bulk
category change — and all 30 were written. Twenty-five of them were invisible at the
moment they changed. Keith found it the way these are always found: by discovering
work he had just done had been silently overwritten.

The bulk bar was already careful in the way that is easy to be careful: every button
named the count it would affect. That is worth nothing when the count is right and
the *membership* is wrong.

**The rule: a selection may only ever contain rows the current view shows.** Prune on
every render, and say how many were dropped. A selection that quietly shrinks is only
marginally better than one that quietly grows — both are the UI knowing something the
person does not.

`pruneSelection(sel, visibleRows)` now enforces this for Expenses and Income. Anything
that grows a bulk-edit surface should call it too.

---

## Section 29 — `position: sticky` needs a scrollport that actually scrolls (2026-08-19)

Sticky table headers were added and did nothing. The CSS was right; the containing
block was not.

`.main` carries `overflow-x: auto`. Per spec that coerces `overflow-y` from `visible`
to `auto`, so `.main` became the nearest scroll container for every table inside it —
but `.main` has no height limit, so it never scrolls. The window does. A sticky
element resolves against a scrollport that never moves, so it never moves either.

Two things worth carrying:

1. **`overflow-x: auto` is never only horizontal.** It silently makes the element a
   scroll container in both axes, which changes what every `position: sticky`
   descendant is measured against.
2. **Fixing the shell has a blast radius.** Making `.main` the real scroller broke
   fourteen `window.scrollY` / `window.scrollTo` call sites that preserved scroll
   position across re-renders — they would have read 0 from a window that no longer
   moves, silently. They now go through `scrollPos()` / `scrollToPos()`, which ask
   whichever element is actually scrolling. Search for those before changing a scroll
   container again.

The first attempt at this shipped the CSS alone and was reported back as still broken.
Setting the property is not the same as verifying the behaviour.

---

## Section 30 — Reportability is a stored decision, not a category (2026-08-19)

`v_contractor_1099` was first built on `category = 'Contractors'`. It under-reported
two payees who had crossed the $600 threshold — Janelle Sochet showed $700 against
$900 actually paid, 19th & 7th showed $900 against $1,800 — because the rest of their
money sat in 'Marketing' and 'Production'. The threshold is measured per payee per
calendar year across all service payments; it does not care about our buckets.

Deeper than the query bug: **the ledger does not hold the facts the answer depends
on.** Entity type, goods-versus-services, whether a payment was a reimbursement — none
of it is in an expense row. Inferring it from category is what produced the wrong
numbers in the first place.

So the decision is stored on the actor (`tax_1099_status`), set by a person, with
'undecided' surfacing on a review list rather than being guessed. A list that says it
is incomplete is worth more than a confident wrong one.

Corollary found the same day: a payee that exists only as vendor text has nowhere to
record a decision, so it would sit on the review list forever with no action available
that could clear it. Those now read `'no vendor'` rather than `'undecided'` — a
different problem needing a different fix should not share a label.

---

## Section 31 — A payment rail is not a counterparty (2026-08-19)

Migration 158 seeded **Venmo** as an actor with a matching alias rule. Every Venmo
payment therefore resolved to a single payee called Venmo, regardless of who received
the money. It surfaced as a $650 false positive on the 1099 review list — two charges
to two different people for two different things, aggregated because they shared an
app.

The false positive was the harmless direction. The dangerous one is the same mechanism
running the other way: one person paid repeatedly through Venmo, their real total
hidden inside a bucket named after the rail.

**Vendor text from a bank statement describes how the money moved, not who received
it.** `Venmo`, `Sq *`, `Ubr `, `In *` are all descriptors. Checked for the same pattern
across PayPal, Zelle, Cash App, Square and Stripe — no other rail had an actor row.
Check again before seeding vendor aliases in bulk.

---

## Section 32 — A model that requires a parent will meet something with no parent (2026-08-19)

`event_photos.event_id` was NOT NULL, which was fine for as long as every photo came
from a show. It failed on the first press shoot: Keith paid a photographer to
photograph *him*, and there is no event those images belong to.

The tempting fix — create an event called "Press shoot" — would have put a photo
session in the events list, in the pipeline, and in the P&L next to real shows. The
schema would have stayed clean while the *meaning* of "event" quietly rotted.

A photo now hangs off a subject as well as, or instead of, an event, with a CHECK that
it has at least one so nothing can be uploaded into nowhere.

Shipped alongside it, and the more important half: **`is_public` defaulted to `true`.**
Every upload went live on the public site the moment it finished. For a library you
pick *from*, publishing is a decision, not the resting state. Default flipped to
false — and existing rows deliberately left alone, because silently un-publishing live
gallery images would have been a worse surprise than the default was.

---

## Section 33 — Blue Sky is a stage, not a new table (2026-08-19)

Keith needed somewhere to put gigs he wants but does not have, that later either
become real bookings or get dropped. The instinct is a new `prospects` table. The
right answer was already in the schema: `events.stage` permits `'idea'`.

Two numbers make it useful — `expected_revenue` and `confidence` (0-100) — and
`v_pipeline` returns the product. Ten $1,000 gigs at 30% is $3,000 of forecast, not
$10,000, which is the entire point of writing them down instead of hoping.

Because it is the same row throughout, a Blue Sky event is **promoted** (stage →
confirmed, book real income) or **dropped** (status → cancelled) without moving
anything between tables. The row survives either way, so the hit rate becomes
measurable rather than anecdotal. Nothing reaches the P&L: `v_pl_monthly` reads income
and expenses, and a Blue Sky event has neither until it is real.

Related gap closed at the same time: `v_event_money.missing_revenue` only looked
backwards — past events carrying costs with no fee. An upcoming show with no money on
it stayed invisible until it became a past show with no money on it, which is too late
to do anything about. `v_pipeline.needs_revenue_estimate` is the forward-looking
version. It currently returns all 8 upcoming events.

---

## Section 34 — Cost is incurred when it is agreed; cash moves when it is paid (2026-08-20)

161 gave income three states because most of what Come With earns is agreed long
before it is paid. Costs had no equivalent, so a DJ booked in August and paid in
October could only be recorded two ways, both wrong: leave it out (understating what
the event cost) or enter it as a normal expense (understating cash by pretending the
money had already gone). 177 gives `expenses` the mirror of income's states —
`accrued` -> `invoiced` -> `paid`.

**The split is only worth anything if each view picks a side.** Adding the column is
the easy part; deciding what counts where is the decision:

| view | basis | why |
|---|---|---|
| `v_pl_monthly` | all three | a cost is incurred when the obligation is |
| `v_cash_position` | `paid` only | otherwise a payable silently drains the float |
| `v_contractor_1099` | `paid` only, in the year **paid** | a 1099 is cash-basis |
| `v_capital` | `paid` only | nobody personally carried a bill nobody has paid |
| `v_tax_year` | `paid` only, `committed_unpaid` shown separately | filed on cash |

The 1099 and tax-year change is the subtle one: the year is now
`coalesce(settled_at::date, date)`, not `date`. A fee accrued in December and paid in
January belongs on next year's form. Every existing row backfilled to `paid` with
`settled_at` null, so the coalesce falls back to `date` and **every number this
database reported the day before was byte-identical the day after** — proved by
snapshotting 396 view keys, applying inside a transaction, diffing, and rolling back.
Nothing moves until someone records a payable on purpose.

Two smaller things fell out of it, both cases of a check that stopped making sense:

- **"No cash source" must not fire on an unpaid bill.** A bill that has not been paid
  has not left an account, so asking which account it left is nonsense — and the queue
  would have grown every time someone planned ahead properly. `v_cash_position`'s
  `unknown_src` and the Expenses tab chip both filter to `paid` now.
- **The settle dialog asks which pot paid it.** Without a `cash_source` the payment
  never draws down the float and the row lands straight back in the unknown-source
  queue, so the one moment the answer is actually known is the moment to ask.

The event Money panel gained the surface for all of it: a summary strip that separates
earned from banked, per-row status with a `settle`/`pay` action, and **"Link existing"**
— because 203 of 266 expenses were marked `event_na` and re-typing one to attach it to
an event is how you end up with the charge recorded twice.

---

## Section 35 — A forecast is not a fourth status (2026-08-20)

177 gave income and expenses three states each, but all three are **commitments**:
`accrued` already means "we have agreed to this", which is why the P&L counts it. There
was still nowhere to put the line before that — the DJ we intend to book, the bar take we
expect. Keith asked for it, and the obvious implementation was wrong.

**Adding `planned` to `expenses.status` would have been three lines of DDL and a permanent
hazard.** Every view that sums expenses or income *without* a status filter would silently
start counting speculation as fact: `v_pl_monthly`, `v_tax_year`, `v_event_summary`, the
KPI views, and the 011 / 022 / 026 / 043 / 060 views. One missed filter and a guess is in
the P&L — the exact failure §33 exists to prevent. **A separate table cannot leak, because
nothing that computes the P&L reads it.**

`budget_lines` was already the right table and nothing had ever written to it. It has
carried `(event_id, scope, category, direction, planned_amount)` since 026, its `scope`
check has permitted `'event'` from the start, it has an admin-only RLS policy — and
`v_pl_monthly_vs_budget`, the one view that turns budget into a P&L column, filters
`scope = 'period'`. Event-scoped lines are invisible to it **by construction**, not by
remembering to filter. The 37 rows in it today are all period rows and were untouched.

**Realising a forecast stamps it, it does not delete it.** When the DJ is actually booked
the line gets `realized_at` plus the id of the row it became, and stops counting as
forecast — a forecast that keeps counting after it comes true is an overstatement with a
good excuse. Keeping the row is what makes the estimate comparable to the outcome, which
is the only way forecasting ever gets better. Verified on prod: two lines in, P&L
byte-identical; commit one at $850 against a $900 plan; forecast drops to zero, the P&L
picks up exactly $850, and the −$50 variance is still readable on the budget line.

### The panel that reads like the P&L

Keith's words were "the main view format is too hard to read". The list of rows was fine
for five rows and useless for thirty. It is now the **company P&L's own table** — same
`pl-table` classes, same section bands, same carets, same Expand all / Collapse all —
scoped to one event, with four columns that read left to right as the life of a dollar:

**FORECAST** (planned, never in the P&L) · **BOOKED** (what the P&L counts, paid or not) ·
**SETTLED** (of that, money that moved) · **vs plan**.

Two things that only showed up because the render path is now under test:

- **A realised forecast was still counted**, on top of the row it became. `v_event_forecast`
  filters `realized_at`; the panel reads the *table*, and a filter that lives in only one of
  two places is a filter that does not exist.
- **Only forecast and settled rows had an editable amount**, so a committed cost — the row
  you most want to correct — was read-only. Booked is now the editable figure for anything
  real; Settled mirrors it, because settled is decided by the status, not typed.

`scripts/test_money_panel.mjs` executes the render path against fixtures and asserts the
rollup arithmetic. It exists because `node --check` proves the file parses and cannot tell
you a function the renderer calls was deleted — which is exactly what happened while
rebuilding this, twice.

---

## Section 36 — The audit, and the one pattern under most of it (2026-08-20)

A full sweep of the ecosystem: 106 tables, 177 foreign keys, 56 views, 29
security-definer functions, and a row-level census of every link the architecture
implies. Most of it was in good shape — RLS is on everywhere with a real policy on
every table, and no view is anon-readable that should not be. What it did find fell
into three groups.

### 1. "Needs a link" with no way to say "has none"

`expenses.event_na` was the only place in the schema where an intentional blank could
be *declared*. Everywhere else it looked exactly like an oversight:

- 7 expenses had no payee actor because their "vendor" is **Food & Beverage**, **Gas /
  Transportation**, **Presents** — categories, not businesses. There is no payee and
  never will be.
- 23 social posts had no event because they are Content Creation planning slots.
- 123 guests had no actor, which is correct: an attendee is not a business contact.

Every one of those would have been flagged forever. **A queue that can never reach
zero is a queue people stop reading**, which costs you the real finding sitting in it.
179 added `income.event_na`, `expenses.payee_na` and `social_posts.subject_na`; 180
added a general `data_health_waivers` so a future check can be dismissed **with a
reason** rather than needing a migration.

The same instinct fixed three checks before they shipped. "Tickets not linked to a
guest" flagged 9 rows that are deliberately **lump** rows holding reconciled Dance
Infusion totals — narrowed to single-seat tickets, 9 → 0. "Guests not linked to an
actor" became "guests whose *email already matches* an actor", 123 → 1. Getting a
check to be quiet when things are fine is most of the work of writing one.

### 2. SECURITY DEFINER + PUBLIC EXECUTE

**A definer function runs as its owner, and Postgres grants EXECUTE to PUBLIC unless
told otherwise.** On this project `authenticated` includes every radio listener who
ever signed up. `autolink_data` — which writes `actor_roles`, `guests`, `expenses` and
`income` — shipped in 181 reachable by all of them. Mine, one session old. So had
`snapshot_kpis`, which writes the KPI history the strategy board reads and which has no
other source.

Every other definer function in `public` was already fine, by one of two routes:
an internal guard, or EXECUTE granted only to `postgres` + `service_role`. 183 closed
the three that were not, allowing a **null `auth.uid()`** so pg_cron and the service
role still work — the same exemption 140's `protect_site_owner()` makes, for the same
reason.

`post_apply.sql` now checks for the whole class. Its first draft FAILed on six
functions, all false positives, and had to be narrowed three times: trigger and
event-trigger functions cannot be called directly; read-only RLS predicates are
supposed to be callable; and establishing the caller counts **however it is done** —
`actor_set_task_status` guards through `current_actor_id()`, which is the DJ
scoped-link pattern and entirely legitimate. What survives is the real thing: *it
writes, anon or authenticated can call it, and it never asks who is calling.*

### 3. Automation that leaves a receipt

`autolink_data()` is **dry by default** and only makes links already implied by data
somebody entered on purpose — an actor who is the payee on two expenses **is** a
vendor; a donor name that matches an actor's display name **exactly** is that actor.
No fuzzy matching, ever: §31 exists because one bad merge collapsed unrelated payees
into a single actor.

Every run of either function writes a row to `data_health_runs` with a per-action
summary, and the panel renders that history. **A nightly process that mutates the actor
graph and leaves no receipt is not automation, it is drift with a schedule.** The
preview and the apply are the same function with one flag, because a preview produced
by different code than the apply is not a preview.

What it actually did on first run: 11 actor roles inferred from relationships that
already existed, 1 guest linked by exact email, 8 donations linked by exact name (in
179), 16 blank event stages filled from the status each event already carried. Zero
risky matches — the 7 category-shaped "vendors" were correctly left alone.

---

## Section 37 — The ledger was public, and every check said it was fine (2026-08-20)

Found while answering a question about private SoundCloud links. Anonymous callers
could read **29 expense rows with payee names and amounts, 59 ticketing rows, 16
donations with donor names, 12 sponsorships and 9 income rows**. Closed in 185.

### The bug

043 put this on all five money tables:

```sql
for select using (can_see_event_financials(event_id))
```

and defined the helper as:

```sql
select public.is_master_admin()
    or (p_event_id is not null
        and exists (select 1 from events e
                     where e.id = p_event_id and e.financials_released));
```

**The second branch asks what has been released and never who is asking.** RLS
policies apply to role `public`, which includes `anon`, so the moment an event had
`financials_released = true` its money became world-readable. The intent — *staff
see an event's money only once it is released* — was half-expressed: the release
condition was written down, the staff condition was assumed. 185 adds
`public.is_admin()` to that branch and nothing else changes.

### The part worth remembering: two checks that couldn't see it

**1. A grant check cannot see an RLS leak.** `post_apply.sql` verifies the five
financial VIEWS are anon-revoked, and they are — that check has been passing
honestly for months. But the leak was on the underlying TABLES, which carry an anon
grant from 013's default privileges and rely on RLS alone. Different mechanism,
invisible to a grants query.

**2. Every REST spot-check in this repo was run with an empty API key.** `.env` has
no `SUPABASE_ANON_KEY` — the variable is `SUPABASE_PROD_PUBLISHABLE_KEY`. An empty
apikey returns **401 for everything**, public or not. So the check printed a column
of `401`s, which is exactly what a passing run looks like. Every anon verification I
reported this session — after 177, 178, 180 — was vacuous. The invariant happened to
hold for the views; nobody had established that, we had just been told it in a
convincing font.

Both are the same failure: **checking a proxy for the invariant instead of the
invariant.** The same shape as the two checks in `post_apply.sql` that cried wolf on
their first run, and the same shape as the Bandcamp endpoint that answered HTTP 200
with `{"error":true}` and made every track read as "not available".

`scripts/check_anon_exposure.py` is the fix. It reads a known-public view first and
**refuses to run** unless the key actually works, then reads the **body** of every
sensitive table — because on a table `200 []` is correct and `200` with rows is a
breach, and the status alone cannot tell you which one you have.

### And a smaller one, same sweep

`v_equipment_roi` (purchase prices, revenue per item), `v_mailing_list_health`
(list size) and `v_metric_prior` (the KPI scoreboard) were anon-readable with
nothing public reading them. Revoked in 186. `v_kpi_targets_current` was left alone
and flagged instead: `tools/visualizer.html` reads it with **no sign-in at all**, so
revoking would have broken a working tool silently — which is the thing this whole
section is about.

## Section 38 — An inline editor must not narrow the field it edits (2026-08-21)

The Social Calendar's timeline view became a list view built to the events-list
spec: the same `data-table`, the same banding, the same chip filters, and the four
fields that actually move a post along editable in place.

Two of those four fields could not take the obvious editor, and both would have
failed the same way — **silently, on save, destroying data the user could see a
second earlier**.

- **`social_posts.channels` is an ARRAY.** A single `<select>` bound to it turns a
  post that goes out on Instagram *and* TikTok into a post that goes out on one of
  them, the moment anybody touches that cell for any reason. The cell renders one
  removable chip per channel and a separate `＋` select that only offers channels
  the post does not already have. Adding is additive; removing is explicit.
- **`social_posts.content_pillar` is FREE TEXT.** The modal has always been a text
  box, so the column holds whatever anyone typed. A select over a hardcoded list of
  pillars silently rewrites any value not on that list to whichever option the
  browser picked instead. The options are **derived** — the five we always use, plus
  every distinct value on file — so an off-list `takeover` renders selected and
  survives an edit to the row's stage.

The general rule: **an inline editor is a promise that the widget can express every
value the column can hold.** Where it cannot, either widen the widget or leave the
field to the modal. A `<select>` over an array or over free text is not an editor,
it is a delete button with a friendly label. Same family as §26 (never default a
field that feeds a computation) — a lossy control and an invented placeholder both
replace real data with something that merely looks reasonable.

Regression-tested in `scripts/test_content_center.mjs`: a two-channel post keeps both
chips and is not re-offered a channel it already has; an off-list pillar comes back
`selected`. Both checks were mutation-tested — breaking them fails the suite.

While there: the timeline view is **gone**, not kept alongside. Keeping it would have
left two views called "List", and the list strictly supersedes it — everything the
timeline showed, plus editing, plus filters. Views: Calendar, List, Board.

## Section 39 — A deferral has to carry the check that would kill it (2026-08-21)

186 revoked three anon-readable internal views and deliberately left a fourth,
`v_kpi_targets_current`, with this written into the migration:

> tools/visualizer.html reads it ANONYMOUSLY - it has no sign-in at all - so
> revoking would break a working internal tool without warning.

**Every clause of that was wrong.** `tools/visualizer.html` line 7 loads
`/staging/guard.js` and line 60 imports its Supabase client from it — the same admin
gate every `/staging/` page uses; with no session it redirects to `/dashboard.html`.
And the tool could never have worked signed-out anyway. Asked as the public with a
key that actually works:

| what the visualizer reads | as anon |
|---|---|
| `metric_definitions` | `200 []` — RLS returns nothing, so the metric picker is empty |
| `v_data_points` | `401` — already revoked, nothing to chart |
| `v_kpi_targets_current` | **`200`, real rows** |

Two of its three sources were already closed. The grant was not holding a working
tool up; it was publishing every KPI target we have set. Revoked in **187**.
`authenticated` keeps SELECT, verified before and after, so nothing changed for a
signed-in admin.

### The part worth remembering

This is §37's failure one level up. There, two checks tested a **proxy** for the
invariant. Here, the decision not to check rested on a **premise stated in prose**
that nobody had ever executed — and prose in a migration header reads exactly as
authoritative as a verified fact, because it sits in the same file.

So: **when you defer a security fix, write down the command that would prove the
premise wrong, and run it.** "The tool reads it anonymously" is a claim about a live
system; it takes one `curl` with a real key. Three lines of investigation would have
closed this on 2026-08-20 instead of parking it as a decision for Keith.

Corollary, and the reason this was cheap to find: **the leak stayed on a list.** The
carryover named it as item 2 and `check_anon_exposure.py` carried it in `PUBLIC_OK`
with a comment saying why. A known exception that is written down where the sweep
will show it is survivable; the same exception held only in someone's head is not.
It has now moved to `MUST_BE_EMPTY`, and **nothing in `public` is anon-readable
except the public site feed.**

## Section 40 — An invoice is not revenue (2026-08-21)

Invoicing shipped across 188–194. Every design decision in it follows from one
rule, written into 188's header because it is the thing that will be forgotten
first:

**The income row is the revenue. An invoice is the document that asks for it.**

Nothing in the invoicing schema sums into the P&L. If an invoice also booked
revenue, every invoiced job would count twice — once as the accrual and once as
the bill — and the error would look like growth.

```
income row (accrued)   the money we are owed          <- the P&L counts this
invoice + lines        the document asking for it     <- counts nothing
invoice_payments       cash arriving against the doc  <- still not revenue
income row (received)  settled, when the invoice is    <- the cash date
                       paid IN FULL
```

161 gave income three states — `accrued -> invoiced -> received` — and the
middle one had been unreachable for months because nothing could produce an
invoice. Every income row on prod was `accrued` or `received`. Sending an
invoice is now what moves rows to `invoiced`, and paying it in full is what
moves them to `received`, carrying the payment's date and method as the cash
date and source.

**Partial payments live on the INVOICE, not the income row.** An income row has
one `amount` and one `settled_at` and cannot be half settled. A deposit is
recorded against the invoice; the rows behind it flip only when the balance
reaches zero. That is why `invoice_payments` exists at all rather than a
`paid_amount` column.

### Totals are computed, never stored

`subtotal / discount / tax / total / paid / balance` live in views over the
lines and payments. A stored total is a number that can disagree with the rows
underneath it, and on an invoice that disagreement is the difference between
what you charged and what you can prove you charged.

The consequence is that the arithmetic exists in **two** places — `v_invoice_totals`
for the dashboard, `computeTotals()` in `template.ts` for the PDF and the
client's web page — and they must agree forever. So:

- both were checked against prod inside `BEGIN..ROLLBACK` on the case designed
  to pull them apart (a per-line discount **and** an invoice-level discount, a
  non-taxable line, tax on top of a discount): subtotal 2270, discount 227,
  taxable base 1935, tax 171.73, total 2214.73 — identical to the cent;
- `scripts/check_invoice_sql.sql` and `scripts/test_invoice.mjs` hold the two
  halves, so changing one without the other fails a test rather than a client's
  arithmetic.

The invoice-level discount is **apportioned across the taxable base in
proportion**, so turning tax on can never charge tax on money the client is not
paying. Rounding happens once per line and once on the tax, so the printed lines
add up to the printed total.

### Two smaller rules from the same build

**Tax off and tax at 0% are different claims.** The row only prints when
somebody has asserted it. Same family as §23 — never render a blank as zero.

**Snapshot what the document says; look up what the document needs.** The
bill-to name and email are copied onto the invoice at creation, because a
document that silently rewrites itself when a contact is renamed is not a record
of anything. The payment block is read fresh each render, because if you change
banks you want the current details, not last year's.

## Section 41 — Grants are checked before RLS (2026-08-21)

188 tried to make `invoice_settings` master-admin-only and did it twice:

```sql
create policy invoice_settings_master on public.invoice_settings
  for all using (public.is_master_admin());          -- correct
revoke all on public.invoice_settings from anon, authenticated;   -- fatal
```

The revoke made the Payment details screen unopenable **by everyone, including
the owner**. The screen is ordinary dashboard code reading the table as the
signed-in user; with no grant, PostgREST refuses before RLS is ever consulted.

Two things worth keeping:

1. **Revoking a grant does not make a table "admin only". It makes it
   nobody-only.** RLS is what decides *who among the grantees*; the grant is what
   decides *whether the role can reach the table at all*. They are not two
   strengths of the same dial.
2. **The failure presents as a problem with the CALLER.** The error is
   `permission denied`, so the dashboard reported "Payment details are
   master-admin only" and Keith went and checked a role that was correct all
   along (`berky@comewith.org`, master_admin, `is_owner`). A permission error
   should name what was refused, not guess why.

Fixed in 191: `grant select, update to authenticated`, policy unchanged. Proved
on prod inside `BEGIN..ROLLBACK` by impersonating real accounts — berky 1 row,
henry 1 row, janelle (sub_admin) 0 rows — and the anon sweep still reports the
table blocked.

The shape generalises past this table: **if a screen cannot read something, check
the grant before you check the policy**, because the grant failure is the one
that lies about whose fault it is.

## Section 42 — A screen that changes shared chrome must have it reset by the opener (2026-08-21)

`openKpi()` is one modal reused by every screen in the dashboard. The invoice
editor is the only caller that changes its *chrome* rather than just its body: it
widens the modal, and it hides the submit button because it has no single save
action.

Both leaked into whatever opened next, and both were reported as separate bugs
by Keith days apart:

- **width** — Record a payment and Send opened at 1040px, laid out for a form of
  two fields;
- **submit** — `$('kpiModalSubmit').style.display = 'none'` survived, so after
  opening *any* invoice, Send, Record a payment and Payment details all rendered
  **with no submit button at all**. "There is no send button" was this.

The fix is not "remember to put it back". It is that **`openKpi` resets every
property any screen is allowed to set** — width, submit visibility, and the new
optional third button — and `closeKpi` does the same. A caller may change the
chrome; a caller may not be trusted to restore it, because the caller does not
know what opens next.

The test asserts all three resets and was mutation-checked: re-introducing
either leak fails the suite. This is a guard rather than a fix precisely because
it bit twice.

Worth noting what did *not* catch it: `node --check` passed happily both times.
The file parses perfectly with a leaked inline style. Only running the screens in
order, or asserting on the reset, shows it — the same lesson as §38's note that
the money panel's own test caught a helper defined outside its region while the
syntax check saw nothing wrong.

## Section 43 — A generator that decides and writes in the same breath can't be reviewed (2026-08-21)

`generate_day_of_tasks` read the event, chose the steps, and inserted them in one
transaction. The only interaction it offered was a `confirm()` describing what it
was *about* to do in prose. You found out what had actually been created by
looking at the task list afterwards.

Making the steps editable first was not a UI problem. It was that **the decision
and the write were the same function**, so there was no moment at which the
proposal existed and could be shown to anyone. The fix is the split:

- `plan_event_tasks(event, set)` — decides, returns rows, writes **nothing**
- `generate_day_of_tasks` — loops the plan and inserts

The generator is now a thin consumer of the planner, which matters more than it
looks: the calendar gap panel **already** re-implemented the generator's filter
client-side, to promise a count that matched what the button would create. That
was two copies of the rules. A third — a preview that decided separately from the
thing that wrote — would have drifted the first time either changed, and drifted
*silently*, because a preview that over-promises looks exactly like a preview
that's right.

The corollary is worth stating: **a review step replaces a confirm dialog, it
does not sit next to one.** Both entry points dropped their `confirm()`. Asking
"are you sure?" before showing someone the eleven things they're agreeing to was
never really a question.

## Section 44 — If people can rename a thing, its identity cannot be its name (2026-08-21)

Template-generated tasks were matched back to their template by
`lower(trim(title))`, in two places: the generator's "already exists" suppression,
and the gap panel's "N of M workflow steps missing". That was survivable for as
long as the titles were machine-written and nobody could edit them.

The whole point of the review flow is that you *can* edit them — rename
"Confirm vendor arrival window" to "Check with Sal re: 6pm drop" as you create it.
Under title-matching that rename means the step reads as missing **forever**, and
the next run re-creates the original alongside your renamed one. The feature would
have quietly corrupted the thing that measures it.

So `tasks.template_id` carries the link, with the title kept only as a fallback
for rows created before the change (34 backfilled). The general rule:

> The moment you let a user edit a field, that field stops being available as a
> join key. Identity has to move to something they can't type.

Same shape as the `station_no` / `edition_seq` split (§ radio): a number a human
reads is not the number the system keys on.

## Section 45 — `revoke ... from anon` on a new function is a no-op (2026-08-21)

Migration 195 shipped with:

```sql
revoke all on function public.plan_event_tasks(uuid) from anon;
```

The post-apply check reported **FAIL** — anon could still execute it. Postgres
grants `EXECUTE` on a newly created function to **`PUBLIC`**, and `anon` inherits
that. Revoking from `anon` removes a grant `anon` never separately held.

The correct form revokes PUBLIC and grants the role you actually want back:

```sql
revoke all on function public.f(args) from public, anon;
grant execute on function public.f(args) to authenticated;
```

This is the same fact 183 acted on for `snapshot_kpis` (`from public, anon,
authenticated`) — the knowledge was in the repo and still didn't survive contact
with a new migration, because the `from anon` form *looks* correct and fails
silently. Both functions guard themselves with `is_admin()` anyway, so nothing
was ever exposed; what was exposed was the gap between the check and the review.

**Reading the SQL did not catch this. The post-apply grant check did.** Which is
the argument for running it every time rather than when a migration "looks
grant-ish" — this one wasn't about grants at all, it was about a new function.

## Section 46 — A migration that DROPS something must ship with its UI, not before it (2026-08-21)

196 dropped `task_templates.event_type`. The deployed dashboard still selected
that column, so between applying the migration and merging the branch, two live
surfaces were broken on comewith.org: the Templates page rendered an error panel,
and the calendar's gap scan degraded to "scan unavailable".

The database is not branchable — a DB change that ships before its UI is the
normal shape here, and 145 did exactly that. But 145 was **additive**. The
asymmetry is the lesson:

- **Additive** (new column, new function, new table): the old UI keeps working,
  and the window is harmless. Apply whenever.
- **Destructive** (drop a column, drop a function signature, tighten a
  constraint): the old UI breaks the instant it applies. The window is a live
  outage, and its length is however long the UI takes.

For destructive changes, either apply *after* the UI is merged and ready to
deploy, or make the change in two migrations — add the new shape, ship the UI,
drop the old shape — which is the only version with no window at all.

What made this survivable rather than serious was luck about *what* broke: both
casualties were read-only surfaces that already degrade gracefully. The apply
button kept working only because adding a defaulted second parameter left the
one-argument RPC call resolvable — verified, not assumed. Had the new signature
not been call-compatible, dropping the old function would have broken the
feature the migration existed to improve.

Also worth recording, since it was a deliberate choice and not an oversight:
`event_type` was **dropped rather than left nullable**. A stale column that
nothing reads is worse than no column — the next person filters on it and gets a
silently empty list, which is the failure mode this file keeps returning to.

---

## Section 47 — A forecast keyed on the unit's NAME can never be compared to actuals (2026-08-21)

`budget_lines` held a hand-built forecast that looked completely reasonable:
`Come With Party #1 (7/11)`, `DJ Gig #1`, `Equipment Rental #1`..`#6`, each with
an income row and an expense row, plus standing `Marketing` $500 and `Software`
$230. Thirty-seven rows, $33,469. Someone had done real work.

None of it could ever have produced a variance number. `v_pl_monthly_vs_budget`
joins plan to actual **on `(period, category)`** — and those rows put the *unit's
name* in `category`. No P&L category is called "DJ Gig #1", so the join matched
nothing, every line reported 100% variance, and it had been doing so silently
since the day it was written.

The dashboard made it worse in the quietest possible way: `renderPLGrid()`
fetched that view on **every** P&L open and built a `planned` lookup from it —
then never read the variable. A variance feature wired to nothing, sitting on
top of a join that could not succeed. Neither half was visible as a failure,
because the output of both is *no output*.

Two rules out of it.

**A field that is a JOIN KEY is not a label.** `category` is how plan meets
actual. The moment it carries "which one is this" instead of "what kind is
this", the two sides stop being comparable and nothing announces it. The unit's
identity needed its own home — which is what `plan_offerings` is.

**Dead code that computes is worse than dead code that sits there.** An unused
`const` is a tidiness problem. An unused `const` built from a network fetch on
every render is a cost being paid for an answer nobody reads, and it reads to
the next person as "variance is handled here" — which is precisely why it
survived. When the feature moved to its own tab, the fetch and the lookup were
deleted rather than left "in case".

## Section 48 — Seed from what you can derive; flag what you had to guess (2026-08-21)

Migration 199 seeded six offerings out of those 37 legacy rows. Most of it was
honest derivation: the amounts are Keith's own budget figures, and the ticket
economics came from real `ticketing` history (Dance Infusion: 61 paid heads at
$28.06, both computed, neither invented).

One thing could not be derived. The $1,200 sitting against "Come With Party #1"
is a single number covering venue, talent and marketing, and the P&L category it
belongs to is simply not recoverable from it. Splitting it three ways would have
looked like data and behaved like data — feeding contribution, margin, breakeven
and every variance figure downstream — while being something we made up. That is
§26 exactly: a placeholder that reaches a computation stops being a placeholder.

So the split was not invented. Each seeded line carries `needs_review`, the
offering reports `provisional`, and the board says so in the header rather than
presenting the forecast as settled. The number is usable *and* labelled.

The same logic forbade a tempting shortcut in the other direction. Equipment
Rental and Event Production have no expense in the legacy budget, and Artist
Showcase has no income. Writing a `$0.00` line would have been easy and would
have asserted "this costs nothing" — a claim nobody made. No line is written,
and `v_plan_offering_unit` exposes `has_cost_model` / `has_revenue_model` so a
missing side renders as "no cost" rather than as a confident 100% margin. "Zero"
and "not modelled" are opposite claims; the schema now has room to say which.

The forward-looking half of this is that the guess is *correctable and tracked*:
`v_event_contribution` puts each event's real contribution next to what the
model predicted. First reading, every completed event came in under model —
Come With 7-11 contributed **−$900** against a modelled **+$1,150**. A model
that is wrong and says so is worth having; a model that is wrong and confident
is not.

## Section 49 — Verify the verifier, especially when it agrees with you (2026-08-21)

Three checks lied during this session, each in a way that would have passed
unnoticed.

**The grant check.** A hand-written query counted anon grants of *any* privilege
type and reported the new planning objects as FAIL — and, in the same run, the
five canonical financial views as FAIL too. Those are known-good and verified
401 in two prior closes. The disagreement with established truth is what exposed
the check: the blanket-grant era left non-SELECT anon grants behind that were
never revoked, so only `privilege_type = 'SELECT'` means anything. `post_apply.sql`
already documents this in a comment. The lesson is not "read the comment" — it
is that **a check whose result contradicts something you already know to be true
is reporting on itself, not on the system.** Re-run with
`has_table_privilege()`, which is authoritative, before believing either answer.

**The syntax check.** This machine has no JS runtime at all — `node`, `deno`,
`bun`, `npx` all absent — so `node --check`, the loop CLAUDE.md documents, could
not run. The substitute (esprima via Python) failed on the *pre-edit* file at
`||=`, then `?.[`, then `catch {`, then top-level `await`: four ES2019–2022
constructs an ES2017 parser cannot see. Each failure looked exactly like a
syntax error in the new code. **The control run is the entire method.** Only
once the unmodified file parsed did a PASS on the patched file mean anything —
and a deliberately broken brace was then injected to confirm the checker still
caught real errors, because a checker that passes everything passes your bug too.

**The function grants.** §45 landed in `CLAUDE.md` mid-session, from another
machine, saying `revoke ... from anon` on a function is a silent no-op. 201 had
used the correct `from public, anon` form — but that was checked against prod
with `has_function_privilege()` rather than assumed from reading the SQL, and
the check found something else: 197's two trigger guards had been created with
no grants at all and so carried `PUBLIC EXECUTE`. Harmless in fact (invoker
trigger functions refuse a direct call), closed anyway in 202. Reading your own
migration proves what you *wrote*, never what the database *did*.

## Section 50 — A filtered view sent onward must say what it filtered out (2026-08-25)

"Email task list" on Calendar & Tasks sends the board's current view — the active
filters, in the order on screen. That was the ask, and it is the right default:
the list you are looking at is the list you mean.

But it creates a hazard the unfiltered version never had. A recipient cannot see
your filter chips. A mail containing four tasks, sent while "high priority ·
overdue only" was set, reads as *"there are four things outstanding"* — and the
reader has no way to tell it apart from a mail that genuinely contains
everything. The sender knows the difference for about ten seconds; the mail
outlives that, gets forwarded, and gets acted on.

**So the filter travels with the mail.** `taskFilterWords()` turns the active
filters into a sentence, which rides in three places: the subject line, the grey
scope line under the heading ("Filtered view — high priority · overdue only.
Sorted by due date (ascending)."), and an italic note giving the count as **N of
M**. An unfiltered send carries none of it, so the note's presence is itself
information.

This is the same shape as the silent-cap rule in §18 — a truncated list that does
not announce its truncation reads as a complete one — and the same shape as §28,
where a bulk edit applied to rows a filter had scrolled out of view. **Any time a
subset leaves the screen it was defined on, it has to carry its own definition
with it.** The board, the email and the export are three views of one list, and
only the board shows the chips.

Two smaller rules fell out of building it:

- **Do not offer a second control that can contradict the first.** The hub's mail
  had an "Include completed tasks" checkbox. Once the board grew a `done` status
  chip, that checkbox could disagree with the board — tick one, untick the other,
  and you send a list that does not match what you were looking at when you
  pressed send. It was deleted; the chip decides, and grouped mode derives from it.
- **Two boards describing the same filters must not describe them twice.** The
  hub and the calendar were one copy-paste away from two slightly different
  sentences for the same state. `taskFilterWords` / `taskScopeLine` /
  `taskFilterNote` are shared, and `calFilterWords` is a wrapper that passes
  `withEvent` — the hub has no event dropdown and must never claim one.

## Section 51 — The close was verifying five views that nothing actually checked (2026-08-25)

`CLAUDE.md` and `MERGE_ROUTINE.md` both open the close with the same instruction:
all five financial views must return anon **401** — `v_event_summary`,
`v_kpi_event_financials`, `v_kpi_parties`, `v_kpi_dance_infusion`,
`v_kpi_dashboard`. That check is the direct descendant of the 016/017 regression
and is the single most-repeated rule in the repo.

`scripts/check_anon_exposure.py` is the tool the same file says to use, and says
not to hand-roll. **It does not check any of the five.** Its output was read for
months as satisfying the instruction because it is long, it names dozens of
objects, it ends with "Nothing is exposed that should not be", and four of the
five have names that *look* like things in the list (`v_kpi_targets_current` is
in there; `v_kpi_dashboard` is not). Grepping its 54 lines for the five names
returns nothing.

Prod was fine — verified independently, all five 401. The invariant held. **The
check on it did not exist.** For as long as that was true, a real regression
would have produced exactly the same clean-looking close.

The failure is one step further out than §37's. There the check read a proxy for
the invariant (grants instead of the response body, an empty key instead of a
working one). Here the check simply did not cover the thing, and the *ritual*
was the proxy — running a script named `check_anon_exposure` felt like checking
anon exposure. **A checklist item is only as good as the assertion behind it; if
you cannot point at the line that would go red, the item is decoration.**

`scripts/check_financial_views.py` now names all five explicitly, reads a known-
public view first and refuses to continue unless the key actually works (§37),
and exits non-zero on any 200. Both scripts run at every close — the sweep for
breadth, this one for the five that are named in the rules.

## Section 52 — A secret cannot be read back, and the thing that looks like its value is a digest (2026-08-25)

Gear Watch's eBay source had never run. Keith added the credentials; the scanner
still said `NOT CONFIGURED`, because they had been saved under eBay's own field
labels — `App ID` and `Cert ID` — rather than the names the code reads. Fine so
far. What happened next cost two round trips and produced a confident, wrong
accusation.

The Supabase **Management API returns a SHA-256 digest in the `value` field of a
secret, not the secret.** Every secret reads back as 64 hex characters whatever
it holds. Read that way, `App ID` and `Cert ID` looked like "64 hex characters,
no hyphens, no `PRD` marker" — which is emphatically not the shape of an eBay
keyset. From that I concluded the values were wrong, told Keith so, copied those
digests into `EBAY_CLIENT_ID` / `EBAY_CLIENT_SECRET`, and tested **the digests**
against eBay's OAuth endpoint. eBay answered `401 invalid_client`, which read as
confirmation. It was nothing of the kind: I had authenticated with a hash of his
password and reported that his password was wrong.

Proving it took one line — set a secret to a URL known exactly, read it back,
and compare against `sha256(url)`. It matched.

**Rules that follow:**

- **A secret is write-only.** It can be written and then *exercised*; it can never
  be inspected. There is no rename, no copy, no "move this value to that name" —
  any of those require plaintext nobody has. Re-entering it is not a workaround,
  it is the only mechanism.
- **Never characterise a credential from a read.** Length, charset and prefix are
  all properties of the digest. The only legitimate test of a credential is to
  send it to the system that owns it and see what that system says.
- **When an inspection contradicts the user, distrust the inspection first.**
  Keith said twice that the values were correct. Both times the reply was a
  sharper description of the digest. He was right, the tool was lying, and the
  tie-breaker — "what does eBay say when we use the real value?" — was the one
  test not being run.

Same family as §49 and §37: the check measured a proxy for the thing. Here the
proxy was so faithful in shape (fixed-width hex, stable per value, different per
secret) that nothing about it looked like a placeholder.

*Applied correctly the same hour, for once:* the edge-function log query returned
zero rows for `ebay-account-deletion`, which would have proved eBay never called
it. Running the same query with no filter also returned zero — for functions
invoked minutes earlier. The log source was simply empty on this plan, so the
finding was reported as "cannot tell" rather than "eBay never called".

## Section 53 — A paid, blocking source must not share a button with free, instant ones (2026-08-25)

"Run scan now" on Gear Watch had **never once succeeded.** `gear_watch_runs` held
19 rows, all `cron`, zero `manual`. Reproduced before changing anything: HTTP
**546 at 151.3 seconds** — the edge runtime's 150s wall clock.

The cause was one button standing for four sources that are not comparable.
Reverb, Craigslist and eBay are API calls that finish in about six seconds
between them. Facebook is an Apify scrape via `run-sync-get-dataset-items`, which
**holds the connection open until the scrape completes** — tens of seconds each,
once per target, sequentially. Four of those cannot fit in 150s and never could.
Because the run row is written last, every press died before writing anything:
no error row, no log line, nothing but a toast that faded. The feature had a
failure mode with no evidence, which is why it survived from the day it shipped.

Three things it now does:

- **Split by cost and latency, not by category.** `manual` is the free three;
  `facebook` is its own button behind a confirm that names the price. Cron is
  unchanged. A source excluded by mode says which mode excluded it — it never
  reports zero.
- **Bound the blocking call.** Facebook runs against a 110s deadline with
  `AbortSignal.timeout` per scrape, leaving room to score and store, and refuses
  to start a scrape it cannot finish rather than burning the credit and the wall
  clock together.
- **Rotate, or the tail of the list is never searched.** Only two or three
  scrapes fit. Starting at target #1 every press meant the last targets would
  *never* be searched, however many times the button was pressed — a permanent
  blind spot that reports itself as a completed scan. Each run now starts where
  the last one stopped, and the status names the gear rather than a count:
  "searched AlphaTheta Wave 8, Pioneer XDJ-AZ, Pioneer CDJ-3000; **NOT searched
  KRK Rokit 5** — press again to continue where this left off." `PARTIAL` is its
  own state and the UI toasts it as a problem, not a success. §18 again: a
  subset that does not announce itself reads as the whole.

**And the reason eBay was dark had nothing to do with any of this.** eBay
disables a production keyset until the account has a working Marketplace Account
Deletion endpoint, and a disabled keyset answers `401 invalid_client` — byte-for-
byte what a wrong password returns. The keys were right the whole time. A new
`ebay-account-deletion` function (deployed `--no-verify-jwt`, since eBay calls it
unauthenticated) answers the challenge with
`sha256(challengeCode + verificationToken + endpoint)`; the endpoint in that hash
comes from a secret rather than `req.url`, because behind a proxy those differ
and the mismatch yields a valid-looking hash eBay silently rejects. With it
verified, eBay went from `NOT CONFIGURED` to `ok — 173 listing(s)`, and the
scan's reach went from 173 listings to 346.


---

## Section 54 — "Is it public?" is two flags in this schema, and one of them is date-scoped (2026-08-27)

`v_artist_gigs` (065) listed a gig on a public artist profile when the event was
`is_public = true` **or** `status = 'completed'`. The second half was a leak:
every completed event published its participant list by name, whether or not it
had ever been announced. Private bookings and anything deliberately left
unpublished went public the moment somebody marked it complete. Keith spotted it
from the page, not from the SQL.

The obvious fix was to drop the `completed` half and gate on `is_public` alone.
That is what migration **204** did — and the pre-apply check is the only reason
it did not stand. Counting the rows before and after showed gigs falling from
**60 to 24**, and the list of what vanished included **Dance Infusion #1 and
#2** — the flagship public shows, gone from every DI artist's page.

**`is_public` is not "this event faces the public". It is "this event is on the
upcoming-events feed".** 030's own column comment says so, and both consumers
(`v_public_events` 030, `v_public_events_hero` 064) also filter
`event_date >= current_date`. Nobody had ever set it on a past event because
doing so had no effect anywhere. The past-facing flag is a different one:
**`is_featured`**, which is what puts an event in Recent Rooms on the homepage
via `v_public_recap` (061/063/184).

**205 gates on `is_public OR is_featured`** — announced upcoming, or publicly
recapped. In Keith's words when asked which past events should count: *"everything
that is showing in recent rooms."*

Two things worth keeping:

- **Encode the rule, don't sync the flags.** The alternative was hand-flipping
  `is_public` on today's featured events. It would have produced the identical
  result this afternoon and then drifted silently: the next event featured in
  Recent Rooms would have been missing from its artists' profiles, with nothing
  on either screen to explain why.
- **A count before and after is a cheap way to be wrong out loud.** The migration
  read correctly, dry-ran clean, and would have been a quiet regression on nine
  public profiles. What caught it was asking how many rows this changes and which
  ones — before applying, not after. `supabase/checks/pre_apply.sql` exists for
  exactly this; a view whose whole job is a `where` clause deserves it most.

A side effect worth its own line: the four **Growth & Networking** events
(Elements, We Belong Here, Hulaween, JunXion) are festivals the team attended to
network, and they had been listed as **gigs** on artist profiles all along.
Carrying neither flag, they now correctly do not appear.

---

## Section 55 — Link the name that is printed, not the record it came from (2026-08-27)

Radio episodes now link their "Mixed by <name>" credit to that artist's public
profile, and each artist's profile lists the episodes back.

An episode has two things that look like the answer: `sc_playlists.mix_by`, free
text, the name actually rendered on the page; and `assigned_actor_id` (130), a
real foreign key to `actors`. The FK is the tempting one — it is typed, it
cannot go stale, it needs no matching.

**It is also the wrong one.** `assigned_actor_id` is whoever was given access to
*build* the episode. When a guest mixes an episode Keith set up, linking on the
FK renders "Mixed by \<guest\>" pointing at Keith's profile — a link that is
confidently, invisibly wrong. Matching on `mix_by` can only ever fail by not
finding anybody, which renders as plain text and tells no lies. The FK is the
fallback only when nothing is credited at all, at which point there is no name on
screen to link anyway.

The same reasoning settles the duplicate case: two public actors sharing a
display name resolve to **neither**. A 50% chance of pointing a fan at the wrong
person is not better than no link.

**One rule, used in both directions.** The same `creditedArtist()` decides which
profile an episode links to and which episodes a profile lists, so the two can
never disagree — an episode that links to an artist is exactly an episode that
artist's page lists back.

And the read stayed inside `get-station`. The reverse lookup wanted a list of
published episodes for an actor, which a small anon view over `sc_playlists`
would have served — but `sc_playlists` was anon-revoked in 103 precisely so that
public station reads go through the function, and a new view would have undone
that quietly. It is a `?artist=<id>` mode instead: published episodes only, and a
non-public actor gets the same empty answer as an unknown id, so the endpoint
never confirms that a private profile exists.


---

## Section 56 — A derived number that is right by coincidence is still not a measurement (2026-08-27)

Every surface showing an episode's length — homepage card, radio hub, episode
page, and the artist profile card added the same day — summed
`sc_playlist_tracks.duration_ms`. That is the total length of the SOURCE TRACKS,
and it had never been the runtime of the mix. Keith caught it from the profile
card: *"it shows the incorrect minutes."*

The fix was straightforward once looked for. `sc-connect`'s `mix_stats` action
already fetched the published mix's own track object from api.soundcloud.com to
read its play count, and was discarding `duration`. It now stores
`sc_playlists.mix_duration_ms` (206) and every surface reads that.

**The part worth writing down is what the numbers showed.**

| SHOW | 1 | 2 | 3 | 4 | 5 | 6 | 7 |
|---|---|---|---|---|---|---|---|
| real | 61 | 65 | 64 | 60 | 58 | 43 | 56 |
| summed | 86 | 98 | 65 | 60 | 59 | 43 | 109 |

Four of seven were within a minute. **That is why it survived this long.**
Anybody sanity-checking the hub would have looked at SHOW 3, 4, 5 or 6, seen a
plausible hour, and moved on. The wrongness only shows on the episodes whose
tracks came from SoundCloud at full length, where a DJ set's cutting and
overlapping makes the sum over-report by nearly double.

And the near-misses are not the calculation partly working. Those four are
Beatport/Rekordbox episodes whose stored track lengths are **preview clips** —
averaging 1.8 minutes, as short as 40 seconds. They land near an hour because the
clips are short and there are roughly as many of them as an hour needs. Two
unrelated errors cancelling is not a measurement; it is a coincidence that will
stop holding the moment an episode mixes both sources.

I got this wrong in the first commit, in the confident direction: I wrote that
SHOW 6's "43 min" was an hour-long mix under-reported by a third, reasoning from
the preview-clip durations without having the real one to check against. The
backfill produced 43 minutes. **The claim was written into a migration comment, a
column comment on prod and two edge functions before the number existed to test
it against** — and had the backfill not run in the same session, it would have
sat there as the durable explanation of a bug it described backwards.

Two rules out of it:

- **When replacing a computed value with a measured one, print both, per row,
  before writing down why the old one was wrong.** The diff is the evidence, and
  it costs one query.
- **"Close on most rows" is not partial correctness for a derived quantity.**
  Either the derivation models the thing or it does not. Ask which rows it is
  wrong on and why *those*; if the answer is "the ones where the inputs happen to
  be shaped differently", the agreement everywhere else is luck. Same family as
  §26 (a placeholder that reaches a computation becomes invented evidence) and
  §23 (never render a blank as zero): a number on screen is a claim, and it
  carries no marking to say it was a guess.

---

## Section 57 — Prove the column is read, not just that nothing broke (2026-08-27)

Migration 203 added `quantity` to `plan_offering_lines` so a pricing line could
say "100 tickets at $25" instead of "$2,500". `quantity` defaults to 1, so the
whole change is meant to be **inert**: every existing line must compute exactly
what it computed before.

The obvious check is a before/after comparison, and it was done properly — a
single fingerprint over every number the two planning views can produce
(`v_plan_offering_unit`, `v_plan_monthly`, `v_event_contribution`, and the lines
themselves), captured against prod, then recomputed inside the dry-run
transaction. Identical, all four.

**And it would have been identical if the views had ignored `quantity`
completely.** That is the trap. "Nothing changed" is exactly what a column
nobody reads looks like, and it is also exactly what a correct migration looks
like — the same evidence supports both, so on its own it distinguishes nothing.
An inertness check can only ever tell you the change is *harmless*; it cannot
tell you the change is *there*.

So the dry run also doubled the quantity on one `per_unit` cost line and asserted
the offering's cost per unit rose by exactly that line's amount. It did
($6,557 → $13,114). Only then did the fingerprint mean what it appeared to mean:
not "nothing happened", but "the column is wired in and reads as 1 today".

A third run inserted a `pct_revenue` line with `quantity = 2` and required it to
FAIL, because a percentage has no count and the constraint pinning it to 1 is
load-bearing rather than decorative. It failed with `23514`, as intended.

**The shape of the lesson.** §49 said verify the verifier when it agrees with
you. This is its sibling: when an expected result is "no change", a passing check
is indistinguishable from a check pointed at nothing. Pair every inertness proof
with a deliberate perturbation that MUST move the number, and a deliberate
violation that MUST be refused. Three runs, not one.

**Two other things fell out of the same session, both of them checks lying:**

- **The dry run caught a schema fact reading the repo could not.** 203 rebuilt
  `v_plan_offering_unit` from the definition in 198 — but 199 had quietly
  replaced that view with two extra columns (`has_revenue_model`,
  `has_cost_model`). `create or replace view` refuses to drop columns, so the
  apply would have failed. Reading your own migration history tells you what was
  *written*; only prod tells you what the database *is* (§45 again, from the
  other direction).

- **An RLS negative control erased its own evidence.** The probe checked that
  `anon` could not insert a pricing line by attempting the insert inside a
  plpgsql `BEGIN … EXCEPTION` block and raising `'PROBLEM: anon inserted'` if it
  succeeded. That block is a **subtransaction** — the raise rolls back the very
  insert it is reporting, so the follow-up count finds nothing and the probe
  passes whatever the database does. Record outcomes in a variable and return
  them as rows; never `raise` to report a failure you are trying to observe.
  (The first run also leaked the admin's JWT claims into the anon block, because
  `set_config(..., true)` is transaction-local, not block-local: `auth.uid()`
  still returned Keith, `is_admin()` still passed, and the "anon" test was the
  admin test wearing a different role name. Clear the claims before switching
  role, or you are testing nothing.)

---

## Section 58 — A sweep that walks a hand-written list is a list, not a sweep (2026-08-31)

`scripts/check_anon_exposure.py` was written to answer one question: is anything
readable by the public that should not be? It ends with the line **"Nothing is
exposed that should not be."** and a zero exit code, and it has been run at the
close of most sessions since it was written.

Line 38 of that file said:

> The ones worth naming explicitly, so a failure reads as a sentence rather than
> a table name. **Everything else discovered from the schema is checked too.**

The second sentence was not true. There is no schema query anywhere in the file.
`main()` iterates `MUST_BE_EMPTY`, then iterates `PUBLIC_OK`, and stops. An object
in neither list is **never requested at all** — no row is printed for it, and the
closing "Nothing is exposed" says nothing whatsoever about it.

This surfaced when migration 207 added two tables and three views and a full run
came back clean without ever mentioning them. It is the identical failure to the
five financial views in §51, in a different file: a check whose *output* was read
as covering something its *code* never touched. §51 caught it in what the script
omitted; this is the same trap one level up, in a comment that stated the
opposite of the code directly above it.

Two things were wrong and both are now fixed. The comment says, in capitals, that
the two lists **are** the whole sweep and that every new table and view must be
added to one of them in the same migration that creates it. And the 207 objects
are named: `link_pages`, `link_items` and `v_link_click_stats` under
`MUST_BE_EMPTY`, `v_public_link_pages` and `v_public_link_items` under
`PUBLIC_OK`.

The general rule, now stated three times in this document under three different
disguises: **a green check proves something about the objects it names, and
nothing at all about the objects it does not.** When a check reports confidently,
grep its output for the thing you actually care about before believing it. If the
name is not there, the check did not run — however clean the summary line looks.

An honest comment would have made this visible years earlier than an audit did.
A comment that describes behaviour the code does not have is worse than no
comment: it is a claim, read as evidence, that nobody re-derives.

---

## Section 59 — A preview that is not the page is not evidence (2026-08-31)

The links-page editor needed a live preview: change a colour, drag a row, see it.
The obvious build is a small renderer inside `dashboard.html` that draws
approximately what `links.html` draws. That was rejected, and the reason is
already written down elsewhere in this repo at some cost.

The planner implements its forecast maths **twice** — in SQL (`v_plan_monthly`)
and in JS (`planModelMonth`) — because a lever that needs a round trip before it
shows a number is a form, not a lever. That was the right call there, and it is
paid for with a standing rule in CLAUDE.md: *if you change one, change the other,
or the number you type against stops matching the number you reload into.* A rule
like that is a permanent tax, and it is only worth paying when there is no way to
have one implementation.

Here there was a way. `links.html` accepts `?preview=1`; in that mode it does not
touch the database and does not load the beacon, it waits for a same-origin
`postMessage` carrying `{page, items}` and renders that through the exact code
path a visitor gets. The dashboard embeds it in an iframe and posts the unsaved
form state on every keystroke. One renderer. The preview cannot drift from the
page, because it **is** the page — a layout change is visible in the editor
without anybody remembering to mirror it.

Two details that make it honest rather than merely convenient:

- **The preview filters like the public view does.** Inactive rows and rows
  outside their `starts_at` / `ends_at` window are dropped before posting, because
  those are exactly what `v_public_link_items` removes. A preview that shows more
  than the visitor will see flatters the page, which is the one thing a preview
  must never do.
- **The icon list is read out of the iframe** (`CW_LINK_ICONS`, same origin)
  rather than copied into the editor. If the renderer learns a new glyph the
  editor offers it, with nothing to keep in step. Where the read fails, the icon
  field stays free text and still works — the suggestions were only ever a
  convenience, so their absence degrades rather than breaks.

The general shape: **when a second surface has to show what a first surface
produces, embedding the first one costs less than reimplementing it — and unlike
a reimplementation, it cannot be wrong.** Reach for the duplicate only when the
two surfaces genuinely cannot share a runtime, as SQL and the browser cannot.

---

## Section 60 — Prefer the foreign key, but not when almost nothing has one (2026-09-01)

Auto-assigning the DJ to the radio week's production tasks looked like a
one-liner: `sc_playlists.assigned_actor_id` is a real FK to `actors`, and
`task_assignments` already takes an `actor_id`. Join them and ship.

Counting first is what stopped that. On prod, `assigned_actor_id` is set on
**one** of ten stations. `mix_by` — free text, the DJ's name — is set on **nine**.
The column with referential integrity is the one nobody fills in; the column that
is actually maintained is the one holding a string. A feature built only on the FK
would have done nothing on nine episodes out of ten, including the one currently
being built, and would have looked like a bug rather than like missing data.

So the resolution order is: **`assigned_actor_id` when set** — it is explicit and
unambiguous — then `mix_by` matched by name. All four names in use today
(`Berky`, `KRNeY`, `Henry`, `32LVS`) resolve to exactly one live actor, so the
fallback is what makes the feature work at all.

Note this is the mirror image of §55, not a contradiction of it. There, an episode
credit must link on the **printed name** (`mix_by`) and never on
`assigned_actor_id`, because the FK records who was given access to *build* the
episode and rendering it as the credit points a visitor at the wrong artist. Here
the question is who should *do the work*, and the FK — when it is set — is exactly
the right answer. Same two columns, opposite precedence, because the question is
different. Anyone "tidying" one of these to match the other will break the other.

The guard is the same in both places, and it is the part that must not be dropped:
**zero matches and two matches both assign nobody, and say why.** A task on the
wrong person's board is worse than a task on nobody's — and worse here than in
§55, because `tasks` carries an "Actors can read assigned tasks" policy, so
assigning does not merely label a row, it *shows that row to that person*. A bad
name match is an unintended disclosure, not just a wrong label.

Two smaller things the same change is careful about. Which steps count as "the
DJ's" is a **default, not a decision** — every row is a ticked-or-unticked
checkbox in the confirm modal, showing the name it will land on, so the split is
visible before anything is written rather than encoded invisibly in a constant.
And the returned rows are mapped back to steps **by title, not by position**:
assuming an insert returns in payload order is exactly the sort of assumption that
fails silently and puts the wrong task on someone's board.

---

## Section 61 — A missing input is not a zero, and a zero is not always a measurement (2026-09-01)

The Buzz score ranks NYC artists for radio. It blended three inputs — RSVP demand
(0.40), follower reach (0.35), catalogue size (0.15) — each scaled against the
current pool's maximum, plus flat bonuses. Asked to add top-track plays, the
honest answer was that the plays were the smallest of four problems, and every one
of them was invisible in the output.

**1. The heaviest input was scoring a ticketing platform, not an artist.** RA
publishes an attending count on all 941 of its future events. DICE publishes it on
none of its 263, Ticketmaster on none of its 48. `Number(e.attending) || 0` turned
that absence into a zero, so an artist whose shows happen to be sold through DICE
lost 40% of their score for a fact about the vendor. Galantis scored **47**. Icona
Pop, 45. Both are now in the top four. The score was not measuring buzz; it was
measuring who sells through Resident Advisor.

**2. Scaling against the pool maximum makes the number incomparable with itself.**
Every component was `100 * log1p(x) / max(log1p(x))` across the current list, so an
artist's score moved when somebody *else* was scanned or a bigger name appeared on
a lineup. "72 last week, 68 now" said nothing about the artist. It also compressed
everything: the old scores ran p25 28 to p90 59 and **nobody ever exceeded 81**,
because the weights summed to 0.90 and the last ten points needed an RA editorial
pick. Fixed anchors — lo scores 0, hi scores 100, log-spaced, chosen off the real
prod spread — make the number mean the same thing every week, for the same reason
`v_kpi_prior` refuses to compare a metric against its own latest reading (§20).

**3. A failed scan looked exactly like an artist with no music.** 191 cache rows
have `ok = false`. The dashboard was not even selecting `ok`, so a scan that failed
contributed `0 songs, 0 followers` and scored as fact.

The fix for all three is the same shape, and it is the general lesson: **an input
that could not be measured is dropped from the weighted average and shrinks the
DENOMINATOR, instead of entering the numerator as a zero.** What is left is a score
over what was actually knowable, with the coverage shown next to it — 100% for
710 artists, 70% for 381, 55% for 316. 27 artists have nothing measurable at all
and are now shown as "—", because ranking them 0 would place them below artists we
know to be small, which is a claim the data does not support (§26 again).

**Then the part that nearly shipped wrong.** Having decided a successful scan makes
plays "known", zero uploads made plays a known zero. That is defensible — until you
look at who it demotes. **Ben UFO**: 109,333 followers, 2,010 RSVPs, no original
uploads, scored **56**. Craig Richards, Joseph Capriati, Jyoty all the same. 393
scanned artists have no tracks. These are selector DJs who play other people's
records, and they are precisely who a radio show wants to book.

The error was treating one fact as two independent measurements. **The plays of a
catalogue that does not exist are not zero, they are undefined.** Catalogue size
already records "uploads nothing" — counting it again as "nothing gets played"
punishes the same fact twice. Gating plays on having at least one track puts Ben UFO
at **76**, which is obviously right. So: `catalog = 0` is a real measurement,
`plays` on an empty catalogue is not, and the two live one line apart.

The distinction is not "is the number zero" but **"did anybody look, and was there
anything there to look at"**. Three different absences — the platform never
publishes it, the scan failed, there is nothing to measure — all arrive as `0` in
JavaScript and must not all be scored as one.

---

## Section 62 — A filter is a claim about the world, and this one was three claims short (2026-09-02)

"When I isolate Refuge and Industry City I only see one artist." Refuge had two
dozen artists on its bills. Three separate defects stacked to produce that one,
and none of them announced itself.

**1. The venue dimension is free text from three feeds, and it is not consistent.**
The artist pool held `'Refuge'`, `'REFUGE'` and `'REFUGE '` — three distinct
strings, the last differing only by a trailing space (hex `…474520`). The dropdown
listed all three; two rendered identically. They held 23, 1 and 1 artists. Picking
either look-alike is exactly how a busy room shows one name. The same fragmentation
hit Alphaville/ALPHAVILLE, Drom/DROM, H0l0/H0L0, public records/Public Records and
`'Dead Letter No. 9'`/`'Dead Letter No.9'` — **155 stored strings for 149 real
rooms**. Group on a canonical key (case, punctuation and whitespace folded); show
the most common spelling. A `Set` of raw strings deduplicates nothing when the
strings disagree about capitalisation.

**2. Each artist was pinned to ONE show, so a venue filter could only ever see the
artists whose FIRST show in the window happened to be there.** `raWindowPool()`
re-points every artist at their soonest show and stores a single `next_venue`;
`raRadioList()` then compared `a.next_venue === venue`. An artist playing Nowadays
on the 5th and Refuge on the 20th was a Nowadays artist, and Refuge never showed
them. Measured across the window: Bossa Nova had 82 artists on its bills and the
filter offered 62; Dead Letter No.9, 29 and 4; Signal, 59 and 41. In total
**1,228 of 1,499 artist-venue pairs were reachable** — the filter was quietly
answering a different question than the one being asked.

A one-row-per-entity projection is fine for "when do they next play". It is wrong
the moment it backs a filter over a dimension the entity has *many* of. The clue is
that the field is singular (`next_venue`) while the question is plural.

**3. `Producers only` is on by default and was removing a third of the room in
silence** — Industry City 38 → 23, Refuge 24 → 19. The filter is wanted; its
silence was not. It now reports what it hid, the same rule as any other cap (§18):
a number with no note reads as "that is all there is".

**And the ceiling nobody could see.** 35% of future RA events and 61% of DICE ones
carry **no lineup at all**; Industry City had 9 shows and 3 lineups. No filter can
show artists that were never pulled, so isolating a room now states its own
coverage — "9 shows in this window, 3 with a lineup" — because otherwise the
filter is blamed for a gap that lives upstream in the pull.

The general lesson is the one that keeps recurring in this repo under new costumes:
**an empty result is a claim, and it is usually the least likely of several.**
Before trusting "there is only one artist here", check whether the key matched,
whether the projection could represent the answer, whether a default filter ate it,
and whether the source data was ever collected. Here all four were wrong at once,
and each alone would have looked like a quiet, plausible truth.

---

## Section 63 — Two mechanisms, because no single threshold separates them (2026-09-02)

Asked to auto-match misspelled venue names to one canonical room, the tempting
build is one similarity score and a cutoff. The data refuses it. On prod:

    randall s island   <->  randalls island        0.97   same room
    hotel 50 bowery    <->  hotel 50 bowery ny     0.91   same room
    green room         <->  green room 42          0.87   DIFFERENT venues
    314 scholes        <->  314 scholes st         0.88   same room
    brooklyn army terminal <-> … pier 4            0.86   different spaces

There is no cutoff that keeps the first four and rejects the third. A score is a
measure of *string* similarity and the question is about *places*, so similarity
can raise the question but must never answer it.

So the feature is **two mechanisms with different authority**:

**Deterministic folds apply automatically, with no review.** `normalize_venue_name()`
folds accents, case, `&`/`and`, punctuation and whitespace. Two names equal after
that are the same room by construction — there is no judgement in it, so asking a
human to confirm it would be theatre. This alone merged `'Refuge'`/`'REFUGE'`/
`'REFUGE '`, `'Crossroads Cafe'`/`'Crossroads Café'`, `'telos.haus'`/`'Telos Haus'`,
`'Dead Letter No. 9'`/`'No.9'`, five duplicate rows inside the `venues` table
itself (including `'Acoustik Garden Lounge'` entered twice), and linked **2,745 of
3,217 historical events** on the spot.

**Fuzzy similarity only ever suggests.** It fills a review queue ordered by how
many events each spelling holds, shows the closest room with its score, and waits.
A wrong merge here silently rewrites history — which is the exact thing the
feature exists to protect — so the cost of a bad automatic decision is far higher
than the cost of a click.

**What is deliberately NOT folded is as important as what is.** A leading "The"
and the feeds' "TBA - " prefix are both plausible rules, and neither appears as a
real collision in the data today. A fold invented ahead of evidence is
indistinguishable from a bug: it merges rooms that differ and leaves nothing
behind to show it happened. They stay suggestions.

**Keep the raw string; add a resolved id.** `ra_events.venue_name` still holds
exactly what the feed sent, and `venue_id` is the room it resolves to. Normalising
in place would have destroyed the only record of what the source actually said,
and left no way to re-derive a ruling that turns out wrong. The alias table is the
same idea: every judgement is a row, so it can be read, changed, or disagreed with
later. "Not a venue" (`status = 'ignored'`) is a stored decision too — otherwise
`TBA` and `listen` climb back to the top of the queue every week and the queue
teaches you to ignore it.

**The alias and the back-link must happen together.** `link_venue_alias()` writes
the alias *and* re-points every historical event with that spelling, in one
transaction. As two client calls it eventually fails halfway and leaves a venue
with a correct alias and 34 events still pointing at nothing — a state nobody
would think to look for.

---

## Section 64 — A new column has to be taught to every layer that already exists (2026-09-02)

`link_items.emphasis` is one nullable-with-default column. Adding it took three
migrations' worth of places, and two of them were missed on the first pass — both
in ways that fail silently rather than loudly.

**The view.** 209 added the column and set it on prod. `links.html` reads
`v_public_link_items`, which selects an explicit column list, so the flag was set
and *invisible*. A column the only consumer cannot see is the same as no column,
and nothing errors — the page just renders as though every link were normal. Fixed
in 210 as its own migration: 209 was already applied and its sha recorded, and
rewriting an applied file is precisely the drift the apply discipline exists to
prevent.

**The writer.** `saveLinks()` upserts an explicit field list. A column absent from
that list is not "left alone" — the upsert writes the row without it and Postgres
supplies the DEFAULT, so **the first time Keith pressed Save, every promotion
would have silently reverted to 'normal'.** He would have reported it as "the big
icons keep turning off", days later, with no error anywhere to point at.

**The type.** The editor renders emphasis as a checkbox, but the schema holds an
enum. `el.checked` sends `true`, which fails a check constraint at save time with a
raw Postgres error in a toast. Caught by reading the handler, not by running it.

The general rule: **a new column is not one change, it is one change per layer
that enumerates columns.** In this repo that means the table, every view that
projects it, every `select('a,b,c')` in the dashboard, every upsert field list, and
any UI control whose widget type differs from the stored type. Grep for the
neighbouring column's name — `is_active` here — and visit every hit. An
`insert`/`upsert` with an explicit list is the dangerous one, because omitting a
column there does not preserve it; it resets it, quietly, on the next save.

---

## Section 65 — Three sources of the same KIND is one source (2026-09-02)

> **Partly superseded by §66 (2026-09-10).** The general rule below stands.
> The MEASUREMENT does not: "all 9 came from RA, DICE contributed nobody" was an
> artifact of a pagination bug in `pull-dice`, not a fact about DICE. Claptone,
> named below as watched-and-invisible, was listed on DICE the whole time.

Lane 8 plays NYC in late September and the tool has never heard of him: no artist
row, no lineup entry, no event title. The instinct is "add another feed". The
instinct is wrong, and the reason is worth keeping.

RA, DICE and Ticketmaster are all **ticketing marketplaces**. They differ in
catalogue, not in kind. An artist who sells direct — their own site, their own
label's platform, or a promoter on AXS / Tixr / Shotgun / Eventbrite / See — never
enters ANY of them, so adding a fourth marketplace does not close the gap, it
narrows one slice of it and leaves the shape of the hole exactly as it was.

The measurement that settles it: of the **23 artists on Keith's own watchlist,
only 9 had any upcoming NYC record at all — and all 9 came from RA.** DICE and
Ticketmaster, two of the three integrations, contributed **nobody** he is actually
watching. In the default four-week window it is 5 of 23. Charlotte de Witte,
Artbat, Kaytranada, Adriatique, Claptone and Damian Lazarus are all watched and
all invisible.

There are two genuinely different kinds of source, and the tool only had one:

* **Marketplace-first** — ask "what is on sale in this city". Complete for
  whoever sells there, blind to everyone else, and no number of them adds up to
  coverage.
* **Artist-first** — ask "where is this artist playing". Bandsintown and Songkick
  index the artist's own posted dates, so they see a show regardless of who sells
  the ticket. That is the shape that matches the watchlist, which is already a
  list of artists rather than a list of rooms.

What shipped now is the substrate rather than the integration: a show can be
entered **by hand** as a normal `ra_events` row with `source='manual'`, so it
flows through the window, the venue filter, the artist pool and buzz with no
special cases — and every puller scopes its delete by source, so a refresh can
never wipe it. `attending` stays **null**, not 0, because we have no RSVP number
and a zero would be read as "nobody is going" (§61).

And the gap now reports itself. The watchlist used to be a list of names that
never answered back; it now says "5 of 23 have a show in this window" and will
name the other 18. **A blind spot that is counted stops being a blind spot** — it
becomes a work queue, and the fix for each row is one click away.

The general rule: when adding a source, ask what KIND it is. If it answers the
same question the existing ones answer, it buys catalogue. Only a source that asks
a different question buys coverage.

---

## Section 66 — An unpaged read is a query with an undeclared cap (2026-09-10)

Keith asked why the Lane 8 show at Brooklyn Storehouse was not captured
automatically. The answer given was "the event carries no genre tag, so the tag
sweep never sees it", and a fix was proposed on top of it: scan the untagged
shows and classify which are electronic.

Both were wrong, and the second would have been expensive and permanent.

The event carries **`music:dj`**, one of the fifteen tags `pull-dice` already
asks for. Nothing was wrong with the event, the tag, or the tag list. What was
wrong is that `unified_search` is **paged** — every response carries a
`next_page_cursor`, sent back as `cursor` — and the puller read page one and
stopped:

```
music:dj   page 1   94 events   Sep 4 – Sep 19
           page 2   98 events   Sep 19 – Oct 2   <- the Lane 8 show
           page 3   97 events   Oct 2 – Oct 24
           page 4   90 events   Oct 24 – Jan 30
```

Page one reached sixteen days out. The show was seventeen days out. Paged, the
full fifteen-tag sweep goes **343 → 829 events for six extra HTTP calls**, and
every watchlisted artist's NYC DICE event becomes reachable by tag.

This is the same shape as the PostgREST `max_rows` rule already in CLAUDE.md: a
read with no explicit range is a read with a cap you did not choose, and it never
announces itself. It answers confidently and truncates in silence. The tell was
in the data all along — DICE rows stopped at Sep 29 while RA ran to Nov 29 — and
it got read as "DICE does not list far ahead" rather than "we are not asking for
the rest".

Two second-order lessons:

**Fixing half of it moves the blind spot rather than removing it.** Paging took
the 42-day candidate pool from 277 to 555; the Lane 8 show landed at position
319, and `maxDetail` defaulted to 240. The cap had to rise in the same change or
the show would still have been dropped, just at a different gate. When you widen
an input, re-check every cap downstream of it in the same edit.

**Do not build a classifier to solve a bug.** The proposed genre-scan would have
added a machine that guesses at something the source already states, and it would
have run forever looking reasonable while the actual defect sat one line away.
Before inventing a judgement, confirm the data really is missing.

---

## Section 67 — Confirm a name, never derive one (2026-09-10)

62% of future DICE events and 35% of RA ones arrive with an **empty `lineup`**.
The show is stored and linked to nobody, so it is invisible to the artist pool,
the watchlist coverage strip and buzz. Claptone's Oct 3 show was captured
correctly and still reported him as having no upcoming NYC date.

The obvious fix is to parse the artist out of the title. Measured over all 586
lineup-less events, that is a bad idea: most titles are party names — *CTRL ALT
DLT*, *FULLSOME*, *Julie's Top 5 UK Music Party*, *WOW NYFW x SAFE - City of
Stars*. Deriving artists from those fills `ra_artists` with invented evidence,
which is §26 again.

Matching titles against the whole 3,349-name artist pool was measured too, and is
just as bad the other way: it links *Stone Street Oktoberfest* to an artist called
Stone (five times), *Alec Monopoly at the NYSC Summer Club* to Alec, and drags in
"Dreams", "Cosmo" and "Special Guest".

**So the rule is inverted: never DERIVE a name from a title, only CONFIRM one we
already track** — the watchlist, our partners, or anyone whose track has been on a
station. Exactly what the Bandsintown genre policy already said: the answer is
guaranteed by *who we ask about*, not by parsing the response. Over the same
corpus this fires twelve times, all twelve correct. Low recall on purpose — the
goal is not to reconstruct 586 lineups, it is that a show by someone we care about
cannot go unlinked.

Two guards, both found by dry-running against real data rather than by reasoning
about it:

* **A single-word name needs a boundary.** "Blanco" is a tracked artist and also
  the second half of *Gianni Blanco*, who is somebody else. Word-boundary matching
  does not catch that; punctuation is the only signal, and plain normalising
  destroys it. Titles are normalised **segment by segment** with the separators
  kept as markers, and a one-word name must start a segment or follow a joining
  word.
* **A colon only separates when a space follows it.** Adding the guard above
  initially split on every colon, which cut **BLOND:ISH** in half and lost them.
  `presents: Westend` is a boundary; `BLOND:ISH` is a name.

And it belongs in a **trigger, not a puller**: two of the twelve hits are RA. In
`pull-dice` it would have fixed a third of the problem and then needed copying
into two more pullers — three copies of one rule, drifting. It sits beside
`ra_events_resolve_venue`: one implementation, every source, surviving the
delete-and-reinsert every pull performs.

---

## Section 68 — The singular field cannot answer the plural question (again) (2026-09-10)

§62 says: *"`next_venue` is ONE show. Never filter a venue on it. The tell is a
singular field backing a plural question."* One field along, the same trap got
walked into while building the radio show-chip lookup, which read
`ra_artists.next_event_date`.

Kim Anh's row said **2026-09-06 at Gabriela**, which had already happened. The
lookup correctly rejected the past date, found nothing else on the row, and
cleared her chip with "no upcoming NYC date for anyone credited". False: she had
**four** upcoming NYC shows — Nowadays on the 12th, BASEMENT on the 19th,
Knockdown on the 25th, Paragon on Oct 9 — all sitting in `ra_events.lineup`.

Keith caught it, because he remembered pulling that artist out of the tool
himself. The scale, once measured: **183 artists carry a wrong `next_event_date`
while genuinely having an upcoming NYC show** — 169 already in the past, 6 null, 8
pointing later than their real next date. `next_event_date` is a denormalised
convenience that only refreshes when a pull happens to touch that artist; it rots
on its own as dates pass.

`ra_events.lineup` is the index. Anything asking "when do they next play" reads
that. The rule from §62 is restated because stating it once was not enough: **a
denormalised singular field is a cache, and a cache with no invalidation is a
guess.** Every consumer still on `next_event_date` — the artist pool, Best Nights,
the watchlist strip — is reading the same rotten number, and that is *not* fixed
yet. It is the top item in Parked / next.

---

## Section 69 — An importer that can only match exactly cannot see a settlement (2026-09-28)

`ingest-finance` asked one question of every incoming payment: *is there a row
with this exact date and this exact amount?* If not, insert. That rule was
written for a true-up between two ledgers holding the same charges on the same
days, and it worked for that. It is blind to the thing Come With actually does.

A cost is incurred at the gig and paid weeks later. Henry $150 and Berky $100
were booked against the 2026-08-16 event and paid through PayPal on 2026-09-08.
Same-date adopt could not see the August rows, so it inserted its own — **$250 of
contractor cost counted twice, in two different months**, for eleven days before
anyone looked.

The same blindness in the other direction: a $357.39 Stripe payout was the NET of
a $361.00 production fee already on these books, less a $3.61 platform fee.
Recorded as new money it double-counted the revenue while the *cash* number still
looked right — which is why it survived a reconciliation that tied to the penny.

**A payment is not a fact about a day and an amount. It is an event that
discharges an obligation, and the obligation has its own date.** So the importer
now walks an ordered hierarchy — identity, settle an open payable, same-day adopt,
settle within 90 days, insert — and takes the first step that fits. Settlement
writes `settled_at` and leaves `date` alone: Jennifer sends the date the cash
moved, this database wants the date the cost was incurred (§177's accrual), and
clobbering it would drag every settled cost into the month it was paid.

The corollary matters as much as the rule. **Where two rows could be the answer,
it refuses to choose.** A guess here is silent, lands in the P&L, and is only
findable by noticing a total look wrong. `ingest_queue` exists so the importer has
somewhere to put a question instead of an answer, and the first real run put 27
items in it — 26 historical duplicates the old exact-match rule had let through
($905.71, a constant 1.0664 FX ratio giving them away) and one genuine ambiguity.

An empty queue is the normal state. A queue with something in it is the system
working, not failing.

---

## Section 70 — A ledger keyed on a number silently overwrites (2026-09-28)

`public.applied_migrations` is keyed on `version` alone, and `db.py` upserts
(`on conflict (version) do update set filename = excluded.filename`). Two
migrations numbered 207 are therefore not a conflict — they are a **replacement**,
with no error, no warning, and no trace of what was there before.

It happened here. A migration was written as `207_ingest_settlement.sql` against a
local `master` that was 22 commits stale, where `ls supabase/migrations/ | tail`
honestly showed 206 as the highest. `origin/master` already had 207–211. Applying
it overwrote the ledger row for `207_link_pages.sql`; prod then claimed 207 was a
different file, applied on a different day.

The schema was never damaged — `link_pages`, `v_public_link_pages` and
`v_link_click_stats` were all still present, so that migration really had run.
**Only the bookkeeping lied, which is the harder failure to notice**, because
nothing breaks and every object you look for is there.

Two things follow. **Checking the local directory is not checking** — only
`git fetch` then `git ls-tree -r --name-only origin/master supabase/migrations/`
is; MERGE_ROUTINE step 0 says "pull before you pick a number" and this is the
whole reason. And **the repair is a record, not a schema change**: restore the
clobbered row with its real `sha256` (`git show origin/master:<path>` and hash
it), state the inferred `applied_at` in the `note` column rather than pretending
to know it, renumber the new file, and write the collision into that file's header
so the next reader is told rather than left to infer.

A `version`-keyed upsert would be safer as a composite key on `(version,
sha256)` — a genuine re-run of the same file would still collapse, while two
different files would collide loudly instead of silently. Not changed here;
noted as the fix if this recurs.

## Section 71 — A webhook that echoes your own record breaks every single-row lookup (2026-09-30)

Campaign stats showed **164 sent for an 82-person send**, and the 8/13 campaign
showed **11 delivered of 87**. Both came from one cause. At some point after June the
Resend webhook began forwarding `email.sent`, and `resend-webhook` stored it as a
second `sent` row beside the one `send-campaign` already writes.

The doubled count was the visible symptom. The worse one was silent: the webhook
attributes every later event by looking up the `sent` row with `.maybeSingle()`, and
two rows make that call **error**, so every `delivered` / `opened` / `clicked` event
after the duplicate landed with `campaign_id = null`. 267 events were orphaned — the
data was all there, attached to nothing.

Two rules. **Do not store an external event that restates a record you already
write** — the webhook now ignores `email.sent`. And **an attribution lookup must
tolerate a duplicate** — `.order().limit(1)` before `.maybeSingle()`, because
"exactly one" is an assumption about someone else's system. Repaired by migration 213
(re-attribute through `resend_event_id`, drop the 169 shadowing rows); our own rows
were told apart by `metadata` (`{}` vs Resend's payload, which carries `created_at`).
Stats now count `sent` by unique recipient like every other card.

## Section 72 — A blocked source reached a delete (2026-09-30)

§24 says a blocked source must be reported as blocked. `pull-dice` reported it — as
**`OK`, 0 saved**, after deleting every upcoming DICE show. DICE began answering 403;
`search()` treated a non-200 as "no more pages" and broke out quietly; zero candidates
reached the bounded delete; the delete ran; the upsert had nothing to write.

The general rule is sharper than §24: **a puller that deletes-then-inserts must prove
the source answered before it deletes.** `pull-dice` now returns 502 and deletes
nothing unless at least one search page and one detail call succeeded, and the
Refresh lists DICE under failed. The same session found `pull-ra-market` returning a
bare "Could not save events." with the real error swallowed, and an unchecked delete
before it — both now surface the message.

## Section 73 — When the edge is blocked, the database can be the transport (2026-09-30)

DICE now requires an `X-Api-Timestamp` header (found by reading dice.fm's own
bundle, `eventListHeaders()`), and with it the API answers from a desktop. From the
**Supabase edge runtime** it still 403s with byte-identical headers; from **pg_net in
the database** it answers 200. Cloudflare is judging the caller, not the request.

So `pull-dice` keeps its logic and moves only its HTTP: `dice_fetch_enqueue()` queues
calls, `dice_fetch_collect()` reads them back (214). Both are security definer, fixed
to one host and two paths, EXECUTE service_role only — outbound HTTP as the database
must be fenced like a credential. It is faster than before (639 shows in 36s, 50 detail
calls per round trip), so the 600 detail cap came off.

The trap: **pg_net's worker waits on its in-flight batch.** Invoking `pull-dice` itself
through `net.http_post` parks the worker on that call, so the function's own DICE
requests queue behind the request that is waiting for them, and it times out. Call it
over plain HTTP. Found by doing exactly that in the first test.

## Section 74 — A puller must not send a column it has no value for (2026-09-30)

"Why don't Vintage Culture and Purple Disco Machine have SoundCloud?" They did — every
Refresh erased it. `pull-dice` and `pull-ticketmaster` upserted artists with
`soundcloud: null, instagram: null, follower_count: null`. An upsert overwrites every
column in its payload, so the link `sc-match` had found was wiped on the next pull,
before the scan ever reached it. The cycle made the button look broken.

Omit the key instead: a new row defaults to null and an existing row keeps what it
has. `pull-ra-market` had the same bug in delete-and-reinsert form, where omission is
not enough — it now reads back `soundcloud` / `instagram` / `city` / `is_partner` for
the rows it is about to replace and carries them over where RA sends nothing (RA's own
link still wins). First run kept 172 links the old code would have erased. A failed
read aborts before the delete, or the safeguard becomes the wipe.

## Section 75 — A column means what its source row says it means (2026-09-30)

"Most followers" put 50 Cent (2.2M on SoundCloud) below RA acts with a few thousand. It
sorted on `ra_artists.follower_count`, which is **RA's own ra.co follow count on
`source='ra'` rows, null on DICE/TM rows, and a SoundCloud count on Elements and
hand-added rows** — three meanings in one column, and the card labelled it all
"followers". The guest DJ page inherited the same field under the same name.

Sort on what was measured (`sc_artist_cache.followers`, null = unmeasured, which sinks
rather than scoring 0), and only call a number "RA followers" where the row came from
RA. The column is not renamed — too many readers — but every reader now says which
number it shows.

## Section 76 — One formula, two pages, and credentials that are never kept (2026-09-30)

The guest crate (`dj.html`) had no Buzz, and copying `scScoreArtist()` into it would
have been a third copy of a formula that already took a rebuild to get right. The
formula moved verbatim into `assets/buzz.js`, imported by both pages; `dj-station`
sends the raw inputs and the page scores them, so the two cannot disagree. Input
*derivation* still lives in two places (`scArtistData()` and `dj-station`), which is
the one remaining change-both seam and is written into CLAUDE.md.

Exporting a station to SoundCloud used one stored connection — Keith's. Guests and
teammates now export to **their own** account through a one-shot OAuth round trip
(215/216): the PKCE verifier and state are stored, the access token is used for one
playlist and dropped. Same principle as Beatport (§ Beatport paste-a-token): no
standing credential at rest for anyone who is not the account owner. Two people
exporting one station get two playlists; the stored connection and its sync-back are
untouched. The guest crate also moved to the dashboard's row layout, now the standard
for external links.

---

## Section 77 — The workspace you hand someone else is not the tool you built for yourself (2026-09-12)

`dj.html` is the page an assigned DJ opens. It was built as a by-product of the
radio tab and had quietly inherited none of that tab's affordances. Keith looked
at it before sending SHOW 10 — the first guest mix — and said it "does not feel as
user friendly or intuitive as I would like."

Measured rather than argued. The payload that link was actually serving:
**1,103 artists, of which 415 had any music scanned.** So 688 of the cards were
dead ends. They were sorted by date with no sort control. The search matched
artist, venue and genre but **not song titles**, across a crate of 14,543 songs.
The set being built sat in a collapsed `<details>` between the search box and the
list, and there was **no way to remove anything from it** — only to find the
artist again, re-expand them, and un-add. Expanding an artist and then typing in
the search box collapsed the entire page, because every keystroke re-rendered the
whole document.

None of that is visible from the dashboard, because the dashboard has a sort
control, a persistent station panel, and a person who built it. **A read-only
view spun out of an internal tool keeps the internal tool's data and loses its
ergonomics, and the person using it has no fallback.** The tell is that nobody on
the team has ever done the task on the page they hand out.

The rebuild is elsewhere in this file's siblings; the rule is: when a surface is
for somebody outside the team, open the real payload for the real link before
designing anything. The numbers said what to build.

---

## Section 78 — A window anchored on "now" answers the wrong question when the thing ships later (2026-09-12)

The DJ crate ran from whenever the DJ opened the link. SHOW 10 drops
**2026-10-08** and was serving shows from **12 Sep – 10 Oct**. The show's entire
promise — the line in its own SoundCloud description — is that *every artist in
this mix is playing NYC soon*. Soon is counted from the day it airs, not from the
day somebody happened to open a tab. A window anchored on today fills the crate
with bills that are over before the episode exists.

Resolution is now: an explicit `dj_search_params.start` → the episode's
`drop_date` → today. A start already in the past is still ignored.

**The second half is the part that nearly shipped broken.** Moving the window
exposed that it is fed by a *different* window: scanning is driven from the Build
tab's own date range, which had been sitting on today+4w. In the new crate
**327 artists were on the bills and 57 had any music read** — the other 270 had
never been scanned at all. The date change was correct and would have handed the
guest DJ a crate of 57.

So: **moving a window means re-checking every input that fills it, in the same
change** — the same rule §66 states for widening a read, now stated for moving
one. Shipped with it: a "🎯 Point the artist window here" button that lines the
Build window up with the DJ's, and reach reporting (`scope.pool_last` per feed,
`pool_short`) so a thin crate reads as *"the bills aren't announced yet — RA to
29 Nov, DICE only to 22 Oct"* rather than as the whole scene. An undeclared
shortfall reads as "that's all there is", exactly as in §66 and §18.

---

## Section 79 — Remember view state by identity, not by position (2026-09-12)

Which artist cards were expanded on the DJ page was held as a `Set` of **indices
into `DATA.artists`**. That is correct for exactly as long as the array never
changes — and then a refresh button was added, which is precisely the moment it
does. One show pulled or one scan landed shifts every index after it, so pressing
refresh would have silently expanded somebody else's card. Nothing would have
errored; the page would just have been wrong, in a way that looks like a glitch
rather than a bug.

Keyed by artist name now. The general form belongs next to §62 and §63: **a
position is not an identity.** A raw venue string is not a room; an index is not
a row; `next_venue` is not the set of venues. The tell is a key that is only
stable because nothing has re-fetched yet — which is a property of the session,
not of the data.

This had to be fixed *before* the refresh could exist at all, and it is worth
noticing that the feature request ("does a reload update pre-existing links?")
surfaced a latent bug that had been sitting in a shipped page.

---

## Section 80 — Capture a claim as a claim (2026-09-12)

A guest mix is mostly records that were never in our crate, so the DJ page had to
let a DJ add their own. Keith then asked the right follow-up: should they also be
able to type the date and venue of the artist's show, in case we don't have it?

Yes to capturing it, no to storing it where it becomes ours. `show_date` /
`show_venue` are rendered on the public episode page as a checked fact
(`🗓 … 📍 …`), and the documented home for a show the feeds missed is an
`ra_events` row with `source='manual'`, where it reaches the window, the venue
filter, the artist pool and buzz. **A string typed onto one track reaches none of
those** — it looks like data and behaves like a label.

So the DJ's answer goes to the track's `comment`, prefixed `DJ says they're
playing:` — the note field the dashboard already renders and lets Keith edit —
and Keith promotes it to a real manual show. The field only appears when the
artist is one we *don't* track; when we do track them, the form says so and shows
their next NYC date instead, because asking about a show we already hold invites a
second, contradictory answer.

The same shape as §26 (never default a field that feeds a computation) and §67
(confirm a name, never derive one): **an unverified claim may be recorded, but it
must be recorded as somebody's claim, attributed, and not in the field that means
"we checked this."**

---

## Section 81 — The close commit is the one that has to be pushed (2026-10-01)

*(Merge note: §77-80 above were written on the laptop on 2026-09-12 as §69-72. That
close was never pushed, the desktop numbered its own 09-28 and 09-30 sections 69-76
in the meantime, and the two collided when the laptop finally merged on 2026-10-01.
Origin's numbers were kept, because they were already published and referenced; the
laptop's became 77-80 and every reference to them was remapped.)*

The 2026-09-12 CARRYOVER says: *"three commits, committed and **pushed**, verified
`0 0` against origin after the push."* All true when it was written. Then the close
commit itself — CARRYOVER, LEARNINGS, ROADMAP, the session review — was made **after**
that check, and never pushed. The one commit that claimed everything was pushed was
the one that wasn't.

It stayed invisible for nineteen days because nothing was missing from the *site*:
the code had shipped. What was missing was the record. Two desktop closes were
written against a base that didn't include it, took the same section numbers, and
the next session on the laptop opened onto a stalled merge with conflict markers in
the two files whose job is to say what's true.

**The `0 0` check belongs after the LAST commit of a close, not after the last code
commit.** A verification is a fact about the moment it ran; anything committed after
it isn't covered by it, however recently it ran. And a numbered, append-only file
shared across three machines collides on the number, not the text — a push that's
late by one session is enough.

---

## Section 82 — A filter on a half-filled field must say which half it dropped (2026-10-01)

The guest DJ asked for "NYC locals". The only evidence of where an artist lives is
their SoundCloud profile city, and in SHOW 10's crate **581 of 1,123 artists carry
one**. Filtering on `NYC.test(city)` therefore removes two different groups: people
whose profile says somewhere else (295), and people whose profile says nothing
(542) — who may well be locals.

Reporting one number ("hid 837") would read as "837 out-of-towners", which is a claim
the data doesn't make. The page splits it: *"hid N based elsewhere and M with no city
on their profile"*. Same rule as §23 (never render a blank as zero) and the default
filter rule in CLAUDE.md (say what you removed), applied to a filter the user turns
on: **when a filter's field is partly empty, unknown is its own bucket in the report,
never merged into "doesn't match".**

---

## Section 83 — A backfill's pre-check must have the same scope as its UPDATE (2026-10-02)

Migration 217 mapped two legacy stages onto the new pipeline (`planned -> scheduled`,
`review -> ready`). The pre-check said prod held **0** such rows, so the map was
believed to touch nothing. It touched 9: the pre-check filtered `deleted_at is null`,
the UPDATE did not, and 9 **soft-deleted** posts had been `planned`. History was
rewritten on rows nobody could see. 218 restored them from the pre-apply backup.

The dry run did not catch it because the dry run did exactly what the migration said;
the error was in the belief about what it said. **Count with the UPDATE's own WHERE
clause, not a convenient one** — and take the backup before the dry run, because the
backup is what made the repair a one-line, evidence-backed migration instead of a guess.

---

## Section 84 — The Claude connector's boundary is enforced in three places, on purpose (2026-10-02)

`social-mcp` lets Claude write to the social calendar from claude.ai. The rules
(no deletes, never the final caption, never a post at `ready` or later) live in:
1. **zod `.strict()` schemas** — an unexpected key (`caption`, `stage`) is refused,
   never silently dropped;
2. **`tools.ts`** — the stage rule, a write-list that does not contain `caption`, and a
   conditional UPDATE (`... and stage = <what we read>`) so a human moving the post on
   mid-call wins;
3. **the database** — 217's trigger refuses `claude_caption` from any signed-in user,
   so the draft column can only ever be the connector's, and the connector's own code
   never names `caption`.

Any one of these could be "the" guard. Each covers a different failure: a schema
change, a code change, and a different writer. The connector runs as service role,
which bypasses RLS, so code is the only thing between it and the table — that is
exactly where belt-and-braces is cheap.

**Logging sits OUTSIDE the SDK.** The MCP SDK validates input before the tool handler
runs, so a rejected call (bad schema, an unknown tool like `delete_post`) never reached
the code that logged. The first live E2E showed 4 log rows for 9 calls. The transport
wrapper now logs any `tools/call` the tool layer did not. A log that records only the
calls that succeeded in reaching the code is a log of the polite callers.

**The secret is a URL path segment** because claude.ai's request-header auth is in beta
for a limited set of organisations (checked against the connector docs 2026-10-02).
`x-api-key` is accepted too, so the header route works the day it reaches this account.

---

## Section 85 — Hide a field by leaving it out of the SAVE, not just the form (2026-10-02)

The v2 post editor hides channels, series, linked event, owner, drafter/approver, CTA,
destination URL and asset status. Removing them from the form is not enough: the old
save built its patch from every form field, so a missing input would have saved as
`null`/`[]` and blanked the data the sprint promised to keep. The save now writes
**only the fields the editor shows**, and the editor test asserts the patch's key set
exactly. A new post still carries its seed's hidden fields (event hub, Content
Center) and defaults its owner to Janelle, so Approve always has somebody to notify.

---

## Section 86 — Two writers of one jsonb field must share its key list (2026-10-02)

`social_posts.results` is written by two things: the post editor (one box per
metric, rebuilt into the object on every save) and the connector's `log_results`.
Adding `comments` to the connector alone would have looked finished and tested -
and the first time anybody saved that post in the dashboard, the editor would have
rebuilt `results` from its four boxes and silently deleted the comments count.

A whole-field rewrite is a delete of every key the writer does not know about. Two
fixes, both shipped: the editor's `SOCIAL_RESULT_KEYS` lists the same five metrics
as `RESULT_METRICS` in `social-mcp/tools.ts` (the editor test asserts it), and the
editor's save now carries over any key it has no box for. The connector merges
rather than replaces for the same reason. **When a second writer adds a key to a
shared jsonb field, check what the first writer does on save** - same shape as the
`link_items` upsert trap in §64.

---

## Section 87 — Never clear a fact you cannot re-derive; and two normalisers of one key must agree (2026-10-09)

`apply_station_from_rekordbox.py` re-derives every show chip from `ra_events.lineup`
and CLEARS the chip when nothing is found, reporting it as "in the past". On Ep 6
(SHOW 10) that would have wiped two TRUE future dates: Remniqe's Oct 22 show, which
was entered by hand because no feed carried it, and Louie Vega's Oct 18 H0L0 show,
which the lookup misses because the track credits "Little Louie Vega". A failed
lookup is not evidence of no show. The tool now keeps an existing chip whose date is
still ahead, and only clears one that has actually passed - which is what the review
line always claimed to be doing.

The same session found the matching itself disagreeing with itself: Python's
`norm()` folds accents (`ceviche`), the SQL side only deletes non-ASCII (`cevich`),
so every accented artist silently matched nothing. `chip_keys()` now offers both
spellings, and `make_cues.py` uses it too. Same shape as `venueKey()` vs
`normalize_venue_name()`: when one key is computed in two languages, they must
agree, or the miss is silent.

---

## Section 88 — A show chip counts from the DROP date, not from today (2026-10-09)

The chip promises "this artist plays NYC soon" to someone hearing the episode on its
release day. Picking the soonest show from TODAY put Ceviché's Oct 9 Honey's date on
an episode dropping Oct 10, and Honey Dijon's only date (Oct 10) is gone by any
later drop. `apply_station_from_rekordbox.py --from YYYY-MM-DD` now counts from the
drop date; same reasoning as the DJ crate window (LEARNINGS §78). `make_cues.py`
still counts from today, so re-run it on or near release day, and move a chip whose
show has passed before rendering (Ceviché was moved to Nov 10 by hand).

---

## Section 89 — A SoundCloud SHORT link on a scheduled episode is a two-hour silent hold, then a dead player (2026-10-10)

Ep 6's `mix_sc_track_url` was pasted as `on.soundcloud.com/...`. With
`ops.radio_sc_autopublic = false` (Keith schedules the release on SoundCloud),
`radio-publish-due` waits until the stored URL oembeds. A short link never oembeds
and does not canonicalise to the account's permalink, so the page would have waited
the full `SC_GRACE_MIN` (120 min) and then published with a player that cannot load.
Fixed on the row by storing the token-free canonical URL
(`soundcloud.com/comewithnyc/cwr_ep-6`). The CLAUDE.md rule already says never store
a short link; the gap is that the Go-live field accepts one. Parked: resolve short
links on save there, the way the event editor does through `resolve-media`.

---

## Section 90 — Save before you delete; a puller's replace is not a transaction (2026-10-12)

`pull-dice` replaced its window as two PostgREST calls: delete `[from, cutoff]`, then
upsert every row in ONE statement. They are not one transaction. A 90-day pull
(~900 rows, each firing the venue-resolve and lineup-from-title triggers on
`ra_events`) hit the statement timeout on the upsert, after the delete had already
committed, and DICE went from 332 upcoming shows to **zero** while the function
answered 500. §72's guard ("a blocked source must never reach a delete") did not
help: DICE had answered fine; it was our own write that failed.

Fixed in `pull-dice` v30: upsert first, 150 rows a batch; any failed batch returns
with nothing deleted; then delete only rows in the window this run did not
re-confirm (`fetched_at < runStart`, captured before any row is built). Verified
with the exact call that failed: 770 saved, zero stale rows left. Restored on the
day by pulling DICE in four smaller windows, which works because each call's
delete is bounded to its own range (CLAUDE.md, "bounded at BOTH ends").

The rule: **a replace is save-then-prune, never delete-then-save**, and any write
whose size grows with the window gets batched. Row triggers make a statement's cost
grow with its row count, so a pull that has always fit can stop fitting the day its
window widens. `pull-ra-market` and `pull-ticketmaster` still delete first; RA saves
~960 rows in one statement today and is the next one to break (parked).

---

## Section 91 — Owner and stage are anyone's to change; no per-person stage ladder (2026-10-12)

A sprint spec proposed limiting Janelle to stages up to "ready", with
approved/scheduled/posted reserved for Keith. Keith turned that down: Janelle does
not need his approval, and she schedules and posts herself. So there is no stage
permission rule anywhere (no trigger, no hidden options), and the Owner box that
§85 had hidden is back in the editor and in `savePost()`'s patch. The connector's
limits (§84) are a different matter, about what Claude may touch, and are
unchanged. Do not reintroduce a role-based stage ladder "for safety" without
asking; it would block the person who actually runs the account.

---

## Section 92 — A prune trusts a pull only when the pull can prove it saw the whole window (2026-10-12)

§90 fixed the ORDER (save, then prune). This fixes WHEN a prune may run at all,
across `pull-ra-market` v36, `pull-ticketmaster` v28 and `pull-dice` v31. A prune
reads "not re-confirmed by this run" as "gone", which is only true when the run
saw everything in the range. The cases where it does not, each now refused:

- **Empty.** A feed that answers 200 with zero shows is broken, not quiet. All
  three return 502 before any write. (DICE already refused a blocked source, §72.)
- **Partial.** RA's loop ended quietly on a page with no data and at `maxPages`;
  TM broke out on a failed borough and capped at 5 pages a city; DICE broke out on a
  failed search page per tag. Each now records the gap and skips the prune.
- **Capped (DICE).** Candidates are soonest-first, so a run cut by the detail cap
  or the deadline prunes only before the first candidate it did not reach
  (`pruned_before`); it used to delete the far end it never looked at.
- **Shrunk.** A pull returning under half of what is stored for the range (with
  at least 20 stored) saves but does not prune, which catches an API that quietly
  starts returning a fraction.
- **Out of scope.** The prune is scoped by `source`, not by city: an RA call for
  another `area`, or a TM call with a custom `cities` list, would have deleted
  every NYC row it did not ask about. Both now skip the prune.

And **artists are RETIRED, never deleted**: show fields cleared, row kept. The row
is where the sc-match link, `city` and `is_partner` live, none of which a feed
re-sends, so deleting it on a cancelled show threw the link away. Cleared
`next_event_date` takes the artist out of every pool (all readers filter
`>= today`); RA's carry-over restores the link when they are listed again. The
first full run retired Luciano, Miss Monique and JDH with links intact.

Every response says what the prune did (`pruned_events`, `retired_artists`) or why
it did not (`prune_skipped`, status PARTIAL), and the dashboard's ↻ Pull shows
toast names any feed that kept its old rows. Verified on prod: three empty
cases 502 with no writes, a one-borough TM and a 2-page RA pull kept everything,
a 40-detail DICE pull pruned only before Oct 16, and full 90-day pulls lost no
link, city or artist row against a before/after snapshot.

---

## Section 93 — An exact NAME is not an exact ARTIST; sc-match writes only what it can stand behind (2026-10-12)

Spot-checking the 129 DICE/TM SoundCloud links read on 2026-10-12 found ~15 wrong
or empty. Four separate causes, all in `sc-match`:

1. **`full_name` counted as a match.** It is the account holder's REAL name:
   "Lil' John Roberts" (Atlanta) has full name John Roberts, and an account called
   `leae` has full name Marc Rebillet. Both were written as exact.
2. **Affix stripping counted as exact.** "DJ MINK" matched "mink" by dropping "dj".
3. **Followers outranked tracks.** Two exact "Glassjaw" accounts; the empty
   `officialglassjaw` beat the band's 52-track `glassjawofficial`.
4. **No floor.** A 0-track, 1-follower profile was written as readily as Bonobo.

v22 tiers it. A candidate is WRITTEN only if its handle or display name equals the
query as-is, it has tracks, and it is verified or has 500+ followers (the bar the
function already used to call a match "high"), with no second exact profile of
comparable size. Everything else comes back `needs_review` with the candidate and
a reason, never written; the Add-artist form still pre-fills it for a person.
Removing only the loose hits was not enough: "John Roberts", "mink" and "Nymph"
then fell to OTHER strangers whose handle was exactly the name. On a common name,
a small unverified profile is a guess.

The cost is deliberate: small local acts no longer self-link and need a person.
That is the side to err on (Martin's Kettama report, 2026-07-30): a wrong link puts
a stranger's songs in the crate, where they can be auditioned and BOUGHT.

Still uncaught: a real artist whose display name carries a tagline ("Rrose ╪ Eaux",
"KETTAMA (G-TOWN FOREVER)") while a lesser exact-name account exists. Rrose was set
by hand. Hand-set links on DICE/TM rows are safe, since those feeds never send one
and sc-match only fills blanks; on an RA row, RA's own link still wins.

Data fixed the same day: 12 links cleared (Nymph, Bcables, Chase Manhattan, Elise
Petersen, hrushka, Marc Rebillet, Vida Libre, John Roberts, mink, Public Circuit,
Tina Hand, adney), Rrose -> `rrose1921`, Glassjaw -> `glassjawofficial`, both scanned.
Kristine Barilli kept: RA itself lists that (empty) profile as hers. The ~224 RA-row
links that came from sc-match were NOT checked; nothing records which they are.

---

## Section 94 — Content carries MANY artists, as an array; a box that cannot know the tags must not be drawn (2026-10-17)

Keith asked to tag several artists on every piece of event content. Before 221 a
recap item and a library asset held ONE `artist_id`, and posts and photos held none.
Migration 221 gives all four kinds `artist_ids`: a `uuid[]` on `content_assets`,
`social_posts` and `event_photos`, and a json array on each `events.recap_videos`
item.

**An array, not a join table.** Recap videos are jsonb items with no id of their own,
so a join table could not reach them without first giving them ids. One shape
everywhere keeps the dashboard to one writer per surface. Actors are soft-deleted,
so a missing foreign key cannot leave a dangling id by deletion.

**The old singular key stays, mirrored.** `artist_id` = `artist_ids[0]` on recap items
and assets, written by every dashboard writer, so anything still reading the singular
key sees the first artist. Rows were not rewritten. `ccArtistIds()` reads both shapes
and `v_artist_content` unions both. Do not drop `artist_id` without first grepping
every reader.

**A form only writes the tags if it could read them first.** The post composer is
opened from several surfaces, and some of them load posts with a narrow select. An
Artists box drawn from a post loaded without `artist_ids` would open showing nobody,
and the next save would untag the post. So `openPostModal` fetches the column when
it is missing. If that fetch fails, the box is not drawn, and `savePost` writes
`artist_ids` only when the box exists. The event edit modal is the same case in a
different form. Its single dropdown edits only the FIRST tag; the rest ride along in
`data-artist-ids`, and a first tag the dropdown cannot show is kept, not cleared.
This is §85 again ("hidden ≠ dropped"): never write a field the form could not read.

**What tagging publishes.** Only recap links that are on the site appear on an
artist's profile (`v_artist_content`). That view never checked `is_public`, so tagging
a STAGED track would have published it on the artist's page while the event page hid
it. 221 gates it (0 rows were affected on the day). Tags on photos, posts and assets
are internal until something deliberately reads them publicly.

---

## Section 95 — A FRESH public SoundCloud upload can oembed-404 for a minute or two (2026-10-17)

The rule so far: an oembed 404 means the track is private or wrong, and it fails
silently on the site. On 2026-10-17, `veeday-7-11` was uploaded at 18:39 UTC and
added to the 7/11 event at 18:40. Its oembed returned 404 while the page HTML already
said `sharing: public`, `embeddable_by: all`, `state: finished`. Minutes later the
oembed and `w.soundcloud.com/player` both answered 200, with nothing changed.

So a 404 right after an upload is not proof the link is broken. Before telling Keith
a link is dead, read the track page's `sharing` / `embeddable_by` / `state`. If those
are all good, re-check the oembed a few minutes later. `resolve-media` stores such a
link as STAGED, and that is the right outcome; switching it on later works. A browser
that loaded the event page during that window may keep a blank player until a hard
refresh.

---

## Section 96 — A radio card names EVERY show, and our own night is a SPOTLIGHT (2026-10-19)

`sc_playlist_tracks` holds one `show_date` / `show_venue` per track, and the sync tool
writes the soonest show of the first credited name it can match. A track can say more
than that. "Tijuana (Vintage Culture Remix)" is Bedouin's song AND Vintage Culture's
remix, and both were playing NYC within two weeks of the drop. On Ep 7, three cards
carried two or three shows (one was a 12/31 &ME date nobody had noticed).

`all_shows.py` lists every upcoming show for every credited artist, from the
`ra_events.lineup` index and counted from the DROP date (§68, §78). `render_card` draws
up to three compact rows, then "+ N MORE". The same night at the same room from two
feeds is collapsed **on the card only**, keeping RA's spelling ("ONE 77" / "One77
Brooklyn"). The database ruling stays a person's call in `v_venue_name_review`; never
auto-merge a fuzzy venue (§63).

A show whose title starts with "Dance Infusion" turns that card into a spotlight: an
orange ring (MS Society orange, `SPOT`), the DI sticker, a filled chip and a fundraiser
line. The card then leads with OUR night only. `preview_cards.card_for()` decides this
and `cues_with_shows.py` imports it, so the video draws exactly the PNGs that were
reviewed. Two copies of that rule would drift on the first wording change.

Not done: the PUBLIC episode page still shows one show per track. Showing all of them
there means a site change, which is not built.

---

## Section 97 — Dry-run the scheduled publish BEFORE the drop; it reads what a stored link IS (2026-10-19)

SHOW 11 was "ready" by every visible sign. Then `radio-publish-due?dry=1&station=11`
answered "Stored mix link didn't resolve on your account". The SoundCloud field held
the **YouTube** URL, pasted into both boxes, and `scheduled_go_live` had never been set.
The page would have published on time with no SoundCloud player and no warning
anyone would read until after the drop. The real upload was found through `/me/tracks`
(length equal to the mix to the millisecond). The schedule was set to the YouTube
premiere time. A second dry run read "already embeddable".

The rule: **before every drop, run the dry run for that station.** It touches nothing.
Its secret lives in the `radio-publish-due` cron command, so read it from there and
never print it. A non-empty field is not a correct field: check the HOST of a stored
media link. The dashboard does not validate that the SoundCloud box holds a
SoundCloud URL. That validation is parked.

The same pass found two date errors in the social drafts. "Ep7 dropping Wed 10/22"
(10/22/2026 is a Thursday) was going out that afternoon. The release post was
scheduled four hours before the premiere. **Compute a weekday; never write one from
memory.** Check that a release post goes out after the mix is live.

---

## Section 98 — A key that DELETES characters collides; the accent-FOLDED key must agree too (2026-10-19)

The lineup lookup keys a name as `lower(regexp_replace(name, '[^a-zA-Z0-9]', ''))`. That
deletes non-ASCII, so "Âme" keys as "me", exactly like "&ME", a different act. Ep 7's
&ME remix nearly credited &ME with Âme's Time Warp date. `chip_keys()` already carried
both spellings so that an accented name could match at all (§ Ceviche, SHOW 10).
Matching in both directions is what let the wrong act in.

The fix, in both `all_shows.py` and `show_chips()`: the listing's own name, folded the
same way `norm()` folds credits ("ame"), must be one of the credited keys. If it isn't,
the row is somebody else's show. The general lesson is that any normalisation which
DROPS characters (rather than folding them) merges names it has no evidence are the
same. Treat its matches as candidates, and confirm them with a key that keeps more.

---

## Section 99 — Zeffy sells sponsorships through the ticket form; a "ticket" import double-counts sponsor cash (2026-10-29)

Running the real DI #2 Zeffy export through the new Control Center importer read
"1x Champion Sponsorship" ($500 × 3), "1x Leader Sponsorship" and a tequila bottle as
tickets. The money is already on `sponsorships.cash_amount`, so importing it as
`ticketing` counts the same $500 twice. Sponsorship lines are now `sponsor_payment`.
They are matched to the sponsor card by name and mark it paid when the amount
covers its cash. Any other line that maps to no tier is **held, not written**.
A ticket with no tier has no mission split, and writing it would count it in
revenue and leave it out of the mission total. Verified end to end: Zeffy net
tickets come to $2,025 and donations to $455, both exactly the DI #2 reconciled
figures.

## Section 100 — A past event's attendance can be imported; its money cannot (2026-10-29)

DI #1 holds three AGGREGATE RA `ticketing` rows with no `external_id`. Importing
the per-barcode RA export against it would add a second copy of its revenue. Nothing
could catch that: there is no key to match an aggregate row on. The Audience box
"Import a past list" therefore runs the planner in `mode: 'past'`, which writes people,
door rows and mailing segments only, and never tickets or donations. The general rule:
**a reconciled event is closed to money imports**, and the only safe import into it is
one that writes no money.

## Section 101 — "TBD" got a boolean beside the number instead of a nullable number (2026-10-29)

`sponsorships.drink_tickets` and `budget_lines.planned_amount` are NOT NULL DEFAULT 0.
`v_event_summary`, `v_event_forecast`, `v_budget_variance` and `v_pl_monthly` were
written assuming they are never null. Dropping NOT NULL would have been the "right"
model and an unreviewed change to four money views. 222 adds `drink_tickets_tbd` /
`amount_tbd` instead. Every view still reads 0, and only the surfaces that render
the field (the Control Center, and the hub's forecast column, which now skips TBD
lines) show TBD. When a NOT NULL column feeds views, add the "unknown" flag next to
the number. Don't loosen the column.

## Section 102 — A payment can sit in the processor's export under the wrong KIND (2026-11-04)

Patrick Savery's $250 is half of a Champion sponsorship, but Zeffy records it as
"1x Donations". Reclassifying it once in the database is not enough. The next time
the same export goes through the Control Center importer, the row has no
`third_party_donations` match, so it gets booked as a donation and the $250 counts
twice. 224 added `sponsorships.payment_refs`, the source keys of every payment
applied to a sponsorship, and `planImport` now skips any donation or sponsor
payment whose key is already there. The same export had the opposite trap: DI #3's
$40 tier sells as "Guest List + **Sponsorship**", and the parser read any label
containing "sponsor" as sponsor cash. A label names a sponsorship only if it does
not also name a guest list or ticket. The rule: **when you reclassify what a source
row is, record the reclassification where the importer will see it.** If you don't,
the next import reverts the correction.

## Section 103 — An owner's advance is its own record, not income, and never converts itself (2026-11-04)

Keith moved $2,000 into DI Bluevine to cover the Signal deposit. $500 was his
Champion sponsorship. The other $1,500 is repayable if the $6,000 minimum is met,
and may become a donation if it isn't. Booking it as `income` would put a loan on
the P&L and into % to the mission. 225 created `owner_advances` (master-only).
Status starts at `contingent`. A CHECK ties every closed status (`repaid`,
`converted_to_donation`, `written_off`) to `resolved_at`, so a conversion is always
a recorded decision. Nothing converts it automatically. The Control Center shows it
under "Owed back", outside the revenue table.

## Section 104 — Two screens showing the same people must share ONE roster function (2026-11-05)

The event hub's Customers tab and the Control Center's door list both answered
"who is coming", with two separate sets of rules. Customers merged people by display
name across tables, so Berky and Keith Berkman became two people, Miss Vee and
Victoriarose Vargas became two, and Pulse Devices appeared as a customer. It also
read a person's role from free-text `ticket_type`, so every "Sponsor comp", "Comp"
and "DJ" showed as a paying attendee. The Control Center keyed people by guest
record and read `entry_type`. Keith asked whether the two should always match:
yes, and they didn't. Both now call `eventRoster()` in `assets/control-center.js`.
A person is keyed by guest record. Lineup and sponsor actors join a person through
`guests.actor_id`, then by name. Role comes from `entry_type`, falling back to the
old `ticket_type` reading for rows from before 222. Sponsors carry their comps
beneath them. The rule: **when two screens list the same people, the matching
logic lives in one tested function, and neither screen re-derives it.** A
duplicate drifts the first time either one is edited. Linking a guest to its actor
(227: Keith ↔ Berky) is part of the data, not a rendering fix.

## Section 105 — A sponsor's comps count ENTRIES, not door rows (2026-11-05)

`sponsorStats` counted `compsUsed` as the number of guest rows on a sponsorship.
JayJay is one row with a party of 2. When Keith asked for JayJay and Amanda to
become his comps (228, 3 entries), the card would have shown "2 of 3 used, 1 open",
and the Chase list would have asked someone to name a comp that doesn't exist.
`sponsorStats` and `eventRoster` now both count `quantity`. The door list already
did. **Any count of comps, tickets or heads sums `quantity`, never rows**, the
same rule as party size at the door.

## Section 106 — control.html CAN be seen before it ships; a narrow headless screenshot lies (2026-11-05)

CLAUDE.md said there was no local console check. There is:
`scripts/control_harness/render.py` snapshots one event's prod rows (read-only),
serves a copy of the page with the Supabase client swapped for a stub that answers
from the snapshot, and screenshots it with headless Edge. It caught a real bug the
syntax check could not see: crew sorted ABOVE the 3 PM set, because
`localeCompare` collates `~` before digits. Two traps:
- **Headless Edge will not lay out narrower than about 477px.** `--window-size=390`
  crops the screenshot of a 477px layout, which looks exactly like horizontal
  overflow. A probe read `clientWidth = 477`. The harness renders the phone shot
  inside a 390px iframe, which gives a true phone viewport, and there the page fit.
  Measure the viewport before blaming the CSS.
- `_build/` holds guest names and emails. It is gitignored; keep it that way.

## Section 107 — A list loader never reads `songs`; the scan summary is STORED (229/230, 2026-11-05)

Opening Radio, Market or the Scene Map downloaded `sc_artist_cache` whole: 3,911
rows, 32 MB of JSON, ~5 s, every time. Nearly all of it was the `songs` arrays,
and the list views only need five derived facts (top track title/link/plays,
"typical" plays, latest upload). 229 derived them in a view and was correct
(0 mismatches against the dashboard's JS over every row) but ran the laterals on
every read: 0.8 s a page. 230 stores them on the row via a BEFORE trigger on
`songs`. **Derive once at write time when the input changes rarely and is read
often.** The trigger mirrors `scArtistData()` exactly, tie-at-0 quirk included;
change one, change the other, and re-run the parity check. Full songs load only
when the Build view opens (`raEnsureSongs()`), never per artist on click.

## Section 108 — The radio's own tracklists are the Scene Map's primary source (2026-11-05)

The first radio map matched song credits against lineup NAMES across every kept
show: 189 of 256 songs, and it could only guess which night. Every aired song
already records the show it was picked for (`show_venue/show_date/show_url`) —
253 of 256. `v_radio_track_shows` (233-237) resolves that to a room
(`resolve_venue_name`, never fuzzy) and a party (ticket link → lineup on that
date → the ONLY show in that room that day). **When we wrote down why something
happened, read that before inferring it.** Lineup matching stays as a SECONDARY
layer that only adds ("other show", dimmed, "picked for X"), and it ignores
lineup entries 211 filled in from an event TITLE (`via:'title'`): "Panama
Independence Weekend Party" put the act Panama at a Latin bar. Perf note: a CTE
that calls a STABLE function and is used inside a LATERAL gets inlined and the
function re-runs per candidate row — `as materialized` took the view 6.2 s → 0.3 s
(with an index for the URL match).

## Section 109 — A room is part of its building; a business at the same address is not (2026-11-05)

Keith: rooms count as one club (Elsewhere Rooftop/Hall/Zone One → Elsewhere,
Ruins → Knockdown Center, 99 Scott's rooms, Pacha NYC Basement → Pacha). BASEMENT
shares Knockdown's address but is its own club with its own lineups, so it stays
separate. 232 merged spelling-only duplicates first (SILO Brooklyn → SILO, 8 rows,
17 spellings); 236 folded the rooms. Both keep `ra_events.venue_name` raw, so
every merge is reversible. Checking every radio club's pin against RA's own venue
address found the July geocodes wrong by 5-13 km for seven clubs (SILO was at
Rockaway; Pacha at its old Hell's Kitchen site). **A geocoded pin is a claim;
check it against the source's address before drawing anything on it.** The
geocoder itself can also miss (Gabriela, street-level hit) — compare, don't
overwrite blindly.

## Section 110 — Rekordbox songs get a SoundCloud LINK, not a new identity (236, 2026-11-05)

138 aired songs came from Rekordbox cue sheets (`cue_…`/`man_…` ids) and showed
"not on SoundCloud" — Keith: "a lot of them actually are". `sc_track_id` cannot
change: song log, dedupe and carry-over key on it. So `sc_link_id/sc_link_url`
hold a found SoundCloud track, written only by
`scripts/link_radio_tracks_soundcloud.py`: the credited artist's own uploads in
the scan cache first, then SoundCloud search (`sc-connect search_tracks`).
Accepted only when the core title AND the version are equal and the uploader is
a credited artist (or the title names one). 116 of 152 linked; the misses are
mostly DJ flips/mashups/private edits. Exports that are one-shot copies use the
link; ⇪ push / ↺ sync do NOT, because sync-back would read a linked id as a new
song. A song with no link shows a SoundCloud SEARCH, never a verdict.

## Section 111 — A tile server can fail with a 200 (2026-11-05)

CARTO's `dark_all` started answering every tile with an "API KEY REQUIRED" image
at HTTP 200, so the Scene Map silently lost its streets and nothing errored. The
map now uses Esri's keyless dark canvas. Same class as §24/§52: **validate the
payload, not the status** — for an image, look at it.

## Section 112 — Whatever is being looked at gets ONE master tracklist (2026-11-05)

Keith: "I can barely understand it and I am developing it." What made the map
legible: (1) a state bar above it that always names the open club and the active
filter, each with its own ✕, plus Esc; (2) any view — a club, a radio show, an
artist, a song, a search — renders the same master tracklist under the map (one
row per song, show-date order, other-show songs dimmed and attributed, one
export bar); (3) one-line rows (title · artist · SHOW) instead of full-width
columns. Grouping by night read as structure but hid the list; don't bring it back.

## Section 113 — Store the total that was agreed; derive the unit price (243, 2026-11-11)

Keith paid Signal $500 for 38 drink tickets. `drink_ticket_value` is numeric(10,2),
so no per-ticket number reproduces the deal: $13.00 gives $494 and $13.16 gives
$500.08, and the bar-minimum credit was off either way. `event_control.drink_tickets_cost`
now holds the total, and `controlFor()` derives $ per ticket as total ÷ locked,
unrounded. The stored per-ticket value is only a rounded copy. **When the real deal
is a lump sum for a count, store the lump sum.** A rounded unit price can't be
multiplied back to what was paid.

## Section 114 — Savery/Martinez is ONE sponsorship again; status follows the money (242, 2026-11-11)

This supersedes the 2026-11-05 choice to split Savery/Martinez into two sponsorship rows
(no partial-payment column). Two cards confused the Drinks and Sponsors tabs: Arnaldo
showed up as a sponsor with 0 comps and 0 drinks. Keith asked for them to be merged.
The merged card is $500 `confirmed`, not `paid`, because only $250 has arrived.
Consequence: the sponsor "paid" total reads $250 lower until his half lands. There is
still no partial-payment field. A sponsor's paid status is all or nothing, and the
notes record who paid what.

## Section 115 — A payee box picks a contact; it doesn't take free text (Control Center Finance, 2026-11-11)

The Finance tab's Payee was a plain text box. Keith typed "Emmy" and got no suggestions, and
the expense would not have been linked to her actor record, so it would never count
toward her 1099 total (§30). The Add-an-expense form offers the event's lineup as
buttons, then all contacts. It writes `vendor_actor_id` and says out loud when a name
is new (person or business). Also: a dense money page is read as noise. Lead with
owed and paid, then the list, and fold the rest under "More detail".

## Section 116 — A record an importer created is matched by its NAME; don't tidy it (DI #3 final import, 2026-11-16)

Zeffy's tap-to-pay door sales carry no name and no email. `parseZeffy` names each
buyer `(unknown)`, and `planImport` matches people on email, then name, so all six
walk-ups land on ONE guest called `(unknown)` (one door row, 6 heads, $150). I
renamed that guest "Walk-up (Zeffy tap-to-pay)" to make it readable. A re-plan
against prod then wanted to create a fresh `(unknown)` and add the 6 heads again.
The importer re-resolves people even for tickets it already holds, which is how
it rebuilds the door list. The name went back, with a note on the record saying
why. **A field an importer matches on is a key, even when it looks like a label.**
Same problem, no fix: Kierney Kearney (a comp) bought a ticket as "Kierney Rose
Brennan" with another email. The ticket is attached to her record so she counts
once. A future UI re-import of the 11-16 Zeffy file will offer her as 1 new person
and door row. Leave that one out.

## Section 117 — `db.py` records a dry run unless `rollback;` is on a line of its own (2026-11-16)

`db.py` records any numbered migration file it runs in `applied_migrations`, and it
skips that only when the SQL has a line matching `^\s*rollback\s*;`. A dry-run file
ending `select ...; rollback;` on ONE line ran, rolled back, and was still recorded
as "244 applied". Prod's history then claimed a migration that was never applied.
It was caught by the "recorded migration 244" line and deleted. **Put `rollback;` on
its own line**, and read the `[db.py]` banner after every dry run: it must say
`dry run detected - NOT recording`.

## Section 118 — Come With Consulting is a third set of books, not a line of Come With (244, 2026-11-16)

Keith: Come With Consulting is a separate sole proprietorship. All JSD Drip work is
Consulting; Frick Frack BlackJack work stays Come With for now. So it is a ledger
(`consulting`) with its own P&L, its own invoice issuer (`invoice_issuers`: name,
CWC- numbers, bank) and its own gapless number series. It is NOT a category under
Come With. Three rules came out of building it:
- **The dashboard decides the books from the event's series** (`ledgerForSeries()`:
  "Dance Infusion" -> DI, "Come With Consulting" -> consulting, else Come With).
  This is one helper, not five copies of a regex.
- **A form that lists two ledgers rewrites the third.** The old expense Books
  select marked Come With as selected for anything that wasn't DI. So no consulting
  rows may exist on prod until the dashboard that knows them is live (245 waits for
  the merge).
- **An issuer REPLACES Come With's details; it never merges with them.** It is
  spread over `invoice_settings`, so a blank Consulting bank field prints blank. A
  field-by-field fallback would print Come With's account number on a Consulting
  invoice.
`v_cash_position` and `v_contractor_1099` stay Come With-only on purpose.

## Section 119 — `git commit -a` in a dirty tree commits everyone's changes (2026-11-16)

This working tree carries other machines' and other sessions' uncommitted changes:
radio preview renders, 5 deleted `Receipts/*.pdf`, and a deleted
`events/dance-infusion-2/index-v2.html`. One `git commit -qam` meant for a two-line
migration edit committed all 17 files. Merged and pushed, `master` would have
deployed those deletions to the live site. It was caught by reading `git show --stat`
before the push, and the tree was put back exactly as it was. **Stage by path,
always** (`git add <file>`), and read the stat of anything about to reach `master`.

## Section 120 — `check_inline_js.py` passing does NOT mean the dashboard parses (2026-11-16)

The Consulting merge took the live dashboard down for about 15 minutes: `Uncaught
SyntaxError: Unexpected identifier 's'`. Two `Come With\'s` in a patch sent through a
shell heredoc lost their backslash (CLAUDE.md warns about exactly this), so each
string ended at the apostrophe. `check_inline_js.py` reported OK, because esprima
stops at an earlier construct on BOTH sides, so nothing after that point is checked
at all. Node's full parser found it immediately: extract the inline module to a
`.mjs`, run `node --check`, and the pre-edit file fails or passes the same way as a
control. **Where node exists, `node --check` on the extracted module is the gate.**
The esprima check is only for machines without a JS runtime, and it is blind past its
stopping line. The site was confirmed back with headless Edge (`--enable-logging`,
no console errors), not by reading the code. Apostrophes in user-facing text are
now ’, which needs no escape.

## Section 121 — invoice-doc's service key is the NEW secret key, not the legacy JWT (2026-11-16)

Sending an invoice from a script: `requireAdmin` compares the bearer against
`SUPABASE_SERVICE_ROLE_KEY`, which on this project holds the `sb_secret_…` key. The
legacy `service_role` JWT from `/api-keys?reveal=true` gets a 401. Use the key with
`type: secret`, read in memory and never printed.

## Section 122 — Look up an event by NAME before creating one; and Consulting money is Keith's, not capital (248, 2026-11-16)

245 created "Hulaween" after checking only for its own new slug. Keith already had
"Hulaween" from July, holding 20 card-imported charges. The duplicate double-booked
two tolls (the card import AND 246's hand entry) and split the trip's costs across two
events. 248 merged them: the event carrying the invoices survived, and the other was
soft-deleted with a pointer. **Before inserting an event, search `name ilike` (and the
date window). Before entering a cost by hand, search the card imports for it.**
Two accounting rules came out of it:
- `v_capital` has no ledger filter, so a Consulting cost marked `funded_by='owner'`
  read as Come With owing Keith. Consulting is Keith's sole proprietorship: its
  personal-card costs are `funded_by='business'`.
- Consulting has no business bank account. So `cash_source='bank'` on a Consulting
  cost means Come With's bank paid it, and `v_cash_position` counts it. When that
  happens, Consulting owes Come With. Keith settles it by offset: mark personal-card
  Come With costs of the same total as reimbursed, with the reason written on each
  row. The first was $71.93 for the Hulaween meals.

## Section 123 — A business invoicing us is not a 1099 contractor (2026-11-16)

Keith, on Emmy Adelle: "She is a business invoicing me, not a contractor for me, no 1099 for that."
Emmy Adelle Music LLC sent its own invoice, and its W-9 says the LLC is taxed as an S corporation.
It is marked `tax_1099_status='exempt'`, with the reason in `tax_1099_note`. This is still a STORED
decision per payee (§30), never inferred. But when a W-9 shows a corporation (C or S, incl. an LLC
taxed as one) invoicing us as a business, the default answer is exempt. File the W-9 on the event
(Files -> W-9 / Tax, vendor set) and record what it says in the note.

## Section 124 — Invoices fit one page down to 80%, then paginate at full size (invoice-doc v19, 2026-11-16)

Keith: a 7-line reimbursement spilling a lone totals block onto page 2 "is silly looking".
`renderInvoicePdf` now lays the same document out at 100/95/90/85/80% and takes the first scale
that is one page. Below 80% (9.5pt body text ~ 7.6pt) it keeps full size and paginates, because a
long invoice should stay readable rather than tiny. It scales the LAYOUT, not the page:
`Page(width, height, scale)` lays out on a virtual sheet (Letter / scale) and writes one top-left
`cm`. Margins and columns derive from that width, so the real margins stay 48pt and nothing is
pushed into a corner. An invoice that already fits is byte-identical to before (tested). The floor
is `FIT_MIN_SCALE` in template.ts.

## Section 125 — Founder money on a fundraiser is SPONSORSHIP, never a donation (253-254, 2026-11-18)

Keith: "Can't call my $1,750 or Come With $150 a donation because that implies it goes to MS
Society, must call it sponsorship to keep it clean." On a benefit, a DONATION reads as money
for the beneficiary. Money the founder (or Come With) puts in to cover production costs is a
sponsorship: `sponsorships` row, tier **`Founder sponsorship`**, kept separate from the paid
sponsors so it never reads as outside support. The DI #1/#2 pattern (`third_party_donations`,
processor `Founder out-of-pocket`) was retired and both rows moved (254). Totals did not move:
every money view sums donations + sponsor cash. `owner_advances` gained
`converted_to_sponsorship` for an advance that is not repaid. Money committed but not yet sent
is a `confirmed` sponsorship, flipped to `paid` when it lands. An outlay Keith paid himself (a
Venmo tip) joins his founder sponsorship and its expense is marked `reimbursed_at` with the
reason written on it.

## Section 126 — Reconcile owner money against the bank export before you close an event (251-252, 2026-11-18)

Three DI #3 entries had been typed in from memory with no bank record behind them, and all three
were wrong. The "$2,000 transfer" was $1,750, and that $1,750 also covered the $500 Champion
sponsorship, so booking the advance at $1,750 counted $500 twice. The Meta ad "paid personally"
was Come With's 10/16 business-card charge, booked a second time. A $29.12 Signal charge was
personal. The Bluevine exports caught every one in minutes. The audit that settles an event is a
tie-out, not a re-read: **money recorded through a processor = paid out to the bank + the
pending payout** (DI #3: Zeffy $3,615 = $2,845 + $770, to the penny). Ask for the exports
before converting an advance or calling a gap.

## Section 127 — An impact-report page is pinned to ONE event by id (255, 2026-11-18)

The DI #2 page loaded `v_public_impact_report ... order by event_date desc limit 1`, the newest
PUBLISHED report, and hardcoded DI #2's figures around it. Publishing DI #3 would have re-skinned
it with DI #3's data. Every report page now filters `id=eq.<event>`, one page per event
(`events/dance-infusion/<folder>/reports/impact-report.html`). The DI #3 page reads every figure
from `impact_report.config` and leaves blank parts off. **A public page never shows a
placeholder** (DI #2's draws "[PLACEHOLDER]" boxes whenever a field is empty). Side effect: DI #2's
survey button had never worked (it read `rows[0].id` without selecting `id`), and the pin fixed it.

## Section 128 — Remove a card-imported cost by soft-delete, and KEEP its external_ref (251-252, 2026-11-18)

`uq_expenses_external_ref` is unique over ALL rows, deleted ones included (no `deleted_at`
filter). A card row that turns out to be personal or a duplicate is soft-deleted with
`external_ref` left in place, so the next import of the same statement collides and cannot
re-create it. Nulling the ref, or hard-deleting the row, quietly invites it back. Write the reason
on the row.

## Section 129 — A venue's "you owe" is a claim; tie it to the venue's OWN sales report (257, 2026-11-20)

On DI #3 night Signal's manager said $500 was owed on the tip guarantee, and it was paid by Venmo.
Signal's own Toast sales summary, read four days later, showed $480.90 in card tips; with $60 cash
that is $540.90 against an $800 guarantee, so $259.10 was owed and $240.90 was overpaid. The same
report showed 39 items / $509 voided: the prepaid drink tickets, rung and voided, so NOT in the
$2,860 net that the bar minimum is measured on. Get the POS summary (net sales, tips, voids)
before settling a minimum or a guarantee, and write prepaid drink tickets into the deal as counting
toward the minimum. Book what was actually paid; correct the words; never book a claimed refund
until it is decided (same spirit as §126's bank tie-out).

## Section 130 — Meeting -> tasks: the shape, and `tasks.created_by` is an ACTOR (256, 2026-11-20)

A meeting lands as `meetings` (event_id, `visibility='team'`, attendee_ids = profile ids) +
`meeting_notes` (`decision` / `note`, and one `action` note per task with `task_id`) + `tasks`
(`source='meeting'`, `meeting_id`) + `task_assignments` (`actor_id`, role `doer` - the common one).
Assignments and `tasks.created_by` take the ACTOR linked to a login (`actors.user_id`), NOT the
profile id; `meeting_notes.created_by` / `meetings.created_by` take the profile. The 256 dry run
failed on exactly that FK, after re-reading had passed it - another case for dry-running even a
data-only migration.

## Section 131 — An outside calendar is a LAYER, never rows in `events` (258, 2026-12-04)

The planner brief said to upsert Google Calendar blocks into "the website's events table". The
dashboard calendar does read `events`, but `events` is also what the P&L, every KPI view, the gap
scan (capped at 60 upcoming events), the pipeline and the public feeds read. ~200 block instances
a month there would have read as 200 events with no revenue, eaten the gap scan's cap and needed a
"not really an event" filter in every consumer. The calendar already has the right seam: LAYERS
(milestones, social, market) each read their own table. Blocks are `planner_blocks` + a 🧱 Blocks
layer. Rule: something that merely has a date and should appear on the calendar gets a layer;
only things we actually run are `events`.

## Section 132 — Writing to someone's Google Calendar: four locks, and "missing" is not "deleted" (258, 2026-12-04)

The planner writes into Keith's real calendars (including his personal one), so every write passes:
(1) a calendar ALLOWLIST in code, checked before any request (`core.assertWritable`), with an FK
to `planner_calendars` as a second lock; (2) a body that can only ever be `{ description }` - no
reminders, times or recurrence are expressible; (3) the INSTANCE id, never the series, with
`sendUpdates=none`; (4) the `planner_key:` line must survive (`assertKeepsKey`). The decoration
must round-trip: strip(build(base)) == base, and removing the last task restores the description
exactly. Sync: an instance absent from a windowed list may have MOVED OUT of the window, which
looks identical to a delete - ask Google for that one id before flagging it, flag (never delete)
so its tasks survive, and never judge deletions from a partial read (same rule as §92's prunes).
All of it is tested without Google: an in-memory supabase-js subset + a fake Calendar API
(`engine.test.ts`) - the pattern for any integration whose credential Keith has not provisioned yet.

## Section 133 — New Google Cloud orgs block service-account keys; for a single-owner tool, sign in instead (260, 2026-12-04)

comewith.org's Google Cloud organization enforces `iam.disableServiceAccountKeyCreation` by default
("Secure by Default"). Keith held Organization Policy Administrator, signed out and in, and still got
"key creation is disabled". A service-account key is also the credential Google most wants people
to stop downloading. For a tool that acts as ONE person, the better shape is an **Internal** OAuth
app (Workspace-only, no Google review, and not subject to the 7-day refresh-token expiry that bites
External apps in testing): one consent click, a refresh token kept in Supabase **vault** behind
service-role-only functions, and a callback that refuses any account but the owner's. Also: a sync
that cannot authenticate must surface as FAILED, never as "ok, no blocks" - that bug existed until
v4 (a thrown calendar read never reached `report.errors`).

## Section 134 — A syntax check is not a page check: run the UI e2e (2026-12-04)

Two "OK"s today proved nothing. (1) `node --check` passed a `planner.html` that threw on load: the
header label read `days[6]` after the range became 5 days. Only `scripts/e2e_planner_ui.mjs` (the real
page in headless Edge against a fake backend) caught it. (2) A one-line extract-then-check printed
"OK" against a STALE `.mjs` because the extraction step had failed on a Git-Bash path, and the check
ran on the previous file. So: delete the extract before re-creating it, pass paths as arguments,
and for any page with an e2e harness, the harness - not the parser - is the gate. Same day, the
heredoc-escape trap (CLAUDE.md) bit three times more: `\n` in dashboard JS became a real newline,
`\t` in a Windows path in a doc became a tab, and the sentence recording those two was itself
mangled the same way when first written. Write anything with backslashes through the editor tools.


## Section 135 — A feed's re-push must not re-decide what the site has curated (ingest-finance v21/v22, 2026-12-07)

The planner sends every Come With row on every push, and `ingest-finance` S0 updated matched rows
in place with the sender's whole record. The sender only knows its card feed: it sent
`funded_by='owner'` + `event_na=true` for every row, so the first push of the day reset 16 Hulaween
rows that the site had filed as Consulting (`business`) and against an event. Restored from
`audit_log`. Rule: once a row is event-linked or settled, the site owns its classification
(funded_by, event_na) and its wording (vendor, category, description); a refresh may only update
what the feed is the authority on. Tested both ways (a row with no event still takes the sender's
funded_by).

## Section 136 — "Add a ledger = audit every writer" includes the nightly jobs (261, 2026-12-07)

244 added the `consulting` ledger and audited the dashboard's selects, but the nightly
`autolink_data()` derived the ledger from the event's series with a two-way CASE (DI or Come With),
so every night it moved Consulting's rows back to `come_with`, silently. A value set by a person is
not safe while any scheduled job derives the same column. Grep the functions (`pg_get_functiondef`),
not only the UI, when a column gains a value.

## Section 137 — A cash view must count money by the account it left, not by the books it is filed on (262, 2026-12-07)

`v_cash_position` filtered spend by ledger, so the $150 DI #3 Meta ad, paid from Come With's
Bluevine but filed on the DI books, never left Come With's cash: the reserve read $150 above the bank.
Cash follows `cash_source`; the ledger says whose cost it is. 262 adds bank-paid DI rows with an
import hash (so hand-entered DI costs paid from the DI account are not double-counted). The reserve
now ties to Bluevine to the cent, which is the check.

## Section 138 — Simplifi exports leave out Excluded transactions (2026-12-07)

Keith marks work charges "Excluded" in Simplifi so they stay out of his personal budget, and every
Simplifi export omits them. Seven rows ($19,527: the $13,697.90 B&H replacement rig, the DJM-V10,
two JSD Drip payments) were invisible to the import, so the books looked complete when they were
not. Rule: when something Keith remembers is "not in the export", ask for an export of the Excluded
rows before concluding it was paid another way.

## Section 139 — Who owns it decides the books: gear is Keith's (Consulting); Dance Infusion is ELA's (2026-12-07)

Keith's calls. (1) The gear belongs to Keith, not Come With LLC; it sits with his sole proprietorship
(the `consulting` ledger) and is rented to the LLC. With a single-member LLC the rent is a wash for
tax, but it keeps ownership clear if Martin/Henry/Janelle ever become members. (2) Dance Infusion's
money flows through the Emerging Leaders Alliance, so for tax it is ELA's fundraiser: the site's
`dance_infusion` ledger is an operating book for running the event, not a Come With tax book, and
Keith's own money into it is a possible charitable gift to ELA (pending its 501(c)(3) status and an
acknowledgment letter). The site's "founder money = sponsorship, never a donation" (§125) is a
display rule for the benefit's pages; it does not decide the tax treatment.

## Section 140 — The team sees WHEN, not WHAT ELSE: one function is the window into a personal planner (2026-12-07)

Planner tables are owner-only because a person's own calendar is in them. Keith wanted everyone to see
when a task is planned next to its due date. Rather than loosening RLS, `planner_task_plans()` (263,
security definer, admins only) returns exactly: who, the block's title, start/end, outcome - for real
blocks (`planner_key`, not deleted) holding Come With tasks. Context events can never appear. A
function rather than a view, because a definer view over owner-RLS tables is what the advisor flags.
Only the block's owner moves or removes a plan, through the edge function, so their Google checklist
changes in the same request.

## Section 141 — Google is a home for a block, not a requirement; and one calendar per person (2026-12-07)

264 makes the planner work with no Google at all: a series (title, weekdays, times) is materialized
into `planner_blocks` by the function (`source='local'`). Pushing a series to Google is the planner's
only INSERT, one recurring event with fixed fields and reminders off, and from then on Google is its
home (the planner refuses to edit or delete it). The Google instance at the same start ADOPTS the
local one; past local instances are never touched because they are history. The calendar lock moved
from a list to a rule in code: Keith keeps his four calendars; everyone else may touch only the
calendar whose id is their own @comewith.org sign-in. No picker, no shared calendars - the smallest
scope that does the job, and the one that cannot collide with another person's planner (calendar ids
and instance ids are global keys).

## Section 142 — "Worked on" is a fact about a block, so it must survive the carry (2026-12-07)

Carryover used to MOVE the link, which erased the block a task had been worked in. Keith wants to
know how many blocks a task took. So ◐ (`outcome='worked'`) keeps the link where it is and carrying
COPIES the task to the next block. Two consequences had to be handled or the feature lies: a past ◐
link is history, not a plan (`planLinks()` - otherwise "planned" filters and the board show a stale
date), and a link is resolved once the task sits in a later block (`carriedOn()` - otherwise the
"ended with open tasks" prompt repeats forever).

## Section 143 — One planner per person, and the other company gets a copy, not a second planner (2026-12-08)

Keith plans Come With and JSD Ops in time blocks. JSD first got its own planner (a copy of this page), which would have meant
a second Google connection and two places his week lives. Instead his planner stays HERE (already on his Google Calendar) and
JSD is a task SOURCE: the `jsdops` adapter reads and edits JSD tasks through JSD's own functions, as Keith, with a key JSD issued
(JSD stores only its hash, so JSD can turn it off without touching this project). JSD still needs to SHOW his blocks (its
Planned column, calendar, who-planned-what for Juicy), so this planner sends a read-only copy after every change. Rules that
fall out: one home per block (the copy is never edited over there); the key is one person's login, so only the site owner's
planner may use it; and the copy must never fail a planner write (JSD down = `jsd_mirror.ok=false`, the next sync catches up).

## Section 144 — A release scheduled on SoundCloud only holds if the site's go-live is not earlier (2026-12-10)

Since Ep 9 the radio mix's public release is scheduled on SoundCloud itself (`ops.radio_sc_autopublic = false`), so
`radio-publish-due` deliberately leaves a private track alone and, if the embed is not live yet, waits up to 120 minutes
rather than publish a page with a dead player. That wait lives only in the EDGE function. The backstop cron calls the SQL
`radio_publish_due()`, which publishes everything past `scheduled_go_live` on its next tick with no SoundCloud check at all
- correctly, because the backstop exists so a broken function can never hold a drop. The two together mean the grace
window protects nothing when SoundCloud's release is later than `scheduled_go_live`: the page goes up within 15 minutes
with an embed that 404s, which is the Ep 1 failure by another route. Found on the Ep 10 dry run (12/10): SoundCloud
private, "left alone", go-live 3:00pm ET. Rule: when SoundCloud owns the release, set `scheduled_go_live` at or after the
SoundCloud release time and compare the two before every drop. The backstop is not to be taught to wait - a backstop that
can be held is not a backstop; the fix, if one is wanted, is the go-live itself following the SoundCloud schedule.

## Section 145 — A posting is tracked once, on the Social Calendar; a task is production; a milestone is a public posting (2026-12-11)

Keith's YouTube growth plan arrived as 56 tasks, seven per episode on top of the six the radio run already made. Loaded as
written, every episode carried a poll, a teaser, three Shorts and a recap as TASKS while the same posts also sat on the
Social Calendar as cards - the same thing tracked twice, in two places that can disagree. Keith cut it to four tasks per
episode (tracklist final, record, render + schedule, post + Premiere). Rules that fall out: a public posting other than the
drop itself lives ONLY as a Social Calendar card, and the generator creates those cards (`RADIO_SOCIAL_RUN`) rather than
tasks; a calendar milestone is a PUBLIC POSTING ONLY - production steps stay off the grid; and nothing becomes a task that
the platform already notifies about (comment replies, the Premiere chat). Because the postings left the task layer, the
calendar's Social layer is on by default, or the grid would show one posting per episode and hide the rest.

## Section 146 — db.py recognises a dry run only by `rollback;` on a line of its own (2026-12-11)

Testing 266, a check query was put on the same line as `rollback;`. The transaction still rolled back, but `db.py`'s
dry-run detector (`^\s*rollback\s*;`, multiline) did not see it, so it RECORDED `266` in `applied_migrations` as applied
- the most dangerous direction for that table to be wrong. The real apply overwrote the row minutes later, so nothing
lasted. Rule: in a dry-run copy, `rollback;` stands alone on its line; any verification query goes on the line(s)
before it. And read the `[db.py]` line after every dry run: "dry run detected - NOT recording" is the only good answer.

## Section 147 — An event moved between calendars leaves a tombstone on the old one (2026-12-14)

Keith moved the recurring Dev block from Consulting (now "JSD Consulting") to a new "Dev Work" calendar. Google keeps an
event's ids across a move, but the OLD calendar keeps listing every edited instance as a `cancelled` item (the sync reads
with `showDeleted=true`). The sync acted on the tombstone the moment it saw it: whichever calendar was read first flagged
the block `deleted_in_gcal`, and the live copy on Dev Work was then discarded as a "dupe". The 3 Dev blocks holding tasks
read as deleted in Google for four days while sitting on Keith's calendar. Fix (`block-planner` v11): tombstones are
applied only after every calendar is read, and never to an id seen live anywhere; a dupe means two LIVE copies. Rule: a
`cancelled` row from one source is evidence about that source only - it cannot outrank a live sighting elsewhere.
Adding a calendar = `core.ts ALLOWED_CALENDARS` + a `planner_calendars` row (268 is the worked example).

## Section 148 — An outside DJ's business lives beside Come With's books, never inside them (2026-12-20)

The DJ booking tool (269-274) is the first time someone outside the team writes data into prod. Every DJ table
(`dj_bookings`, payments, contacts, files, invoices, settings) is OWNER-only (`owner_user_id = auth.uid()`), writes also
need `dj_is_artist()`, and all are anon-revoked and listed in the anon sweep. None is joined into `events`, the P&L or a
KPI view: a DJ's fee is not Come With revenue, even when the gig was a Come With event (Keith's 2026 history, 271,
carries `come_with_event_id` as a link, not as money). The tool is unlocked by an actor link (`actors.user_id`), not by
role, so a DJ login stays `customer` and gets nothing else. Paid is derived from payments; a null fee is "not set".

## Section 149 — An artist's contacts are their own; Come With's people are copied in, never browsed (2026-12-20)

Keith asked for a contact list "based on our actor model" and to pick a back-end person (Andrew Krolikowski, a GUEST,
not an actor) as who booked him. Giving artists a read on `actors`/`guests` would hand every outside DJ Come With's
customer list. So `dj_contacts` copies the actor SHAPE but is owner-only, and the only door to Come With's people is
`dj_search_cw_people()` (274): security definer, empty unless the caller is an artist AND `is_admin()`, 12 rows, name/
email/phone/instagram. Picking one COPIES it into the artist's list with `cw_actor_id`/`cw_guest_id`; nothing writes
back. The seed (273) keyed contacts on NAME, not email: Frick Frack BlackJack and JSD Drip share an inbox.

## Section 150 — One invoice renderer for two products, shared by file list, not by copy (2026-12-20)

Artist invoices (`dj-invoice`) needed the same PDF and totals as Come With's (`invoice-doc`). A copy of template.ts +
pdf.ts would drift (the money maths already lives twice, in SQL and TS - §invoicing). Edge functions deploy one folder,
so `deploy_edge_function.py` now reads an optional `shared.txt` (paths relative to supabase/functions, shipped under
their basename, a missing file or a name collision fails the deploy). Change the template in invoice-doc and redeploy
BOTH. The artist's name fills `biz_name`, so nothing prints "Come With" except the footer credit. Sending is the
artist's button; the email is "<Artist> via Come With" from FROM_EMAIL with reply-to the artist.

## Section 151 — "Link my Google Calendar" is a feed today, two-way later (2026-12-20)

The planner's Google OAuth app is Internal (comewith.org accounts only), so an outside DJ cannot sign in with it, and a
public app needs Google verification. `dj-calendar?t=<calendar_token>` serves the bookings as ICS (Google subscribes
via `calendar.google.com/calendar/r?cid=webcal://...`, refreshes every few hours). It carries status, event, venue,
times and the contact's name only - never fees, emails, phones or notes, because a calendar is shared and synced far
more widely than the tool. The token is the credential and can be rotated. Two-way sync is parked behind verification.

## Section 152 — Scripted planner changes go through block-planner with the `sb_secret` key (2026-12-20)

To log the day's work on Keith's blocks, the legacy service_role JWT answered 401 from `block-planner`; the project's
`type: secret` key (from `/api-keys?reveal=true`) is what the function compares against, and with it single actions
run as the site owner. Use `assign` / `set_outcome` there - they rewrite the Google description through the engine
(§132) - rather than inserting `planner_block_tasks` rows directly, which would leave Google stale until a sync.

## Section 153 — An artist sees only money paid TO them; a contractor confirms receipt (2026-12-21)

271 loaded what clients paid Come With into Keith's bookings as if the artist had been paid ($361, $1,200, $125, $225).
Keith: artists must never see Come With's revenue. 277 removed those rows; a booking's payments are now only Come
With's PAID expenses to the artist's actor on that event (synced by trigger). Keith then added: it must not drop to $0
by itself, "we need to treat contractors properly". 279: Come With paying writes an UNCONFIRMED payment carrying Come
With's method and note; only the artist's "I received it" counts it (and pays the invoice); "Not received" writes the
dispute back onto the expense. A client delete or edit of such a row is refused by the guard.

## Section 154 — Founder event work is contractor pay, billed through the DJ tool (2026-12-21)

Keith: whenever a founder works an event they bill Come With for it as a contractor, so the cost sits on the event and
Come With's profit is not inflated. The DJ tool's "bill to Come With" (276) is the door: one Contractors expense per
invoice, `external_ref 'dj_invoice:<id>'`, ledger by series. Berky's actor is 1099 `due`; whether a 1099 is needed
between Keith and his own LLC is the accountant's call, not inferred.

## Section 155 — An admin's session must not become the owner of an artist's row (2026-12-21)

The dj_* guards re-stamp `owner_user_id := auth.uid()` so a client can't write as someone else. But Come With's
dashboard writes (marking an expense paid, putting an artist on a lineup) run in an ADMIN's session and create or touch
rows that belong to the artist - the re-stamp would hand them to the admin. Every sync path sets the transaction-local
`dj.cw_sync` and the guards keep the artist as owner under it (277, 279, 283). Smoke tests as another admin must use
literal ids: RLS hides the artist's rows from that session, so a subquery silently returns nothing.

## Section 156 — Synced fields yield to the artist; sync triggers never fail the host write (2026-12-21)

283 copies lineup/event data into the artist's booking. A later Come With edit overwrites a field only while the booking
still holds the value Come With last gave it (`is not distinct from old.x`), so an artist's correction is never
clobbered and no "edited" flags are needed. The triggers run inside the dashboard's own lineup/event saves, so each
catches its errors and raises a WARNING instead: a DJ-tool problem must never stop Come With editing its own event.
Removal from a lineup cancels an unplayed booking with a note; it never deletes (payments/invoices may hang off it).

## Section 157 — The artist tool keeps a history by trigger, and "why" is a code, not prose (2026-12-21)

Keith: every change recorded and timestamped, with defined reason codes where it makes sense (declined is the example).
`dj_activity` is written ONLY by an AFTER trigger on the five dj tables (clients cannot insert), so nothing can change
without leaving a row, and the trigger swallows its own errors so history can never block the change. Reasons are codes
enforced by CHECK (labels in one JS map), required in the UI for declined, cancelled, void and not received; "Other"
requires a note. A code can be counted later ("why do I decline?"); free text cannot. `by_cw` separates Come With's
writes from the artist's; a security-definer RPC acting for the artist must say so (`dj.by_artist`), or the borrowed
`dj.cw_sync` flag makes the artist's own action read as Come With's.


## Section 158 — A hand-off is a trigger, a twin is one transaction, and a move needs Keith's word (2026-12-21)

Social Calendar v3 (288). Three rules, each placed where no client can skip it:
- **The "reel ready" bell is a DB trigger on `asset_attached_at`**, which is itself stamped by trigger whenever
  `asset_url`/`asset_path` change. Janelle attaching from any surface (editor, a script, a future upload page) rings
  Keith; a client-side `notify()` would only ring from the one screen that remembered to call it. The trigger swallows
  its own errors - a bell must never fail her save - and does not bell Keith for his own attach.
- **The YouTube Short twin is `social_make_youtube_short()`, security INVOKER**: the insert and the back-link are one
  transaction, and a second press returns the existing twin. Two client calls could leave a twin nobody links to.
- **`update_post_meta` is the connector's only write past `drafted`, and its gate is a flag, not a role**: Claude has
  one identity, so "Keith agreed in chat" can only be asserted (`keith_approved: true` + a reason) and made visible:
  a note on the post, old -> new in `connector_log`, and a bell to the owner for every approved/scheduled move. Never at
  `posted`; never stage, account, captions or results (schema `.strict()`, rule code, and `META_WRITABLE`).
- Backfills by TITLE won over the hidden `channels` array: channels is reliable only on the 39 rows 265 seeded (the
  YouTube plan) - 42 live rows hold `{}` and 12 radio cards `{other}`. Where both exist they agreed 39/39. The
  "everything else -> Janelle" rule was narrowed to rows with NO owner: a backfill must not reassign a person's choice.
- Storage: the project's global upload cap is **50 MB** (Free plan; `config/storage fileSizeLimit`), whatever a bucket
  says - `event-photos` claims 200 MB and cannot deliver it. Reels over 50 MB go in as a Drive link.

## Section 159 — Ownership follows the platform; one item may have two owners (2026-12-21)

Keith: "keep YouTube and IG distinct because I own YT ... for posting an episode there is a YT/SC post and an IG
post, so if it's one item on the calendar we are both owners." So a two-platform item is not "owned by whoever
made it": `owner_id` is its YouTube / SoundCloud side (always Keith) and `co_owner_id` its Instagram side. That
keeps the platforms distinct on the badge (▶K ◎J) while the calendar shows one entry. The episode drop used to
be TWO entries (Janelle's planned IG release + the 📻 card Go live inserted); the card's two creators (SQL + TS)
now call one SQL function that folds into the planned item, so there is a single copy of the rule as well as a
single entry. History was retagged (📻 cards = the YouTube side) but never merged: posted items keep their
own results. Same-day recaps (IG carousel + YouTube Posts-tab) were left as two items pending Keith's word.

---

## Section 160 — An artist's money sits on the GIG's date, and a gig with nothing paid is still a row (2026-12-21)

*(Merge note: written as a second "§158" the same afternoon another session published §158 (social hand-off), which
CLAUDE.md already cites. That one keeps 158; this became 160. Nothing referenced this one by number.)*

The Money screen grouped by when money MOVED (paid_on, cost_date). Two failures, both reported by Keith on his own
data: Vampire Ball's per-diem, typed on Dec 21, showed in December with no revenue beside it; Refuge (invoiced, unpaid)
vanished entirely, because only money that had moved was listed. Keith's rule: each event's revenue and cost logged on
the same date. So `gigMoney()` values a gig (fee, else invoiced, else paid) and everything tied to it is placed by the
gig's event_date; only business costs use their own date. The rows come from the GIGS, not from the money - a list
built from payments can never show what has not been paid, which is exactly the thing an artist is chasing.

---

## Section 161 — Two sessions on ONE machine collide on numbers too; the recorder now refuses (2026-12-21)

§81 and the 2026-08 record repair were cross-MACHINE collisions. This one happened on the desktop alone: two Claude
sessions (DJ tool, social calendar) each took 288 and 289 within minutes of each other, and both took §158. Every
step each session ran was individually correct - each pulled, each applied, each recorded - and prod ended with all
four migrations applied and only two of them in `applied_migrations`, because the record is an upsert keyed on the
number: the second file silently overwrote the first file's row. Nothing broke; the record lied.

The repair followed the precedent: the numbers already published and cited (social 288/289, social §158) kept them;
the newcomers were renumbered to the next free (DJ 292/293, §160) with a merge note in each file; the overwritten rows
were restored with their committed sha256 and an applied_at INFERRED from the commit, said so in `note`. And the fix
"if this recurs" is now in: **`db.py` refuses, before running anything, a migration whose number is already recorded
under a different filename** (exit 2, "Nothing was run"); re-applying the same file and every dry run still pass.
`DB_ALLOW_NUMBER_REUSE=1` overrides. A check that only warns after the apply is a log line; one that stops first is a gate.

---

## Section 162 — "No fee" is a decision with a reason; a tag on a gig is never money (2026-12-21)

A blank fee meant two opposite things - "not agreed yet" (chase it) and "played for free on purpose" (stop asking) -
and the tool could only nag about both. `no_fee` + a REQUIRED reason code (favor, promo, own event, benefit, showcase,
practice, other; CHECK in the DB, REASONS.nofee in JS) makes the second a recorded decision: $0 earned, nothing owed,
no prompt, and the reason counts later ("how many free gigs were promo?"). The 16 pre-existing $0 fees were NOT
back-filled with a guessed reason - a reason is the artist's claim, not ours.

People tagged on a booking (`dj_booking_people`) and social links (`dj_booking_links`) are context, not money: a tag
never becomes a payer, and the tagged contact must be the artist's own (a trigger checks the contact as well as the
booking - RLS on the child row alone would let a guessed id point at someone else's contact).

---

## Section 163 — A response time is only honest if silence counts; a match is only automatic if it identifies (2026-12-21)

**Response = the first thing the user can SEE** (a team reply, or the note marked done), stamped by the database.
Assigning a note is not a response. A median over answered notes improves when hard notes are ignored, so
`within_24h_pct` counts a note unanswered past 24 h as a miss, and the tiles show who is still waiting. No notes = blank,
never 0. Turning a USER note into a task no longer closes it: they would read "Done" before any work was done.

**Import matching** links by itself only on the same email, phone, or exact name with nothing contradicting it (two emails,
two cities). Similar names are offered, never applied: a wrong link moves a gig's money onto somebody else. New contacts
are pinned to their group as soon as they exist, so re-running an import that failed halfway does not add them twice.

**"Public" for a venue is a claim about the source, not the row.** The venues table mixes public listings with places typed in
for clients (one looks like a street address), so the artist list needs a public listing or a person's say-so, and never
returns contact_* or notes. RA identity came from the EVENT we already held (event -> its venue id), not a name search.

---

## Section 164 — "Blocked for anon" said nothing about the people who signed in (298, 2026-12-23)

Every sweep asked what the PUBLIC could read. But a view runs as its owner, 013 grants it to `authenticated`, and a radio
listener's free signup IS `authenticated`: P&L, cash, capital and 1099s were one API call away, and three public views accepted
writes from anyone. The DJ tool's own RLS was right; the hole was beside it. Now every internal view carries its own gate and
`check_signed_in_exposure.py` reads as a DJ, a listener, anon and a staff member with no financials. Test the least-trusted person
who can log in, not only the one who cannot. Finance reads were never logged, so past viewing cannot be ruled out.

---

## Section 165 — Who sees money is a fact about a person, not a role (299, 2026-12-23)

Janelle is staff and a 5% stakeholder (sees everything, manages nobody); Henry runs operations (sees none, not even released
events). No role ladder orders those two, so `profiles.financial_access` = all / released / none sits beside the role. Numbers
inside operational records (fees, gear cost, quotes, guest spend) stay visible to ops on purpose: Keith's call. The gate binds the
app, not the project: a machine holding `.env` keys is outside it.

---

## Section 166 — What gear is FOR is data; what a rig NEEDS is a rule (300-301, 2026-12-23)

Search by name could never answer "everything for a CDJ". Tags (`used_with`, `part`, `pieces`, `signal_in`) say what a piece is for;
`assets/gear-needs.js` turns the gear on an event into a list of what is short. Cables that belong to one unit are bundled to it;
speaker power and XLRs are a counted pool. The rules came from Keith and the exceptions were physical: a single Wave 8 takes two
XLRs, the KRK takes 1/4 inch. Adding a device can create a need, so filling repeats until a pass adds nothing. Hiding "wishlist"
items hid cables that had been loaded at real events: check what a status is actually used for before filtering on it.

---

## Section 167 — Ask what the words mean before modelling them (302-304, 2026-12-23)

I built three stages (loaded in, loaded out, returned) because "load in" means arriving at the venue in most of the trade. Keith's
LOAD OUT is leaving for the show and LOAD IN is coming home: two. The old `loaded_at` ticks meant "loaded for the show", so 304
copied them to load-out and retired the column rather than reinterpreting it in place.

Also: damage is not a return (302 said it was; 303 fixed it). A report is its own row (`equipment_reports`), because a flag on the
assignment vanishes when it is cleared or the item is removed. A mass update writes only ticked fields, so blank never means
"clear" by accident, and counts the rows that came back, because RLS drops a refused row without an error. `TODAY()` is UTC and
turns over at 7 PM in New York: during a show, use `localToday()`.

---

## Section 168 — A call to action is fitted to the platform's real buttons, measured, not assumed (Ep11, 2026-12-24)

The first subscribe frame was drawn where YouTube's watermark "usually" sits, and the end screen where its elements "should"
go. Keith's Studio screenshots showed all three wrong: the watermark is a ~40-60 px square tight in the corner that rises when
the player controls show, and Studio's "1 video, 1 subscribe" puts the video bottom-left and the circle far right, smaller
than our frames, with thumbnails that covered our labels. Re-fitted from the screenshots (kept in `Episode 11/Youtube_Conversion/`),
labels moved outside the frames. A burned-in graphic is not clickable; it only points. So it must point at the exact spot, and
the only evidence of that spot is a screenshot of the real player. The watermark is one channel-wide setting and does not show
on a private / unlisted / still-processing video, so "missing" before the Premiere is not proof it is off.

---

## Section 169 — One pointer decides what is public; the gallery only offers choices (305, 2026-12-25)

Keith wanted several covers per episode and to choose the one on the site. The obvious model, an `is_active` flag on each image, is
a second copy of a fact `sc_playlists.cover_url` already holds, and two copies drift. So `radio_episode_art` stores images only and
"On the site" is DERIVED (the row whose url equals `cover_url`). No public reader changed. A trigger keeps every cover that
reaches `cover_url`, whoever set it, and swallows its own errors so it can never fail an episode save.

A choice is only real if nothing else overwrites it: linking a SoundCloud mix wrote SoundCloud's artwork over the cover in two
places. The first fix read `pl.cover_url` from a select that did not fetch it, so it would have been undefined and changed nothing.
When a guard reads a column, check the select that feeds it.

Uploads are re-encoded through a canvas, which turns print-colour (CMYK) files into sRGB; the exact upload is kept separately
(`original_path`) because "Original" must not hand back a converted copy. A headless browser on virtual time never finished
decoding the test image; drive image tests in real time and have the page report back.

---

## 170. One contact with parts beats one contact per combination; and an open tab is an old version (2026-12-26)

The first outside artist asked for "Elsewhere Chatroom" as a venue, a company as the booker, and several people at one company. All
three were the same gap: the DJ tool kept person, company and venue as unrelated contacts, while the back end already had people at an
organisation (`actors.org_id`) and venue contacts. 306 brought the back end's shape over (same field name, same function list) instead of
inventing one, and gave stages (`rooms`) to both sides, because neither had them.

**Comp stayed a decision, not a payment type.** 293 already made "no fee" carry a reason; a second way to say it would have let the two
disagree. The box offers it, the old field stores it.

**The import bug she reported was already fixed.** Contact matching shipped an hour before her import, and her tab had been open since
before that. So the likely cause (inferred, not proven) was a stale tab, and the fix is for the page to check its own files' fingerprint and refuse to import when old.

**Sort before a tie-break.** The end-to-end test failed on its second run only: rows came back in random-id order, so "which spelling
came first" changed each time. Ordered by gig date, it cannot.

---

## 171. A default tick is an answer nobody gave; and "UPDATE OF" does not see what a trigger wrote (2026-12-26)

Every new contact in the DJ tool started with "promoter" ticked. Keith added a festival's vendor coordinator and got a promoter, because
the form had answered for him and offered nothing better. The boxes were also one list for people, companies and venues. Now the list
follows the kind and starts empty; a role is only pre-set when the screen already knows it (the "who booked you" box, the "who pays" box).

`create trigger ... after update of company` fires on the columns in the statement's SET list, not on columns a BEFORE trigger changed.
Linking a person to a company set only `org_id`, so the names printed on their gigs never refreshed (306). List the column the CALLER writes.

Dry-running the copy of Berky's people showed one missing: a person who shares the company's email was taken for the company.
Read a dry run for who is NOT there.

---

## 172. Writing to a shared record on someone's behalf signs their name to it (308-309, 2026-12-26)

An artist's stage names now reach our `venues` row through a trigger. The update ran inside the artist's request, so the venue's audit
trigger recorded them as the actor, and `audit_log.actor_id` has no ON DELETE: that login could never be deleted again. Nothing failed at the
time; the e2e found it because it deletes its own artist and counts what is left. Keep that last check in any test that makes a login.

Shared data an outsider can write needs three limits: which rows (public venues only), which fact (the stage name), and a way back (who
added it, so their typo is theirs to fix and never overwrites ours).

---

## 173. Outside input to a shared record is a request, not a write (310, 2026-12-26)

308 let an artist's stage name land on our venue at once, with limits and a way back. Keith's answer was simpler: queue it, a person decides.
That also removed the hardest parts of 308: no undo rules for approved stages, and no audit workaround (309), because the admin who approves
is the one who makes the change. Build the queue first when someone outside the team writes to something everyone sees.

A queue needs three things or it rots: a bell, a remembered "no" (or every save asks again), and the asker not being blocked while it waits.
The test approves inside begin/rollback, so it proves the real path without ever touching the real venue or signing Keith's name in the audit log.

---

## 174. A note without its result, under someone else's name, is a note the person never sees (311, 2026-12-26)

The first log of Kristen's feedback was ten rows under Keith's login, with "Kristen:" in front and "Done: ..." glued to the text. It read fine
to us and was invisible to Kristen. Three separate facts need three separate places: who raised it (`created_by`), what they said (`note`, their
words) and what came of it (a reply). Put together, only the person typing can use it.

Two smaller ones. A `<button>` inside a `<label>` becomes the control the label points at, so a help icon there takes over its field: use a span
with a role. And `textContent = ...` on a heading wipes any icon inside it, so an icon for a heading the page rewrites goes after it.

A header with one more button broke every phone screen by 13px. The e2e's "fits a phone" check caught it; keep that check on every tab.

---

## 175. A merge reads its links from the catalogue, and its preview is the merge itself (312, 2026-12-26)

Forty foreign keys point at `actors`. A hand-typed list would have been right for a week. `merge_actors()` loops over `pg_constraint`, so a new
table is covered the day it is made, and a unique key it does not know about fails the whole merge loudly instead of losing a row. What the
catalogue cannot see (artist_ids arrays, `files.subject_id`, ids inside `recap_videos`) is the only list kept by hand.

The preview is the same function with `p_check`, not a second query that counts. And the test that found the most confidence was not the tidy
pair: it was folding every real actor without a login into one, inside a rollback, then checking the money totals had not moved.

---

## 176. One minutes box, two meanings: the state of the row says which (2026-12-26)

The planner's minutes box was built as an estimate and Keith was using it as a time log. Nothing needed migrating: minutes on a block a task is only
planned in are an estimate, and minutes on a block it was worked on (◐) or finished in are the log. `timeLogged()` adds up only the second kind and says
how many sessions have no time, rather than adding them as 0. Carrying a worked task forward used to copy its minutes, which would have counted the same
hours twice the moment anyone added them up; the next block now starts empty. Totals from before today can still hold such a copy.

A render on `change` swaps the DOM between mousedown and click, so "type minutes, press ◐" lost the click. The value is now taken at once and the
re-render waits 250 ms. The e2e does exactly that sequence.

---

## 177. A test stand-in must be as strict as prod, or it passes the bug (313-314, 2026-12-28)

All 128 local rental checks passed and Mark paid failed on prod. The new `rental_tax_log` was keyed by `agreement_id` with no `id`; the audit trigger reads
`row_id` from `id` or `key`, and prod's `audit_log.row_id` is NOT NULL. The test's hand-written `audit_log` had left NOT NULL off. The migration dry run could
not see it either: creating a table does not insert into it. Income, tax and the paid stamp are one transaction, so it failed with nothing half-written.

So: copy constraints as well as columns into a stand-in, dry-run the new FUNCTIONS and not just the DDL, and press every button once live.

---

## 178. A public signature is an offer, not a booking (313, 2026-12-28)

Anyone can sign the public rental form, so it holds no gear; otherwise a stranger could block every CDJ for a year. Gear is held by a form we sent, or by our
countersignature, which re-checks the dates. If we change the money after they signed, that is a new agreement for them to sign, never an edit to the old one.
An exemption is applied only from our side for the same reason: anyone can type an exempt customer's email.

Tax collected is the state's money, so it stays out of income and out of the cash view, and the filing total goes by date paid.

---

## 179. Money between two of Keith's own books is booked twice, and marked (315, 2026-12-28)

Come With owes Come With Consulting 80% of a gear rental. Each book needs its own side: a cost here, income there. Added together, $440 would then show as both
income and a cost, which looks right in profit and wrong in revenue. So both rows carry `internal = true`, each book keeps its row, and only a total across books
leaves the pair out. The marker is on the row, not worked out from category names, so a new report has one thing to check.

---

## 180. Split a payment by what is still owed, not by a percentage of itself (315, 2026-12-28)

A part payment is spread over gear, delivery, work and tax in proportion to what each still has left, in whole cents, and the last payment takes exactly what
remains. Rounding a fixed percentage each time leaves a cent stranded on one line forever, and the rental never reads as paid. The owner's share is worked out on the
running total and the difference is booked, for the same reason. 400 random splits are checked in the test.

A refund never edits what was already paid out. It takes back what is unpaid and flags the rest, because the money is really in someone's pocket.

---

## 182. "Send it for me" and "open it for me" are different promises (319, 2026-12-30)

(181 is held by the parked branch `filming-editing-316`.) Artists wanted to email from the tool through their own provider. Three ways: we send with their reply-to (invoices already do),
we connect their mailbox with Google / Microsoft sign-in, or we open a filled-in message in the mail they already use. The third needs no review, no stored token and works for every
provider, and the mail sits in their own Sent folder. Its limits are said on screen: a web link cannot attach a file, and we cannot see whether they pressed Send. Real sending from a
connected Gmail means Google's sensitive-scope review and a 100-user cap until it passes: revisit it when the tool has more artists.

An export button at the bottom of one screen is the same as no export button. The first tester asked for a feature that had been live for nine days.

Do not run the prod sweeps beside the browser test: the database refused a connection in the middle of the test's cleanup and left a throwaway login behind.

---

## 183. Publishing a record publishes everything in it (320, 2026-12-30)

`v_public_impact_report` returned the whole `events.impact_report` jsonb. The page drew ten fields; the API handed over all of them, so DI #2's bank balance and reconciliation notes sat
in public for six months, and every sweep passed because the view is MEANT to answer 200. A public view over a jsonb column lists the keys it gives out. The sweeps test who can read, not what.

**`hidden` loses to any class that sets `display`.** The homepage showed an empty "Next up - Get tickets" card whenever no event was public. Public pages now carry `[hidden]{display:none!important}`.

**Netlify rewrites `<a>` tags on deploy** and mangles quotes inside an inline style (`style="font-family:'DM Mono'"` arrived broken). Links are styled with a class. Local and live HTML differ, so check live.

---

## 184. Same file name is a hint, same bytes is proof (321, 2026-12-30)

DI #1's gallery was DI #2's, uploaded twice. Keith remembered DI #1 photos in it and asked for confirmed duplicates only, so the test was storage's own checksum and size on every file: 251 of 251 equal.
The migration deletes on that match and stops if the count is not 251. `file_hash` could not have told us: it is empty on that upload.

**Cutting a function out with "up to the next comment" takes its neighbours too.** It removed two helpers from artist.html; `node --check` passed, and only opening the page caught it.

**Pages that fill themselves in with JavaScript have no link preview.** An edge function that answers robots only fixes that without slowing anyone else's page down.

## 185. A data tool loses things quietly in the steps after the download (2026-12-30)

The DICE pull was fixed on 12-29 and still artists were missing. Each cause was a later step that failed without saying so:
- **An artist row holds ONE date.** Loading `ra_artists` by `next_event_date >= today` drops anyone whose first show has passed. `raLoadArtists()` loads whoever is on an upcoming lineup. Every dashboard reader goes through it.
- **RA's SoundCloud link is what the artist pasted.** Share codes (`soundcloud.com/xrlcKkJvlMas4yBtV3`) must be followed on `on.soundcloud.com`, and only a link to a PROFILE counts. Dead links are cleared on a confirmed 404 only (`pull-ra-market/sclink.ts`), because `sc-match` fills blanks and never replaces a link.
- **`functions.invoke()` returns errors, it does not throw.** `catch` never saw a failed batch, so it ended in "Scan complete". Batched calls go through `raBatches()`, which retries and returns what was lost.
- **`sc_artist_cache.ok = false` means the profile does not exist.** A rate limit is `unread`, never cached.
- **A show without its detail page has an UNKNOWN lineup.** Never write `[]` over a saved one.
- **Search folds accents** (`searchFold`, dashboard + dj.html), and "today" is New York's date.

## 186. A nightly job is a row that remembers where it got to (323-324, 2026-12-30)

- **The edge runtime stops a call at about 150 s; a full refresh takes longer.** `radio_refresh_runs` holds the step and what is left; cron calls every 5 minutes from 5 to 7 AM New York and each call does one slice.
- **`radio-nightly` answers at once and works in the background.** `pull-dice` makes its own calls through pg_net, so a pg_net caller that waited for it would block the calls it is waiting for (214).
- **The alarm must not depend on the thing it watches.** The 7 AM pass in `radio_refresh_kick()` closes a stuck run and rings the owner from SQL, even if the function never started.
- **A worker that dies cannot count its own attempt.** The claim counts it, so one crashing step gives up after 3 tries instead of eating the night.
- **"Updated" is the oldest source, not the newest**, and a source with no rows at all is named. One stuck feed must not hide behind two fresh ones.
- **Private means no policy for us either.** `dj_sets`, `dj_set_tracks`, `dj_watch` have an owner policy only; `e2e_dj_music.mjs` asks as the site owner and expects nothing. Whoever holds the service key can still reach the rows, so the page says that instead of claiming we can't.
- **Two live e2e runs at once disturb each other** (shared bells, realtime). Three false failures in `e2e_dj_bookings` came from that. Run live suites one after the other.

## 187. Almost the same title is a different song (2026-12-31)

- **A near match must be refused, not shown with a warning.** "Your Body" matched "Control Your Body" and "Shake n Bounce" matched "Pop n Shake". Neither was bought, but both had already written the wrong BPM, key, label and genre onto our songs.
- **Only a sure match may fill in song details.** Looking something up must not change the tracklist unless we would also buy that result.
- **A remix is often listed under the remixer**, so the search tries them too. When several versions fit, the extended one wins.
- **Store BPM can be wrong** (Beatport says 151 for Sonnentanz, Keith's library says 120). Rekordbox still owns BPM and key.
- **Most bought WAVs and free downloads arrive with no tags.** Tag the files themselves (mutagen, on copies, audio hash compared before and after), then hand Rekordbox an XML playlist. Keith prefers that to scanning the library through the Crate Tool.
- **Rekordbox XML stores full paths with the drive letter.** The flash drive is G: on the desktop and E: on the laptop, so it takes one file per computer.
- **`check_signed_in_exposure.py` needs the literal `SBP_REF=yaytdosxfhcqatmhctzk` in front.** Without it the check asks the old staging project, gets a 404 and has checked nothing.
