# Come With — Platform Roadmap

This document is the single source of truth for the Supabase migration plan
and the target architecture. Status colors and arrows are current as of
**2026-05-28** (Phase 2 close).

The phase numbering below is a **redesign** of the original Claude-generated
plan. Original used 0-12 with several phases (4, 6, 7, 10, 11, 12) never
specified; "frontend rewrites" was lumped into a single Phase 3 even though
the work spans admin tools, public pages, and an Edge Function backend.
This version uses 12 phases (0-11) with each phase being independently
shippable on staging.

**Status as of 2026-05-28 close of Phase 11**: ALL PHASES DONE. Migration
complete. comewith.org is live on Supabase prod. Known issues + redesign
items collected in project-phase-11-status memory.

---

> ## ⚠ THIS FILE IS STALE (noted 2026-08-15)
> Reconciled **2026-06-02**. It predates the entire Come With Radio build (migrations
> through 139, episode stations, listener accounts, the DICE/Ticketmaster market pulls)
> and the priority framing below is two months past its date. For current state read
> **`CARRYOVER.md`** first, then **`DEV_DOCS/claude-memory/MEMORY.md`**. The architecture
> and phase history below are still accurate as history — the status is not.

> ## ⛔ PRIORITY CONTEXT (read first)
> **Come With is MAINTENANCE-ONLY.** The **CWF (Come With Fitness) BRD** is project #1 —
> **due June 15, 2026**. Nothing Come With Fitness goes in *this* repo
> (dashboard / schema / pages) until the BRD is done **and** there's an explicit go
> (LEARNINGS §5). Everything below is the Come-With dev roadmap, reconciled **2026-06-02**.

---

## Phase roadmap

```mermaid
flowchart TD
    classDef done fill:#22c55e,stroke:#166534,color:#fff
    classDef next fill:#eab308,stroke:#854d0e,color:#000
    classDef planned fill:#94a3b8,stroke:#1e293b,color:#fff

    P0["<b>Phase 0</b><br/>Schema + RLS + Storage<br/><i>migrations 001-012</i>"]
    P1["<b>Phase 1</b><br/>Data migration<br/><i>88 rows from Sheets</i>"]
    P2["<b>Phase 2</b><br/>Auth bootstrap<br/><i>magic-link + RLS proven</i>"]
    P3["<b>Phase 3</b><br/>Admin dashboard — read<br/><i>dashboard.html ↔ Supabase</i>"]
    P4["<b>Phase 4</b><br/>Admin dashboard — write<br/><i>agreements, income, equipment</i>"]
    P5["<b>Phase 5</b><br/>Edge Functions: transactional<br/><i>send-agreement, inquiry-notify</i>"]
    P6["<b>Phase 6</b><br/>Customer-facing flows<br/><i>inquiry form, customer portal</i>"]
    P7["<b>Phase 7</b><br/>Dance Infusion event hub<br/><i>event pages, ticketing import</i>"]
    P8["<b>Phase 8</b><br/>Mailing list<br/><i>subscribe, confirm, unsubscribe</i>"]
    P9["<b>Phase 9</b><br/>Resend broadcasts + webhooks<br/><i>Audiences sync, delivery events</i>"]
    P10["<b>Phase 10</b><br/>pg_cron automation<br/><i>nightly mv refresh, scheduled sends</i>"]
    P11["<b>Phase 11</b><br/>Production cutover + hardening<br/><i>DNS, sunset Apps Script, monitoring</i>"]

    P0 --> P1 --> P2 --> P3 --> P4 --> P5
    P5 --> P6
    P5 --> P7
    P6 --> P8
    P8 --> P9
    P4 --> P10
    P9 --> P11
    P10 --> P11
    P7 --> P11

    class P0,P1,P2,P3,P4,P5,P6,P7,P8,P9,P10,P11 done
```

### Phase descriptions and dependencies

| # | Name | What it produces | Depends on |
|---|---|---|---|
| 0 ✅ | Schema + RLS + Storage | 30 tables, helper fns, audit triggers, 6 buckets, RLS policies | — |
| 1 ✅ | Data migration | 88 rows imported from Google Sheets (clients, contractors, equipment, expenses, income) | 0 |
| 2 ✅ | Auth bootstrap | magic-link configured, Berky=master_admin, RLS isolation proven | 0 |
| 3 ✅ | Admin dashboard — read | `dashboard-v2.html` reads from Supabase (all 7 admin tables: inquiries, agreements, clients, income, expenses, equipment, events). Magic-link login. No writes yet — read-only de-risks the schema before exposing edits | 2 |
| 4 ✅ | Admin dashboard — write | Inquiry status writes, agreement status writes, "Add income" modal, "Add expense" modal with receipt upload to Storage. Daily ledger work runnable from the dashboard. Full CRUD on clients/equipment/events deferred to 4.5 or Phase 7 | 3 |
| 5 ✅ | Edge Functions: transactional | `send-agreement` (creates token, emails sign link via Resend, marks agreement sent), `get-agreement-by-token` (public, returns agreement for signing page), `mark-signed` (records typed-name signature, notifies all master_admins). `sign.html` customer signing page. Web-based signing — no PDFs. `inquiry-notify` deferred to Phase 6 alongside the public form | 4 |
| 6 ✅ | Customer-facing flows | `index-v2.html` public inquiry form (anon insert via `return=minimal` workaround), `customer_portal-v2.html` shows signed-in customer's agreements with "Review & sign" deep link, `inquiry-notify` Edge Function emails master_admins on new submission. **Anon-RLS resolved** — was a `Prefer: return=representation` quirk, not a policy bug | 5 |
| 7 ✅ | Dance Infusion event hub | DI2 seeded (1 venue, 1 event, 9 sponsors+sponsorships, 5 artists+bookings, 5 raffle prizes, 4 expenses, 16 RA tickets). `events/dance-infusion-2/index-v2.html` public hub via `get-event-hub` Edge Function. Dashboard-v2 admin tabs for sponsors/sponsorships/artists. `import_ticketing.py` CSV importer (RA + extensible for Zeffy) | 5 |
| 8 | Mailing list | Public subscribe form, double-opt-in confirmation, unsubscribe via tokenized URL, segments. Self-hosted per decision #8 | 6 |
| 9 | Resend broadcasts + webhooks | Audiences sync, campaign drafting UI, send queue, webhook handler for `delivered`/`bounced`/`complained` → `mailing_events` table | 8 |
| 10 | pg_cron automation | Nightly materialized view refresh, scheduled mailing sends, audit log retention, weekly digest emails. Lives in `automation_jobs` table; pg_cron calls Edge Functions via pg_net | 4 |
| 11 | Production cutover + hardening | Run migrations on `comewith-prod`, DNS swap if needed, Netlify env vars updated, Apps Script triggers disabled and code archived, monitoring dashboards, backup verification | 7, 9, 10 |

**Why this re-decomposition vs. the original:**

- Original Phase 3 = "frontend rewrites + real-time admin dash" tried to fit
  every HTML page rewrite into one phase. In practice that's weeks of work.
  Splitting into admin-read (P3), admin-write (P4), customer-facing (P6), and
  event hub (P7) lets each ship and prove itself independently.
- Edge Functions weren't in the original plan as their own phase — they were
  implicit in "Phase 9: pg_cron + Edge Functions". But transactional functions
  (send agreement, inquiry notification) need to exist before the customer-
  facing pages can rely on them (P5 → P6).
- Original Phase 5 = "production cutover" was placed early, but it can't
  meaningfully happen until P10 (automation) is verified on staging. Renamed
  P11 and pushed to the end where it belongs.
- Phases 4, 6, 7, 10, 11, 12 in the original were never specified. This
  proposal fills them.

---

## End-state architecture

This is the target state after Phase 11. Apps Script + Google Sheets do not
appear — they're sunset by then.

```mermaid
flowchart LR
    classDef user fill:#dbeafe,stroke:#1d4ed8,color:#000
    classDef page fill:#fef3c7,stroke:#a16207,color:#000
    classDef sb fill:#86efac,stroke:#166534,color:#000
    classDef ext fill:#fbcfe8,stroke:#9d174d,color:#000

    subgraph USERS["👥 Users"]
        direction TB
        VIS[Visitor]
        CUST[Signed-in customer]
        ADMIN[Berky — master_admin]
    end

    subgraph NETLIFY["🌐 Netlify (static hosting at comewith.org)"]
        direction TB
        IDX[index.html<br/>marketing + inquiry form]
        EQP[equipment_list.html<br/>public rental catalog]
        EVT["/events/dance-infusion-*<br/>event hub pages"]
        AUTH_PG[auth.html<br/>magic-link entry]
        PORT[customer_portal.html<br/>my agreements + PDFs]
        DASH[dashboard.html<br/>admin workspace]
    end

    subgraph SB["🟩 Supabase platform"]
        direction TB
        SBA[Auth<br/>magic-link, JWT]
        REST[PostgREST API<br/>CRUD with RLS enforced]
        STG[Storage<br/>6 buckets: agreements,<br/>photos, receipts, logos]
        EDGE[Edge Functions<br/>send-agreement, inquiry-notify,<br/>mailing-confirm, resend-webhook,<br/>mailing-send, mv-refresh]
        CRON[pg_cron<br/>scheduled triggers]
        DB[(Postgres<br/>30 tables + views<br/>RLS policies<br/>audit_log)]
    end

    subgraph EXT["📨 External services"]
        direction TB
        RES[Resend<br/>transactional + broadcast]
        DNS[Namecheap DNS<br/>SPF, DKIM, MX]
        ZEF[Zeffy / Resident Advisor<br/>ticketing CSVs]
    end

    VIS --> IDX
    VIS --> EQP
    VIS --> EVT
    VIS --> AUTH_PG
    CUST --> PORT
    CUST --> AUTH_PG
    ADMIN --> DASH
    ADMIN --> AUTH_PG

    IDX -->|insert inquiry| REST
    EQP -->|read available| REST
    EVT -->|read event,<br/>sponsors, artists| REST
    AUTH_PG -->|sign in| SBA
    PORT -->|read own agreements| REST
    PORT -->|signed URLs| STG
    DASH -->|CRUD all tables| REST
    DASH -->|upload receipts,<br/>signed PDFs| STG
    DASH -->|trigger sends| EDGE

    REST --> DB
    EDGE -->|service-role| DB
    EDGE -->|send| RES
    EDGE -->|sign URLs| STG
    SBA -.->|JWT to anon/<br/>authenticated| REST
    CRON -.->|via pg_net| EDGE
    CRON -->|refresh mv| DB
    RES -.->|delivery webhooks| EDGE
    DNS -.->|verifies| RES
    ZEF -.->|periodic import| EDGE

    class VIS,CUST,ADMIN user
    class IDX,EQP,EVT,AUTH_PG,PORT,DASH page
    class SBA,REST,STG,EDGE,CRON,DB sb
    class RES,DNS,ZEF ext
```

### Request-flow examples

| Scenario | Path through the system |
|---|---|
| New website inquiry | `index.html` → PostgREST → `inquiries` table (anon INSERT policy) → Resend trigger via `inquiry-notify` Edge Function → Berky's email |
| Customer signs agreement | Berky drafts in `dashboard.html` → PostgREST → `agreements` (admin policy) → `send-agreement` Edge Function generates PDF → uploads to `agreements` Storage bucket → Resend sends signing link → customer clicks tokenized `agreement_links` URL |
| Customer logs in | `auth.html` magic-link form → Supabase Auth sends email → click sets JWT → `customer_portal.html` reads JWT, calls PostgREST with `auth.uid()` → RLS filters `agreements` to their own client only |
| Nightly KPI refresh | `pg_cron` job fires at 03:00 → `pg_net` calls `mv-refresh` Edge Function → function executes `refresh materialized view concurrently mv_cross_event_kpis` (and the other two MVs) |
| Bounce handling | Resend webhook → `resend-webhook` Edge Function (verifies signing secret) → inserts row in `mailing_events` → if event is `bounced`/`complained`, updates `subscribers.status` |

---

## How to read status colors

- 🟢 **green** — phase complete, validated on staging
- 🟡 **yellow** — phase is the next one up, not started
- ⚪ **gray** — planned, dependencies not yet met

Update the `class P# done|next|planned` lines in the Mermaid block as phases
progress. The mermaid diagrams render natively on GitHub and in VSCode/Cursor
preview — no build step required.

---

## Current state — reconciled 2026-12-24 (Radio Ep11 / SHOW 15, holiday drop)

- ✅ Ep11 (KRNeY) produced and scheduled for 5 PM ET on site, YouTube Premiere and SoundCloud. Render now carries the
  subscribe callouts and a YouTube-fitted end screen (§168). No migration; prod data only (SHOW 15 tracks, copy, cover).
- ⏳ New episode background task still open (skipped for Ep11). Next unchanged: Resend SMTP, Kristen, radio search tool.

## Earlier — reconciled 2026-12-23 (equipment, privacy, financial access)

- ✅ 297-304: inventory true after the 8/16 theft; reporting views gated for signed-in users (§164); financial access per person
  (§165); equipment assigned by kind with what the rig needs (§166); load out / load in, damage reports, mass update (§167).
- ⏳ Next is unchanged: Resend SMTP, Kristen's first use, radio search tool for DJs.

## Earlier — reconciled 2026-12-21 (DJ TOOL: money, contractor bills, costs/P&L, invoices, lineup sync)

- ✅ 275-283 DJ TOOL parity pass: venue contacts + optional set/show times; bill Come With as a contractor (one Contractors
  expense per invoice, §154); paid = paid TO the artist and only once they confirm (§153); costs + P&L + net per gig;
  invoices with partial payments, CC/subject/defaults, logged reminders, attachments, CSV export; Come With lineups create
  the artist's booking (§156); contact edits keep bookings current; dashboard Venues tab search/filter/sort.
- ✅ 284-293 (same day): change history + reason codes; customer on a booking; Money rebuilt (one filter set, month
  range / gigs / type / payer; tabs; By month expands to gigs); export picker (lists x columns, timestamps, Excel/CSV);
  back-filled invoices KB-0003..5; own calendars read-only (dj-ext-calendar); gig-date rule (§160); live updates;
  no fee + reason (§162); social links + people tagged on a booking (290). First Come With payment confirmed live.
- ⏳ Next: Resend SMTP, Kristen's first use, then tool 2 (radio search for DJs). Parked: calendar month grid in the
  tool; auto-tagging lineup artists as People (would copy other artists into a DJ's contacts unasked).

## Current state — reconciled 2026-12-20 (DJ MVP: booking tool live, beta user invited)

- 🎯 **Direction (Keith): the DJ MVP.** Tools in order: 1) bookings, 2) user-ready radio search, 3) flash drive /
  Rekordbox catalog. Beta user Kristen London - **invited 2026-12-20** (login linked, customer role).
- ✅ 269-274 booking tool (`bookings.html`): Home (editable public profile, profile strength, 12-month chart, Needs you,
  Coming in, What fans see editor), grouped Bookings list (multi-select), calendar + ICS feed for Google, money, invoices
  (create + email via `dj-invoice`), attach own invoice on a payment, files, contacts (own list; admins can copy from
  Come With's actors + customers), CSV/XLSX import, "Book me" form on artist.html. Keith's 2026 history loaded (17, $3,261).
  Dashboard: 🎧 My bookings header button; Artists → Booking tool login (master only).
- 🟠 Crate catalog tool (flash drive): artists / comments & tags / duplicates done for Keith's drive; folder & genre in
  progress; remixers, auto tags, ratings, then laptop export → rescan → import → desktop sync. Task f6b68dfb.
- ⏳ Next: Keith's signed-in pass + first real invoice send (task 76f2acfa); Resend SMTP before more invites (2/hr cap);
  then the radio search tool. Parked: two-way Google Calendar (needs a verified External OAuth app, §151).

## Current state — reconciled 2026-11-18 (DI #3 money final + impact report draft)

- ✅ 249-255: DI #3 money final. The Signal minimum was missed, so Signal kept the deposit and no
  balance is owed. The figures were checked against the Bluevine exports (§126). Founder money is
  **sponsorship, not donation**, on DI #1-#3 (§125). To MS $1,965 (Keith kept the $40-tier split).
  Emmy paid. DI #3 `completed`; homepage ticket button off. DI #3 segments merged into `dance-infusion-3`.
- ✅ DI #3 impact report: a draft plus its own id-pinned page. DI #2's page is pinned too (§127).
- ⏳ To record when they clear: Keith's $896.95 (confirmed sponsorship -> paid), Zeffy $770, RA
  ~$104.40, Frick Frack $500, MS $1,965. Keith edits and publishes the impact report, then the
  homepage button is repointed from DI #2.
- Backlog: the 11-16 items below, minus "DI #3 still on_sale + Get tickets" (done). The homepage
  `di.tier1_desc` typo ("%100").

## Current state — reconciled 2026-11-16 (DI #3 finals + Come With Consulting books)

- ✅ DI #3 closed out: final Zeffy/RA/Partiful imported, comps reconciled (door list 96), homepage
  metrics final ($6,105 to MS / 3 benefits / 255 on the floor). The 11-11 "before doors" items are
  done (Terry + Angela imported; Savery/Martinez paid).
- ✅ 244-248: **Come With Consulting**, a third set of books (Keith's sole proprietorship; JSD Drip
  work). It has its own invoice issuer + CWC- numbering, a P&L tab, ledger-safe forms, and the
  rule that series "Come With Consulting" means consulting books (§118, §122).
- ✅ Invoices: receipts attach to the email (247); PDFs fit one page down to 80% (§124); a
  Venmo/Zelle checkbox; FFBJ CW-0003/0004 and Hulaween CWC-0001 sent.
- ⏳ CWC-2026-0002 ($951.24 reimbursement) waits on the hotel receipt, then Keith sends it. Zelle
  goes in Consulting details. The $6 toll will double when it imports (see CARRYOVER).
- Backlog (not asked for): reimbursements record no cash leaving the bank; `v_capital` has no
  ledger filter; DI #3 still `on_sale` + a homepage "Get tickets" button; homepage DI basis
  (per-ticket vs net). Earlier items still open: a partial-payment field on sponsorships, and a
  Zeffy import button at the top of Tickets.

## Current state — reconciled 2026-11-11 (DI #3 final comps + Control Center usability)

- ✅ 240-243: final DI #3 comp list (20) and drinks (38 locked, all allocated). Savery/Martinez
  merged into one sponsorship. Drink tickets store the total paid (§113-§114).
- ✅ Control Center: Finance "Add an expense" form picks a contact (§115). Drinks tab has
  steppers. Venue terms take the total paid.
- ⏳ Before doors 11/14: Zeffy re-import (Terry, Angela). Savery's second $250.
- Backlog: a partial-payment field on sponsorships (not asked for). A Zeffy import button
  at the top of Tickets (offered).

## Current state — reconciled 2026-11-05 (DI #3 live data + Control Center rebuild)

**DI #3 runs on real data now, and the Control Center answers "are we going to make it".**

- ✅ DI #3 data in prod (224-228): Zeffy through 11/4, sponsor corrections, Signal deposit,
  owner advance, lineup with set times + Henry as producer, all comps named to their sponsor,
  77 Partiful RSVPs as a separate layer.
- ✅ New tables: `event_rsvps` (224), `owner_advances` (225, master-only); new column
  `sponsorships.payment_refs` (224). All anon-blocked and on the sweep list.
- ✅ `control.html` rebuilt: hero, Where we stand, Chase list, Run of show, grouped Guest list,
  RSVPs tab with Partiful re-import, visual refresh. Verified headless with
  `scripts/control_harness/render.py`, phone width included.
- ✅ Event hub Customers tab reads the same `eventRoster()` (LEARNINGS §104).
- 🟡 Keith has not yet clicked through either page on prod.
- ⏭ Parked: owner-advance resolution after the night; Zeffy importer segment name
  (slug vs `di-03-2026-11`); even revenue split on mixed Zeffy orders.

---

## Current state — reconciled 2026-10-29 (Event Control Center, DI #3 first)

**One admin page runs any event, and its fundraising layer switches on per event (222-223).**

- 🟢 **`control.html`**, with eight sections:
  - Command
  - Tickets: tiers, sales by source, imports from Zeffy, RA and MS DIY
  - Drinks: ledger against the locked count and the bar minimum
  - Sponsors: comp slots and drink packages
  - Guests / Door: phone check-in
  - Audience: returning / new / lapsed, plus a win-back segment
  - Finance: actual, planned, reconciliation and a scenario planner
  - Exec update: saved snapshots, a diff against the last one, a light PDF

  It is linked from the event hub. Logic is in `assets/control-center.js` (49 tests).
- 🟢 **222** adds the new tables and door-list columns on `guest_event_attendance`, plus
  the unique `ticketing (event, source, external_id)`. It is additive. **223** seeds DI #3.
  LEARNINGS §99-101.
- 🟡 **Verified headless only**, against prod-shaped data. Still to do: the first prod
  walk-through, and the real DI #3 imports.
- ⚪ **Open with Keith:**
  - the drink-ticket $ value toward the bar minimum, and the count to lock with Signal;
  - whether sponsor comps credit $25 each to MS;
  - DI #3's doors time (15:00, from DI #1) and DI #1's date (Sep 8 vs Sep 6);
  - the duplicate "Dance Infusion MS" event row.
- ⚪ **Parked:**
  - door realtime (it polls every 15s);
  - the dashboard Sponsors list does not read `drink_tickets_tbd`;
  - a "paid on" date for sponsors;
  - Zeffy rows that mix a sponsorship with tickets.

## Current state — reconciled 2026-10-17 (artist tags on all event content)

**Several artists can now be tagged on every piece of event content (221).**

- 🟢 **`artist_ids` on recap links, library assets, posts and photos.** The event hub's
  Content tab has chips per row plus tag-on-all. The Content Center has an Artists
  column with bulk tag, Pipeline tags, and an Artists box in the post composer and in
  Add content. LEARNINGS §94.
- 🟢 **`v_artist_content` skips staged recap items**: a latent leak, 0 rows on the day.
- ⚪ **Parked:** a Content Center artist filter; tagged photos/clips on `artist.html`;
  dropping the mirrored legacy `artist_id`.

## Current state — reconciled 2026-10-01 (guest DJ link filters; the 09-12 close landed)

**Three requests from training the first guest DJ, plus a stalled merge cleared.**

- 🟢 **📍 NYC locals on the guest link** — profile city, with what it hid split into
  "elsewhere" vs "no city". LEARNINGS §82.
- 🟢 **Venue filter** over every show in the window (`dj-station` v30 sends `shows[]`),
  never `next_venue` — 18 of Signal's 78 artists would have been missed.
- 🟢 **Song sort** Most played / Newest (SoundCloud upload date), dates on every song.
- 🟢 **The 2026-09-12 laptop close is on origin**, its LEARNINGS renumbered §77-80. §81.
- ⚪ **Parked:** real release dates (`sc-enrich` + re-scan); a shared `assets/venue.js`
  to take the venue normaliser from three copies to two.

## Current state — reconciled 2026-09-30 (campaign stats, DICE via the database, guest DJ link)

**Three "the numbers look wrong" questions, each a real bug, and the guest-DJ tooling
brought up to the dashboard's standard.**

- 🟢 **Campaign stats are true (213, resend-webhook v31).** Resend's `email.sent`
  echo doubled Sent and orphaned every later event. Repaired on prod; Sent is now
  unique recipients. LEARNINGS §71.
- 🟢 **DICE is back, through the database (214, pull-dice v27).** DICE needs a new
  version header and blocks the edge runtime; calls now go via pg_net. 639/639 shows
  in 36s. A blocked source can no longer reach the delete. §72, §73.
- 🟢 **SoundCloud matches survive a Refresh** — DICE, Ticketmaster and RA pullers all
  fixed (RA carries links, city, partner flag across its delete-and-reinsert). §74.
- 🟢 **Followers mean one thing per label.** Sort by SoundCloud followers (measured) or
  RA followers (RA rows only), on the dashboard and the guest link. §75.
- 🟢 **Guest DJ link = the dashboard's crate.** Row layout, Buzz (shared
  `assets/buzz.js`), Buzz / SC / RA / venue sorts, source tags. §76.
- 🟢 **Export to your OWN SoundCloud (215, 216).** Guests from their link, teammates
  from the dashboard ("☁ Copy to my SoundCloud"). One-shot OAuth, no stored
  credential; two people, two playlists. Guest path tested by Keith.
- 🟡 **Dashboard "Copy to my SoundCloud" round trip untested**, and the guest row
  layout not yet viewed on a phone.
- ⚪ **`ra_artists.follower_count` holds three meanings by source** (§75); a split is
  the durable fix. Buzz inputs are still derived in two places.
- ⚪ Still open from earlier closes: the 183 wrong `next_event_date` artists
  (2026-09-10); the finance queue and Berky $100 (2026-09-28).

## Current state — reconciled 2026-09-28 (finance ingest: settle before add)

**The importer stopped guessing, and started saying which it did.**

- 🟢 **`ingest-finance` settles before it adds (212, function v17).** It could only
  ask "is there a row with this exact date and amount?" — blind to a cost incurred
  at a gig and paid weeks later. That cost **$250 of contractor spend counted
  twice across two months**, and let a $357.39 Stripe payout double-count revenue
  as the net of a $361.00 fee already on the books. Now an ordered hierarchy: S0
  identity → S1 settle an open payable → S2 same-day adopt → S3 settle within 90
  days → S4 insert. Settlement writes `settled_at` and **never overwrites `date`**,
  so an accrual stays in the month it was incurred. LEARNINGS §69.
- 🟢 **Ambiguity queues instead of guessing (212).** `ingest_queue` — four reasons,
  admin-only, anon-revoked. Where two rows could be the payment, nothing is
  chosen. First real run: **27 items**, of which 26 are historical duplicates the
  old exact-match rule had let through ($905.71; a constant 1.0664 amount ratio
  across 25 of 26 pairs gave them away — the same charge at the quoted price and
  at what the card was billed).
- 🟢 **Every run is recorded (`ingest_runs`), and the Expenses tab shows it.** Last
  run, how long ago, settled/added counts, a stale flag past a week, and the open
  queue in plain English. The importer runs on a laptop the site cannot see, which
  is how the feed once sat stale for a month with nobody told.
- 🟢 **Report-only mode.** `report_only: true` computes every decision and writes
  nothing but the run record — the settlement rules reach back 90 days over
  history, so they get read before they get applied.
- 🟡 **26 duplicates are queued, not cleared.** Keith clears them on the site.
  They are owner-funded/personal, so clearing moves "what Come With owes Keith"
  (−$906), not the cash reserve.
- 🟡 **The Berky $100 needs a human.** One candidate after narrowing; settle the
  8/16 row and retire the 9/8 row together, or neither.
- ⚪ **`applied_migrations` is keyed on `version` alone** and silently overwrote a
  row when 207 was used twice. Repaired; a `(version, sha256)` composite would
  make it fail loudly instead. LEARNINGS §70. Not done.
- ⚪ **Website-triggered import is not possible as asked.** The CSVs and `data.db`
  live on Keith's desktop; a browser page cannot read them. Status and the queue
  are on the site, running stays local (Desktop shortcut). Porting the importers
  server-side is its own project.

## Current state — reconciled 2026-09-10 (DICE pagination, title-confirmed artists, Ep 4)

**The scene data got materially more complete, by fixing reads rather than adding sources.**

- 🟢 **`pull-dice` follows its cursor (v22).** `unified_search` is paged and the
  puller read page one, which reached only ~16 days out. That is why Lane 8's
  Cross Pollination at Brooklyn Storehouse was invisible while carrying a tag we
  already query. **343 → 829 events for six extra HTTP calls**; future DICE rows
  86 → 555; reach now runs to June 2027. `maxDetail` default 240 → 600 in the
  same change, since paging alone moved the blind spot to the cap. Bounded calls,
  a 110s deadline, and `status: OK|PARTIAL` so a short run cannot read as a full
  one. LEARNINGS §66.
- 🟢 **Empty lineups no longer orphan a show (211).** 62% of future DICE events
  and 35% of RA ones send no lineup. A trigger on `ra_events` fills a blank one
  from the title, **confirming only names we already track** — never deriving one.
  12 hits, all correct. LEARNINGS §67.
- 🟢 **Watchlist coverage 9 → 10** artists with a known upcoming NYC show. DICE
  now contributes 8 of the 10, and **Lane 8 is DICE-only** — which partly
  supersedes §65's "DICE contributed nobody".
- 🔴 **Bandsintown is cancelled, not pending.** Their API is issued per-artist to
  that artist; no key exists for asking about a watchlist we do not own.
  `pull-bandsintown` stays deployed and permanently inert. Songkick, the other
  artist-first candidate, is untested.
- 🟡 **`ra_artists.next_event_date` is a rotten cache** — 183 artists carry a wrong
  one. Fixed for the radio show-chip path only; the artist pool, Best Nights and
  the watchlist strip still read it. LEARNINGS §68. **Top of the backlog.**
- 🟢 **Radio: a set arranged outside SoundCloud can now be reconciled.**
  `Radio/render/apply_station_from_rekordbox.py` reviews before it writes, keeps
  researched rows, re-derives show chips from `ra_events.lineup`, and drops the
  unplayed through `sc_song_log` so they carry to the next show. SHOW 8 rebuilt
  with it. `rekordbox_clean.py` is now shared by both export parsers.
- 🟡 **Ep 4 is tracklist-complete but not released** — no cover, descriptions,
  slug, mix or schedule; drop date was 2026-09-10.
- 🟢 **Ep 6 (SHOW 10) released 2026-10-10** (2026-10-09 session) — rebuilt from four
  deck exports, rendered, scheduled. The reconcile tool gained `--pair`, `--from`
  (chips count from the drop date) and stopped clearing true future dates
  (LEARNINGS §87–§88). 🟡 Backlog: the Go-live field accepts a SoundCloud short link
  (§89); `make_cues.py` still counts shows from today.
- 🟡 **`raRowScore` (dashboard) has a tested, unapplied one-line fix** for a false
  match that pairs a track with a different song on the artist name alone.

## Current state — reconciled 2026-08-19 (FP&A close-out: 1099s, gear, photo library, Blue Sky)

**Done this pass**
- 🟢 **1099 tracking** — `v_contractor_1099`, per payee per year across all categories.
  Reportability stored on `actors.tax_1099_status`; unreviewed payees over $600 surface
  as a working list. One open item: Janelle Sochet, $900.
- 🟢 **Expense ledger reconciled** — missing XDJ-AZ added, $2,031.08 of gear
  recategorised, three 2024 charges confirmed, one $900 duplicate removed. Equipment
  now exceeds the theft, which it did not before. Net loss $31,334.20, invested capital
  $34,885.26.
- 🟢 **Venmo-as-actor removed** — a payment rail was seeded as a payee by 158.
- 🟢 **Bulk-edit selection bug fixed** — selections were writing to rows hidden by the
  filter. The most consequential fix of the session.
- 🟢 **Delete fixed** — `NL` scoping meant the ✕ and bulk Delete had never worked.
- 🟢 **Sticky headers + click-to-sort on every data table**, one DOM-level
  implementation; `.main` is now the desktop scroll container.
- 🟢 **Photo library** — photos no longer require an event; subject + photographer +
  credit line; private by default; new Photos tab with a photographer portfolio view.
- 🟢 **Blue Sky pipeline** — `stage = 'idea'` + expected revenue + confidence,
  weighted in `v_pipeline`; `needs_revenue_estimate` flags upcoming events with no
  money on them.

**Parked (needs a decision, not code)**
- 🟡 **Janelle's W-9** and confirmation that 19th & 7th is incorporated — both due
  before the January 2027 filing.
- 🟡 **§83(b) elections** for the 5%-each sweat equity (Martin, Henry, Janelle). None
  vested. If grants exist, the 30-day window is running and cannot be reopened.
- 🟡 **Expected revenue on the 8 upcoming events** — all 8 currently have nothing.
- 🟡 **Review the 10 We Belong Here charges** changed during the selection bug's window.

**Backlog**
- ⚪ Weighted pipeline surfaced in the P&L forecast band (the view exists; the P&L tab
  still reads budget lines only).
- ⚪ Photographer portfolio as a shareable link rather than an in-dashboard modal.
- ⚪ Insurance claim on the theft — still not filed.

## Current state — reconciled 2026-08-18 (Gear Watch: stolen-rig resale scan)

**Not applied, not deployed, not pushed** — held in the desktop working tree at Keith's
green-light for the build, not the deploy. Install order: `DEV_DOCS/GEAR_WATCH.md`.

- **Migration `146_gear_watch.sql`** — `gear_watch_targets` / `_hits` / `_config`,
  admin-only RLS with anon revoked, `gearwatch` module registered **master_only**, three
  pg_cron jobs (8am / 2pm / 8pm ET) calling the edge function through
  `gear_watch_kick()`.
- **Edge function `scan-gear-market`** — Reverb + eBay + Craigslist, scoring, dedupe on
  `(source, listing_id)`, and three alert paths: Resend digest via `send-notice`, the
  dashboard panel, and web push via `send-push` above a configurable score.
- **Confidence model** in `scoring.ts` — gates (model named / not an accessory / posted
  after the theft) then weighted signals, capped at 100, with every award stored in
  `score_breakdown` so a hit can be explained to a detective. **23 tests, no credentials.**
- **Dashboard** — Gear Watch panel (triage, breakdown-visible scoring, status workflow,
  per-target serial entry, manual links for the sites with no API).
- **Craigslist scanned via the site's own internal JSON endpoint** (`sapi.craigslist.org`),
  after the RSS path proved dead. **The only source live-verified end to end** — real NYC
  listings, scored, with resolving URLs. LEARNINGS §27 (which supersedes §24's conclusion).
  Running it live found four bugs no code review would have: a defaulted location, a
  two-index geo string, substring geo matching ("ny" inside "albany"), and a zero-result
  payload that read as FAILED.
- **pg_cron → edge function auth settled** (service-role bearer from vault), closing the
  question deferred in `014_cron.sql` since Phase 10. LEARNINGS §25.

Related, same session: `Financial/ComeWith_Stolen_Gear_Loss.xlsx` — the 10-unit loss
schedule serving the detective, the DA's restitution filing and the insurance decision.

## Current state — reconciled 2026-08-15 (Strategy board rebuild: trends, categories, funnel)

**DONE — the KPI layer can finally show a trend.** Migrations 141–145 applied to prod.
- `snapshot_kpis()` + 06:30 UTC cron writes `v_kpi_computed` into `metric_snapshots`, so
  the 27 live-computed metrics build history. Before this they had none, and every
  computed card rendered "– no prior reading" permanently. LEARNINGS §20.
- `v_kpi_prior` (what "prior" means, per metric, in one place), `v_kpi_event_series`
  (per-event values), `v_kpi_content_recent` (last 5 uploads vs the 5 before),
  `v_kpi_changed` (when a number last actually moved).
- `user_dashboard_prefs` replaces the shared singleton — hidden cards and open categories
  are per person now.

**DONE — the board reads as six categories, not 35 cards.** Parties · Dance Infusion ·
Audience · Content · Radio · Site, each leading with two health numbers and one chart,
collapsed by default, expanding to everything that used to be on the page. Plus an alerts
row (deterministic rules), source badges on the card face, and deltas that name what they
compare against. Radio and Site became their own categories. Membership derives from the
metric-key prefix, so a new metric needs no migration. LEARNINGS §21–22.

**DONE (data), PARKED (usefulness) — the funnel.** `v_event_funnel` +
`v_site_exposure_30d` measure site exposure → ticket click → ticket sold → attended. It
reads empty and will keep reading empty until an upcoming event has a `ticket_url`:
the beacon started 2026-07-24, and the only two events that ever had one finished before
that. The ticket CTA lives on the **homepage**, not `event.html`, so clicks are attributed
by matching `link_url` to `events.ticket_url`. LEARNINGS §23.

**PARKED — the flywheel diagram** stays as-is (static, no numbers on the arrows), per
Keith's standing preference for an earlier design he'll describe on revisit. The funnel is
the measured version of the same idea and did not replace it.

**BACKLOG from this work:**
- Per-event funnel history, once enough events have run with the beacon live.
- `youtube.watch_hours` still needs the YouTube Analytics API + OAuth; unchanged.
- Instagram auto-pull still not built; all IG numbers remain hand-logged.
- The five duplicate `kpi_targets` rows were deactivated, not deleted — if targets need
  re-tuning, do it from the dashboard's "Edit target", never in SQL.

## Current state — reconciled 2026-07-28 (Radio ecosystem + Content Center + NYC Scene control center)

> Big build-out since the 2026-07-23 radio close. Migrations **107–132 applied to prod**;
> new pages `dj.html`; new edge fns `sc-match`, `dj-station`, `pull-dice` deployed.

### ✅ Come With Radio — bookends, genre/release, artist matching
- YouTube render: staged **intro + closing** "story" slides, overlaid on the mix so
  runtime is unchanged; per-track **genre + release-date** line (`Radio/render/`).
- **sc-match** edge fn resolves a SoundCloud profile from an artist name
  (conservative). "↻ Refresh music & data" fills DICE/TM/no-link artists (all
  sources) then scans; 🛒 Beatport catalog on every artist; **NYC-local** city
  from SC (128) → 📍 tag + filter.
- **DICE** market source (`pull-dice`, reverse-engineered, source-isolated).

### ✅ NYC Scene control center (Best Nights reworked)
- Tabbed (Overview / Artists / Venues) with an always-on **coverage snapshot**
  (events/artists per source, songs, NYC, venues). Multi-source **Buzz** score,
  sortable/filterable explorers, ticketing-platform tags, artist↔venue cross-nav.
- **🗺️ Scene Map** (new internal nav item): Leaflet map of geocoded venues
  (206/235), size = activity, distinct color for **on-the-radio** venues, filters
  (shows/genre/on-radio) + shared-artist web lines. `venues` extended (126/127).

### ✅ Content Center + social calendar
- "➕ Add artist/venue" auto-capture; **editable "Plan a week"** template
  (`site_content ops.content_week`) reachable from Content Center **and** Social
  Calendar. Photo-manager downloads; clip upload fixed (**129**: bucket video MIME
  + 200 MB + stuck-"Saving" fix); floating brief reader; posted posts stay on their
  planned day.

### ✅ Social Calendar v2 + Claude connector (217–218, 2026-10-02)
- Post editor cut to what is used: two captions (Claude's read-only draft + the Final
  that Janelle posts), account / format / phase / stage, Approve → bell to the owner,
  results at posted, collapsed notes, in-modal unsaved-changes guard. Hidden fields
  kept on the row. List: account/format/phase chips, 🤖 needs-review, Phase + Account
  filters.
- **`social-mcp`**: remote MCP server for claude.ai (6 tools, no deletes, never the
  final caption, drafting never past idea/drafted; `log_results` writes only results
  on posted posts). **Next:** Keith adds the connector; then the Monday
  plan+draft and Friday results scheduled tasks (spec in `reviews/session_2026-10-02.md`).
- Done same day: 219 re-classified 29 live posts; 220 + sc-connect v40 make radio
  release cards born phase radio / come_with / reel. Still open: 6 radio posts have no
  format (titles give no rule), listed in `reviews/session_2026-10-02.md`.

### ✅ Radio episode planning + DJ portal (130–132)
- **Edit any episode** via Control Center ✎ Details; future **'planned' skeletons**;
  **assignment** (user / DJ actor); internal **recap_notes**; episode↔social-post link.
- **DJ scoped link**: `dj.html` + `dj-station` (token-gated, revoke = clear
  `dj_token`) — a DJ sees only that week's scoped artists/songs and can **＋add
  picks** (source='dj', 132). Builder shows a 🎧 DJ-pick badge.
- **Special editions**: multi-day festival series (`edition_name`/`edition_seq`) —
  built for **Come With Elements Radio** (4 daily drops; Martin+Henry+32LVS+Keith).

### ✅ Access / ops fixes
- Janelle (marketing) granted the `events` module so Content Center line items load.
- Removed the incorrect **GetSongBPM** footer credit (data is Rekordbox/Beatport).
- Mobile rebuild (bottom tab bar, full-screen modals, in-app photo/clip upload, PWA).
- EP1 SoundCloud player fixed (embed by track id — survives account moves).

### 📌 One-time
- **EP2 tracklist reconciled** 2026-07-28 — SoundCloud reorder of the shared 39 +
  the 20 website additions appended; nothing removed.

### ▶️ Open / next
- DJ portal: assign 32LVS as a person-actor if not yet in the roster; let DJs
  reorder their picks (currently add/remove only).
- Public **club heat-map** — the ≥4-weeks data gate has passed (4 months kept as of
  2026-11-05); needs Keith's call on what is public. Keep internal triggers off it.
- ✅ **Scene Map rebuilt as radio history (2026-11-05, 229-239)** — tracklist-first
  (`v_radio_track_shows`), other-shows layer, Explore table driving the map, master
  tracklist + SoundCloud export per club/filter, rooms = one club, pins checked against
  RA, Rekordbox songs linked to SoundCloud. See CARRYOVER 2026-11-05 (2nd) + LEARNINGS §107-112.
- Scheduled radio refresh + `link_radio_tracks_soundcloud.py` after imports — not built.
- Rekordbox tag-writing (energy/comments back to purchased files) — still parked.

---

## Current state — reconciled 2026-07-18 (Modular nav + master Calendar & Tasks + team chat)

> Migrations **096–098 APPLIED to prod**; `send-actor-email` **redeployed**; `dashboard.html`
> pushed (Netlify live, commits a4f2920…af5acd1). Theme: reshape the dashboard into **sellable
> product modules** and add the cross-cutting Calendar + team-communication layer.

### ✅ Modular product nav (096, 098)
- `module_registry` regrouped into product-shaped, collapsible sidebar groups: **Pinned (Calendar)
  · Workflow · Finance · Marketing · Venues · Artists · Radio · Team HQ** (Site Editor/Review moved
  into Team HQ in 098). Collapse state remembered; active group auto-opens; `actors` relabeled
  "People & Orgs". Groups map 1:1 to what could be sold per-subscriber later — the existing
  built/signed-off/per-user access system already gates them.

### ✅ Master Calendar & Tasks (new pinned module)
- Month grid + agenda: our events (series-colored, day drill-in w/ lineups), **⭐ milestones**
  (`tasks.milestone`, 096 — the only tasks on the grid), social posts, RA/TM market shows,
  roster-artists-playing-elsewhere (name-matched vs `ra_events.lineup`). Multi-select filters:
  series / status / venue / artist + layer toggles.
- **Tasks board** below the grid: first cross-event task view (search, status chips,
  event/assignee/priority/due filters, sort, quick-add, ⭐ toggle) + shared **openEditTask** modal
  (all fields + assignees) reachable from the board, milestone chips, and event-hub task rows.
- Event hub: **"✉ Email task list"** — inline-styled team email (overdue/status sections, message
  intro, live preview, include-done toggle).

### ✅ Team chat + comms (097)
- `chat_channels/members/messages` (team / DM / event threads), member-only DM privacy, **first
  Realtime use** (postgres_changes on `chat_messages`, RLS-filtered) + poll fallback. 💬 on every
  tab; minimize → docked unread pill. Users tab: per-user ✉/💬, multi-select "Email selected",
  teammate emails mirror into the DM thread.
- **Single-thread broadcasts**: `send-actor-email single_thread` mode — one conversation, all
  recipients on one To line; the broadcast posts a notice into # Team chat with "Open thread →" /
  "✓ Complete" (complete removes it from chat; the conversation is permanent).
- Conversations: **"📥 Log received email"** — paste or .eml upload parsed client-side
  (multipart/QP/base64/RFC2047), logged as a real inbound message. No mailbox access.

### ✅ User deactivation (098)
- Master-only Deactivate/Reactivate on Users; `is_admin()/is_master_admin()/user_can_access_module()`
  treat `profiles.deleted_at` as no-role → instant full revoke (verified on prod by impersonation).

### 📌 Lessons banked
- **INSERT..RETURNING enforces the SELECT policy mid-statement** — a security-definer helper that
  re-queries the table can't see the new row; put `created_by = auth.uid()` directly in the policy.
- **Any author CSS `display` beats the `[hidden]` attribute** — reassert `[hidden]{display:none}`
  for styled panels (bit the chat panel/dock/badges).
- RLS is smoke-testable on prod via the Management API: `set_config('request.jwt.claims',…)` +
  `set local role authenticated` inside BEGIN..ROLLBACK.

---

## Current state — reconciled 2026-07-23 (Radio: Rekordbox-first building, listener features, video pipeline, scheduled go-live)

> Migrations **102 · 103 · 104 · 105 · 106 APPLIED to prod**; edge fns
> **track-sources · listener-shows** deployed, **get-station** redeployed. All pushed +
> Netlify-live. Video render pipeline lives in-repo under **`Radio/render/`** (local,
> ffmpeg + Pillow; not deployed). Process map at **comewith.org/radio-workflow.html**.

### ✅ Rekordbox-first station building (102)
- SoundCloud isn't record-quality, so the set is **bought + arranged in Rekordbox**.
  `source` on `sc_playlist_tracks`/`sc_song_log` (`soundcloud`/`manual`/`rekordbox`);
  non-SC tracks get a synthetic `man_…` sc_track_id so dedupe + song memory + carry-over
  still work. **🎛 Import Rekordbox order** (parses the playlist export by header name,
  fuzzy-matches, shows the diff, applies order + BPM/key), **＋ Add song** / ✎ edit (buy
  link + label are private — get-station doesn't select them). SC test-push + ↺ sync KEPT.

### ✅ Where to buy + anon revoke (103)
- **🛒 Where to buy** = `track-sources` edge fn: Beatport (real v4 API, paste-a-token —
  10-min tokens, refresh token unreachable from the browser) + Bandcamp (unofficial,
  best-effort). Fills MISSING bpm/key only; remix/length-aware match guards. `beatport_oauth`
  token store (admin-RLS'd). **Also revoked anon on `sc_playlists`/`sc_playlist_tracks`**
  (carried table grants since 079; RLS was blocking rows so it was `200 []` not data → now 401).

### ✅ Partners role + episode DJ (104, 105)
- **`partners`** staff_role (Henry, Martin, Janelle) = every module EXCEPT master_only
  (income/expenses/strategy/team = the financial wall). Marketing lost Artist Radio.
- **`mix_by`** — who DJ'd the episode; shown on the page/hub + SC description.

### ✅ Public page = final mix only (get-station)
- `get-station` no longer selects `sc_playlist_url`; the public page links the FINAL MIX
  (SoundCloud/YouTube) only. To get the songs, come to the episode page and export.

### ✅ Listener features (radio.html + listener-shows)
- ♡ save exposes each track's SC link; **🎟 Playing NYC soon** (artists you saved with an
  upcoming show — `listener-shows`, server-side so ra_artists stays admin-only); Save all;
  drawer sort Recent/Artist/BPM/Camelot; copy-all-links. **❔ What you get** guide always in
  the nav. Signup opt-in = **`come_with` segment only** (DI never opted in from radio).
  Mobile CSS fixed (nav/nudge/toast). Show-info matching splits collab credits + reads
  remixers; RA-search in the ✎ track editor to attach a remixer's show by hand.

### ✅ Video pipeline — the "Now Playing" YouTube video (local, `Radio/render/`)
- rekordbox's recording `.cue` came out EMPTY + History `.m3u8` has full track lengths not
  mix positions → **`match_mix.py`** recovers timestamps by audio-matching source tracks vs
  the mix (log-mel cross-corr, ±8% tempo, **Viterbi/DP global monotonic alignment**). Keith
  reviews + hand-corrects `tracklist.json`. **`render_episode.py`** (Pillow cards + baked
  progress bar; per-frame ffmpeg geq was too slow for an hour) → per-track slide (cover,
  artist/title, **show date + venue**, up-next). **`make_episode.py --week N`** = one command.
  **Weekly folders**: each episode = `Radio/Week N/` (mix, history, tracklist, video, docs);
  `render/` = tools; heavy media gitignored. EP1 delivered (60:33, 18 tracks).

### ✅ Scheduled go-live (106) + save-YouTube-without-publishing
- **DB-only scheduled publish**: Keith schedules YouTube+SoundCloud on those platforms; the
  site flips the page live at the same time via **pg_cron `radio-publish-due` (every 5 min)**.
  `scheduled_go_live` + `radio_open_next_station()`/`radio_schedule_go_live()` (admin RPC)/
  `radio_publish_station()` (SQL half of finalize — NO SC API push)/`radio_publish_due()`.
  **Functions default to EXECUTE for PUBLIC → revoked from PUBLIC** (SECURITY DEFINER hole),
  verified anon=none. Scheduling **opens next week's station now** (current building→testing
  keeps the one-building invariant) so Keith works ahead + flips via the switcher. ✎ Details
  gained a YouTube link field that **saves without publishing**.

### 🗺️ Flowcharts
- In-dashboard **🗺️ Workflow** (general 5-lane business map) — its radio node now points to
  the radio-specific flow. **🗺️ Weekly run** (in Artist Radio) = `radio-workflow.html`, the
  detailed radio weekly run. Distinct labels; consistent content.

---

## Current state — reconciled 2026-07-21 (Come With Radio: full release pipeline, scheduled drops, Beatport, media-link hardening)

> Migrations **099 · 100 · 101 APPLIED to prod**; edge fns **get-station · sc-connect ·
> sc-enrich · pull-ra-market · resolve-media** deployed. Public **radio.html** rebuilt
> (hub + episode pages), Radio in the homepage nav + ticker. All pushed + Netlify-live.

### ✅ Radio release pipeline (099)
- Stations are **numbered episodes** (`sc_playlists.station_no`, EP 1, 2, …) with a
  lifecycle: `building → testing → live` (+`archived`); one 'building' row enforced by
  a partial unique index (kills the old duplicate-row race). Dashboard has a station
  **switcher** to flip between all saved playlists.
- **Flow:** ① export tracklist to a private SC playlist (test listening) → ② reorder on
  SoundCloud, `sync` pulls the order back — songs cut there are logged as **passed** →
  ③ 🚀 **Go live** modal: attach the recorded mix (file upload ≤50MB to the public
  `radio-mixes` bucket → API `POST /tracks` private, **or paste a track link** —
  resolve path verified live), slug + page/SoundCloud descriptions, finalize pushes
  the short description + `sharing=public` to the mix track, publishes the episode
  page, and opens the next EP **pre-seeded with carried-over songs**.
- **Song memory** `sc_song_log`: permanent played/passed/carried record per song;
  ✓/✋ marks + "hide played" in the Artist Radio browser; 📜 History modal (filter +
  search). Manual ✕ removals also log as passed.
- **Public radio.html**: episode hub + per-episode pages (slug URLs; token = unlisted
  preview), mix embed, YouTube button (1.1: manual URL until upload API), tracklist
  with show info/tickets, **CSV export**, and **listener accounts** (magic link →
  `customer` role): ♡ personal playlist + CSV export + listening history
  (`listener_*` tables, owner-RLS, anon-revoked, INSERT..RETURNING-safe). Gentle
  sign-up nudges (first-visit pill + export modal) — never blocking.
- **Phase 2 later:** YouTube auto-post at finalize; Spotify/Apple Music if it makes
  sense (mixes of others' tracks generally can't be posted there — reassess).

### ✅ Scheduled drops + site presence (100)
- `sc_playlists.drop_date` = radio's OWN release tracker (decision: radio stays OUT of
  the `events`/series system — the placeholder "Come With Radio Episode 1" event is
  superseded). EP 1 drops **2026-07-23**. Dashboard has a per-station drop-date picker.
- get-station `?list=1` returns `next_drop`; homepage **pill** under Next Up teases the
  scheduled drop then flips to "New — listen" once live; radio hub shows a drop banner;
  ticker (`strip.items`) includes "Come With Radio". Finalize also drops a `stage=posted`
  card on the social calendar (`social_posts`, series 'Come With Radio').

### ✅ Genres + real prices on tracks (101)
- `sc_playlist_tracks.genres` (snapshotted at add; shown on episode page + CSV + dashboard).
- **"↻ Show info"** re-matches every track to the current pull (fills date/venue/price/
  genre — fixes sync-added + carried tracks that start blank), then a **deep price pass**:
  `pull-ra-market {prices:[ids]}` reads each RA event's public `tickets(queryType:AVAILABLE)`
  → cheapest on-sale tier as "from $X". External-ticketing events have no RA tiers → stay blank.

### ✅ Scan fix — artists showed only 1 song (sc-enrich)
- SoundCloud api-v2 pages are unreliably sized (a `limit=50` call can return 1 track + a
  `next_href`); the scanner trusted page 1. Now follows `next_href` (≤8 pages/200 tracks).
  Re-scanned all 361 cached artists w/ upcoming shows (Enamour 1→27; avg producer 8.1 songs).

### ✅ Media-link hardening — root cause of "I pasted a URL and it doesn't show" (resolve-media)
- The site rendered any pasted recap URL and **failed silently** when SoundCloud/YouTube
  wouldn't embed it. Two symptoms fixed: **DI#1** (share short-links `on.soundcloud.com/…`
  the embed player can't follow → resolved to canonical URLs) and **DI#2** (a private/wrong
  `/sets/` URL — oembed 404s; needs Berky to make it public — can't auto-fix).
- **`resolve-media`** edge fn: follows short links, strips utm_*/si, verifies PUBLIC
  embeddability via provider oembed. Event editor auto-normalizes good links on save +
  **blocks** silent failures (flagged w/ reason, "save anyway" override) + a "✓ Check &
  clean links" button. Sweep of 12 existing recap links: only DI#2 bad.
- **CSS bug fixed:** benefit recap tiles (`.ph.benefit`/`.thumb.benefit`/`.thumb.audio`)
  used the `background:` shorthand → reset size/position/repeat → hero photo rendered
  zoomed top-left. Now `background-image:` only (index.html + watch.html).

### ✅ Radio dashboard UX
- Sticky filter/search toolbar (always reachable while scrolling the artist list) +
  **collapsible** station builder (default collapsed) so the searchable artist list sits
  under the filters; default sort **Artist A–Z**; scroll preserved on expand-songs/add-track.

### ✅ Beatport — on-demand cart (skill, no always-on integration)
- No self-serve Beatport API + no purchase API (verified): pattern = Keith's own login
  token + the Beatport docs-frontend public client_id. **`/beatport-cart` project skill**
  (`.claude/skills/beatport-cart/`) matches a station's tracklist on Beatport → adds to
  Keith's cart (introspect-first internal `/v4/my/cart`) → fallback buy links. Token in
  gitignored `.beatport_token.json` (NEVER site_content — anon-readable). Runs from Claude
  Code, headless **`Build Beatport Cart.bat`**, or a desktop shortcut. Cart→checkout only.

---

## Current state — reconciled 2026-07-10 (RA Market data completeness + Watchlist + SoundCloud station)

> Migrations **088–089 APPLIED to prod**; edge functions **pull-ra-market / pull-ticketmaster /
> sc-connect** redeployed; `dashboard.html` pushed (Netlify live). All work is on the RA Market /
> Artist Radio module.

### ✅ Market data completeness (the "few August shows" + missing-artists root cause)
- **pull-ra-market only fetched ~12 pages (600 events) = all of July**; Aug/Sep shows *and their
  artists* were never pulled. Cap raised to 40 pages (~2000) → now **1011 events across Jul–Oct**
  (Aug 298, Sep 129), window ~3 months.
- **088 (`ra_artists.source`)** source-tags artists so RA + Ticketmaster coexist; both pulls now
  delete only their **own** source (pull-ra-market's window-delete had been wiping ALL rows incl. TM).
- **Ticketmaster performers now upserted into `ra_artists`** (source=`tm`, no socials/RSVP) so TM
  artists show in the artist views — previously TM wrote events only.
- **Radio now shows artists WITHOUT SoundCloud** (e.g. MISS VEE) — visible + taggable, no play/songs.
  Note: **VeeDay isn't in RA's data** (not on the RA lineup for that event) — can't pull what RA
  doesn't publish; add manually via the watchlist "create as new artist".

### ✅ Best-Nights day-of-week weighting
- `DOW_WEIGHT` (Sun..Sat = .65/.15/.30/.55/.80/1.0/1.0) folds into the night score so it **never
  calls Monday the best night**; best flipped Mon→Fri. Calendar cell dropped the confusing median
  number (shows "N shows" + weighted-score color, full breakdown on hover).

### ✅ Watchlist upgrades (089 `watchlist.actor_id`)
- **"Collaborator" reason** added; **multi-select reason filter** (toggle chips + clear).
- Each watched artist lists **upcoming nights as little boxes** (date · venue, from event lineups);
  the note now sits **inline next to the reason**.
- Collaborators can be **linked to a roster actor or created as a new artist** (stores `actor_id`,
  shows "🔗 roster").

### ✅ SoundCloud station export/sync hardening (sc-connect)
- Export **pre-validates each track** against the public API and **skips uploader-blocked/deleted
  tracks** (reported as `skipped`) instead of failing the whole playlist.
- Playlist body switched to **form-encoded Rails params** (SoundCloud rejected JSON: "Could not
  parse JSON request body").
- **Sync is now non-destructive on an incomplete snapshot**: a reorder on SoundCloud is a
  remove-then-re-add, and the API briefly returns the playlist with in-flight tracks MISSING — old
  sync deleted them (data loss). Now it trusts `track_count` and deletes **nothing** when fewer
  tracks come back, flagging `incomplete` so the UI says "still settling — sync again." Recovered
  the 2 tracks a live sync had dropped; removed a stray duplicate "Weekly station" row.

### ▶️ Open / next
- **Player still "opens but doesn't play"** — diagnosed as environmental (Chrome ad-blocker or
  third-party-cookie/Tracking-Protection blocking SoundCloud's embed, since SC's *own* ▶ fails).
  Added `encrypted-media` + a guaranteed "open ↗" fallback. Awaiting Keith's incognito test to
  confirm extension vs cookie setting; no code fix possible for a browser-side block.
- `raLoadPlaylist` can still race two empty "Weekly station" rows into existence (cleaned one this
  session) — a unique guard would prevent recurrence.

## Current state — reconciled 2026-07-08 (Full-site audit + Site Review module + engagement tracking)

> Migrations **075–076 APPLIED to prod**; `send-campaign` + `send-agreement` + **`artist-intake` (new)**
> redeployed; `dashboard.html`, `index.html`, `watch.html`, `artist.html`, `artist-intake.html` (new),
> `customer_portal.html` pushed (Netlify live).

### ✅ Email engagement tracking fixed + reconciled (2026-07-07)
- DI#2 campaign "0 opens" root-caused: Resend webhook wasn't subscribed to `email.opened/clicked`
  (now subscribed to ALL events; verified live end-to-end). True numbers recovered from a Resend CSV
  export and **backfilled**: 88 sent · 87 delivered · **38 opened (~44%)** · 2 clicked (both NMSS
  partners) · 1 bounced. **CC recipients now logged** to `mailing_events` (they were invisible).
- Campaign stats modal: data-aware hints (tracking-off vs webhook-down) + **click any card → named
  recipient list**. Survey CTA in campaign emails enlarged. **075**: audit trigger on
  `survey_responses` (submissions/deletions permanently logged).

### ✅ Artist intake + guest list ops (2026-07-07/08)
- **Artist intake**: `artist-intake` edge fn (public) + `artist-intake.html` + Artists tab "＋ New
  artist" (create directly, or copy/email the intake form). Auto-creates actor + artist role +
  self-edit link; hidden until reviewed; email-dedupe; honeypot; notifies berky@.
- **Guest list**: "Add someone new" made obvious (staged chips + no-match inline add); **Export for
  RA** button (RA bulk-upload CSV: Name/Email/Quantity/Type; Type editable in Site Editor →
  Dashboard settings).

### ✅ Full-site audit (2026-07-08) — 5 parallel reviews + DB checks; migration 076
- **Fixed**: convert-inquiry hardened (email dedupe + checked writes); equipment load checkbox
  reverts on failed save; send-agreement reports a failed status flip; fee-to-expense error explains
  the fix; **og:image/og:url/twitter:card** on index/watch/artist (social sharing previews);
  customer-portal empty state links a contact.
- **Security verified**: all 7 financial views 401 for anon; zero RLS-without-policy tables;
  new table anon-blocked. **Data checks clean** (no orphaned FKs; series contract intact).
- **NEW module: Site Review** (Insights, under Site Editor; `site_review_items`, 076) — the audit
  log lives in-app: bugs fixed / improvements / capability adds / data hygiene / saved-for-review,
  inline status editing + add-your-own. 19 findings seeded; open decisions include a dup-email actor
  pair, 3 venueless events, rate limiting on public endpoints, and an email-templates editor.
- **Workflow map** gained Artist intake + Site review steps (guest-list/RA reflected in Guests).
- **🔌 APIs map upgraded to a prioritized plan**: #1 Instagram Graph (code done — needs your Meta
  app + secrets), #2 GA4 (property + service acct, then pull-ga4-stats), #3 self-hosted **ICS
  calendar feed** (no keys, ~2 hrs), #4 TikTok (when active), #5 Eventbrite/DICE (if ticketing
  moves), #6 Spotify. RA/Partiful/Simplifi remain no-API with CSV workarounds built in-app.

### ✅ Planned-items sweep executed same day (077, commit 030f788)
Keith triaged Site Review → 8/8 planned items DONE: subscribe/inquiry-notify **rate limiting**
(subscribers.confirm_sent_at); public-endpoint **error sanitization** (admin fns keep detail);
**FROM_EMAIL/REPLY_TO_EMAIL secrets** read by all 9 senders; **email_templates** table + editor on
the Templates screen (artist update-link / intake invite / subscribe confirm / survey invite,
{{placeholders}}); **vendor categories** editable (ops.vendor_categories); social series ×4;
homepage fallback names removed (consent risk); 7 stale pre-Supabase HTML tools pruned to
archive/old-reports. Data: **Victoriarose→Miss Vee merged** (backup premerge_2026-07-08); Knicks
G5→Crossroads, Henry Showcase→1163 Putnam. 12 fns redeployed; throttle verified live.

### ▶️ Open / next
- Flip **Site Review, Pricing, Surveys, Templates** `signed_off` when ready to release to staff.
- July 4th Weekend still needs a venue; og:image logo-pin item open (explain/decide).
- API plan step 1: Meta developer app for Instagram (your action; code is waiting).

## Current state — reconciled 2026-06-29 (Impact report public + Pricing + Surveys)

> Migrations **067–074 all APPLIED to prod**; edge functions **survey-get / survey-submit /
> survey-send deployed** + **send-campaign redeployed**; `dashboard.html`, `index.html`,
> `survey.html`, and the DI#2 `impact-report.html` / `public-audit.html` pushed (Netlify live).

### ✅ Impact report → public, Supabase-backed (067)
- `events.impact_report` (jsonb) + `events.impact_report_public` (publish toggle) + anon `v_public_impact_report`.
- Event-hub **"Impact report" editor** (text, hero + inline photos, toggle). DI#2 report + public audit
  rewritten to read Supabase (localhost JSON fallback); `/staging` gate retired — the toggle is the gate.
- Homepage `#di` **"Read the #2 Impact Report"** button when published.
- Content locked: attendance **117**, DI#1 sponsors **0**, reach removed, audit goal **50%**, Yankees donor =
  New York Yankees; human-moment quote + DI#3 copy render from saved content. **DI#2 report is published.**

### ✅ Pricing tool (068, 070) — Sales, between Inquiries & Agreements
- `pricing_config` (admin single-row) + `module_registry` 'pricing'; pure engine `assets/pricing-engine.js`
  (+ `scripts/test_pricing.mjs`, 14 passing tests).
- Quote builder: DJ / rental (live from `equipment_inventory.daily_rate`) / labor / lighting / **travel
  (mileage + drive time)** / surcharges; editable defaults + per-DJ overrides; copy + print/PDF.
- **Link a quote to an event** (`events.quote` jsonb, 070), or save with no event → creates a planning event.

### ✅ Survey system (071, 072, 073)
- `surveys / survey_questions / survey_invites / survey_responses / survey_answers` (admin RLS) + anon `v_public_survey`.
- Edge fns: `survey-get` / `survey-submit` (public; token = invite or public; tags response to
  event/actor/guest/subscriber) + `survey-send` (admin; tokenized invites + Resend).
- Public `survey.html`; dashboard **Surveys** module (Audience) — builder + results filterable by event/person.
- Wired to the **impact report** (button) and to **campaigns** (073 `mailing_campaigns.survey_id`; per-recipient
  tokenized link in send-campaign; `{{survey}}` / `{{survey_link}}` placement). First DI#2 feedback survey is open.

### ✅ Campaigns
- Edit any not-yet-sent campaign; **CC** (069 `mailing_campaigns.cc`); attach a survey; rows show a 📋 survey
  badge; plain-text line-breaks render as `<br>`; survey shows in test send + preview.

### ✅ Event hub + ops
- **Guest list (expected customers)** on the Customers tab — searchable picker of existing guests/contacts +
  add-new + remove; the Customers list itself is searchable.
- **Equipment load-in checkoff** (074 `equipment_usage.loaded_at`) — persistent checkboxes, "X/Y loaded", Mark all.
- Fix: event hub reloads `audited` / `financials_released` (toggles saved but weren't re-read on refresh).
- Fix: content/showcase events show **net P&L** in the Events "Result" column (Crossroads −$1,400 was hidden).

### ✅ Other
- **Social calendar email** (✉️) — inline-HTML snapshot via `send-notice` + recipient picker (team + contacts).
- **Users** access chips colour-coded: blue = role default, green/red = grant/revoke override.
- **Homepage collective** = portrait **photo cards** (artist profile photo) instead of chips.
- **Pop-out fix:** removed click-outside-to-close (a drag-select ending off the box was dismissing forms) —
  close via Cancel / Esc only.
- **Workflow map** gained Quote/Pricing, Email campaign, and Survey/feedback steps (auto-numbered by position).

### ▶️ Open / next
- **Release to staff** (flip `signed_off` in Team → Modules): **Pricing, Surveys, Templates** are built-but-not-
  signed-off (master-only today).
- Add artist **photos** for the new collective cards; flip more artists onto the collective.
- External TODO still open: verify comewith.org as a sending domain in Resend before the first real blast.

## Current state — reconciled 2026-06-26 (Customer site LIVE + artist profiles)

> **Priorities/sequencing owned in the planning chat; this file = dashboard execution backlog.**
> Migrations **061–065 all APPLIED to prod**; edge function **artist-self deployed**; `index.html`,
> `watch.html`, `artist.html`, `artist-edit.html`, `dashboard.html` all pushed (Netlify live).
> Backup of the pre-redesign homepage: `backups/index.html.pre-redesign-2026-06-26` + tag
> `backup/2026-06-26-pre-frontend`.

### ✅ Done / LIVE on prod — public site went live (2026-06-26)
**The homepage is now the new customer site.** The old 916 KB `index.html` was replaced by a
content-driven dark "V4 hybrid" (dark Pulse base + Dance Infusion impact block + production lane).
- **Tiny CMS** (062 `site_content`, anon-read, write gated to `site-editor` module / master): every
  public text element is `data-cw`-tagged and overridden from the DB. **Site Editor** dashboard module
  edits all keys grouped into collapsible sections + a **logo system** (one upload, CSS mask auto-tints
  the brown logo to blend; updates everywhere). Donate/Ticket buttons are grouped "button cards"
  (show toggle + text + link); `$` donation tiles have a show/hide toggle that enlarges the impact card.
- **Watch page** (`watch.html`): recap videos as a gallery (YouTube + SoundCloud, lightbox).
- **Recap content** (061 `events.is_featured/youtube_url/recap_blurb` + `v_public_recap`; 063
  `events.recap_videos` jsonb): per-event Featured toggle + hero photo + **multiple** recap links
  (YouTube **and SoundCloud**), each with a custom label and **taggable to an artist**. Powers homepage
  Recent Rooms + Watch page.
- **Upcoming events show their hero photo** (064 — `v_public_events` now exposes `hero_image_path` +
  `series`; homepage event cards render a banner).
- **Photo pipeline**: HEIC→JPEG in-browser (heic2any), auto landscape-fit (16:9 blurred-fill so nothing
  crops), in-modal current-photo preview + **Remove photo**; bucket `event-photos` raised 5→15 MB + SVG.

### ✅ Done / LIVE on prod — artist profiles + collective (2026-06-26, migration 065)
`actors` gained `bio, photo_path, soundcloud, tiktok, public_profile, collective_rank, edit_token`.
Public anon views: **v_public_artists** (the collective), **v_artist_gigs** (from `event_participants`,
public/completed only), **v_artist_content** (unnests `recap_videos` tagged with an `artist_id`).
- **Public profile page** (`artist.html?id=`): photo, bio, socials (IG/SoundCloud/TikTok/web), Content
  grid (tagged recap media + lightbox), gig history.
- **Homepage collective** loads from `v_public_artists` — clickable avatar chips → profile. Currently
  **only Berky + KRNeY** are public (others toggled off but retained).
- **Dashboard Artists tab → profile editor**: show-on-collective toggle, **DJ name vs. real name**
  (only DJ name shows), order, bio, socials, photo upload/remove, bookings. Recap videos tag to artists.
- **Self-service**: `artist-self` edge fn (token-gated get/save/photo, `--no-verify-jwt`) +
  `artist-edit.html?token=` (no-login page) + dashboard **Copy / Email update link** (via `send-notice`).
- Homepage content: **removed the daytime "community" section**; **editable ticker** (`strip.items`,
  now Music · Rave · Community · Daytime · Dance Infusion · Brooklyn).

### ✅ Bug fixes (2026-06-26)
Dashboard **dark theme** now matches the site. **Active tab persists** across saves/refresh
(localStorage). **Backspace** outside a field no longer navigates the browser back. **Enter** in the
edit modal no longer submits/closes it. Events summary table gained a **Public** column, clearer
status colours (green = completed only; `on_sale` → teal) and `0`-vs-`—` for completed events.

### ▶️ Open / next (this thread)
- Fill in artist Instagram / SoundCloud / TikTok handles (Keith has them); optionally email artists
  their self-update links. Set a real **Donate link** (and Tickets when an event is on) in Site Editor.
- ~~Add a real **DI #3** event~~ - held 2026-11-14 at Signal. **DI #4 (2027-03-06) and DI #5
  (2027-10-09)** created as planning placeholders 2026-11-20 (256); DI #4 carries the committee's
  14 tasks. Feature DI #3 + recap content once the impact report publishes.
- Offered but not built: a "Edit public profile →" shortcut on the **Actors** page for dj/artist rows.

## Current state — reconciled 2026-06-24 (Operations + CRM build-out)

> **Priorities/sequencing owned in the planning chat; this file = dashboard execution backlog.**

### ✅ Done / LIVE on prod — operations + CRM build-out (2026-06-24)
Migrations **045–051 all APPLIED to prod**; `dashboard.html` pushed (Netlify live); `send-campaign` redeployed.

**Actor model is now the single source of truth.**
- **047 — legacy person/org tables RETIRED**: dropped `clients`, `sponsors`, `artists`, `contractors`,
  `artist_bookings`, `artist_notes` (+ orphaned `v_sponsor_history`/`v_artist_history`/`mv_repeat_sponsors`/
  `mv_top_artists`; trimmed the MV refresh cron). `inquiries`/`agreements`/`income`/`mileage` actorized
  (`actor_id`; customer-self RLS repointed). Entire dashboard reads `actors` — Sponsors/Sponsorships/
  Clients/Artists tabs + every picker. **No legacy-table references remain.**
- **Actors management tab** (048 `actors.status`; 049 `actors.org_id` + widened role vocab): one
  inline-editable, sortable table — add / on-hold / archive, role chips, multi-select role + kind filters,
  person→org affiliation, org→venue assignment. (Closes the "Sponsor/Artist/Vendor tab repoint" backlog items.)

**Event hub.**
- **Files tab** (045 `document_types` + `files.vendor_actor_id`): replaced Contracts; doc-type buckets
  (+ add custom), per-bucket upload, vendor = vendor-role actors only, surfaces contract-attached files
  (recovered the "lost" Signal contract).
- **Customers tab**: deduped union of participants/attendees/donors/sponsors with ticket counts + reconciliation block.
- **Overview**: type-aware (Come With Production = service framing); **Engagement & marketing** section
  (per-event IG snapshots back-dated via Log-IG; marketing spend); checklist moved to bottom.
- **Equipment** (046 `equipment_components` + `wishlist` status): inventory reconciled to the Financial
  master — serials, 6 buckets (DJ/Sound/Camera/Misc/Wire/Accessories), prices; fixed 3 wrong "retired";
  edit modal + usage history; **gear bundling** (parent↔child, auto-included on event assignment);
  wishlist; category filter on the assign popup. (Closes "Full Equipment module".)
- Venue event-history; richer Edit-core (venue **auto-fills capacity**, doors/end/description);
  new series **Come With Production** + **Content Creation** (+ `seriesToType()` keeps `events.type` in sync).

**Money / KPIs.**
- **DI#1 + DI#2 fully itemized & tied to the audit** (tickets→`ticketing`, donors→`third_party_donations`,
  per-buyer→`guest_event_attendance`); historical events backfilled (Maxwell→production, showcases→content,
  DJs incl. SPF 50). DI#1 net = $1,140-to-MS exactly.
- **Events page rebuilt as the command center**: aggregates in **three separate money models**
  (Come With Parties / Production & content ≈net-$0 / Dance Infusion charity), type-adaptive per-event
  "Result", filters (series/status/year/search/**completed-only**), split marketing cards.
- **Expenses → events** (050 `event_na`): inline event dropdown, N/A-overhead flag (Software/Equipment
  auto-N/A), clean "needs an event" list; **Simplifi import** (Category='Work Expenses', deduped, 63 added,
  5 auto-assigned, tagged `[simplifi 0624]`).
- **Strategy KPI fix** (051 `v_kpi_computed`): event-derived cards (di.*/parties.*) compute **LIVE**
  (completed-only) instead of null; +4 cards (To MS total, Net P&L total, Mailing list, Repeat attendees);
  "last updated" on cards; **audience + attendance trend sparklines**.

**Email / campaigns** (stack already deployed): fresh `RESEND_API_KEY` set; `send-campaign` gains
**test-send** + per-campaign **stats**; Campaigns tab segment picker + preview + audience confirm.
**External TODO before first blast: verify comewith.org as a sending domain in Resend.**

**Open / offered (not built):** YouTube/Instagram auto-pull API (need YT API key + channel ID / Meta app +
IG Business token); in-app Simplifi importer; ~12 small "needs an event" expenses (Elements) for Keith to N/A;
optional sortable Events headers + follower-growth-vs-prior-event delta.

### ✅ Done / LIVE on prod — staff access + social calendar (2026-06-23)
- **Migration 041 — staff access model** (APPLIED to prod): data-driven, grouped nav
  (**Sales / Operations / Finance / Partners / Audience / Insights**) rendered from
  `module_registry`; `profiles.staff_role` (`operations` / `marketing` / `full`);
  `module_registry` + `user_module_access` (+ RLS); `user_can_access_module()` helper.
  Client-side **signed-off badge gate** (non-master staff see only modules that are
  signed off **and** in their role scope, with per-user grant/revoke overrides) and a
  master-only **Team tab** (set roles, per-user access, and flip module sign-off).
  Existing sub_admin (liz@comewith.org) backfilled to `staff_role='full'`.
  **Signed off so far: Events, Team, Social Calendar** (everything else built-not-released).
- **Migration 044 — Social Calendar** (APPLIED to prod): `social_posts` + `social_post_notes`
  with **real per-module RLS** (clean leaf tables, no Events-hub coupling, so RLS was safe to
  apply here). Stage pipeline idea→drafted→review→planned→scheduled→posted→archived;
  **Timeline (default) / Board / List** views; full post CRUD; **threaded, timestamped notes**;
  read-only **snapshot export** (self-contained chronological timeline → Print / Save-as-PDF)
  to share with collaborators (e.g. Janelle) **without a login**.
- **Deployed:** `staff-access-model` merged to master (`8fa2a62`), pushed; Netlify serving the
  new `dashboard.html` to comewith.org. DB migrations **041 + 044 applied to prod**; the nav
  also added a Social Calendar module and a master-only Team module.

### ✅ DONE — staff access security APPLIED + staff logins created (2026-06-25)
All five steps shipped in one session (commit `a668661`):
1. **042 APPLIED** (per-module RLS) — **rewritten** for the post-047 actor model (the original
   draft referenced the dropped clients/sponsors/artists). Gates `actors`/`actor_roles`/
   `event_participants` (+ contracts/files/document_types); `[VERIFY]` policy names resolved
   against live prod; Events-hub carve (`can_use_events_module()` + new `can_see_people()`) intact.
2. **043 APPLIED** — **two-flag** financial gate (per Keith): `events.audited` (master-only,
   informational) + `events.financials_released` (master-only) — staff see an event's money
   **only when released**. Base-table RLS on income/expenses/mileage/ticketing/sponsorships/
   donations; money columns CASE-gated in `v_event_summary`; `security_invoker` on all **6** money
   views via `ALTER VIEW` (reconciled with 051's `v_kpi_computed` — no risky drops); anon-revoke
   re-asserted. Guard trigger blocks non-master from flipping either flag. Dashboard event hub has
   a master-only **Financial visibility** block (audit toggle + release switch; release pops a
   confirm every time, **loud red when not audited**).
3. **`invite-user` DEPLOYED.**
4. **Staff logins created** — **martin@comewith.org** + **henry@comewith.org** (both `sub_admin` /
   `operations`). (Janelle/marketing not created yet.)
5. **End-to-end gate test PASSED 17/17** (against a full seeded demo event, since cleared): anon →
   401 on all 6 views; master sees money pre-release; staff blocked (income/expenses 0 rows, view
   money NULL, company `event_id IS NULL` rows invisible); staff PATCH release → guard 400; master
   releases → staff then sees that event's money but **never** company-level finance.

**GATED BLOCKER now CLOSED (055, 2026-06-25):** `v_budget_variance` / `v_data_points` /
`mv_event_data_points` revoked from anon + authenticated (none used by the dashboard; master
reaches financials through the gated event views). income/expenses **writes** stay master-only (D1)
per Keith — loosen to `can_use_events_module()` later if ops staff should log event expenses.

### ✅ DONE — Email any actor/venue + Conversations (2026-06-25, migration 056, commit 4abe2b1)
Email from Actors / Vendors / Venues / event-hub People (individual + multi-select) via a shared
compose modal (subject tagged with source, body deep-links back via `?goto=`). Every send logs a
**Conversation thread** (056 tables + RLS: team-visible unless 🔒 restricted to master+creator+ACL;
new signed-off **Conversations** module). `send-actor-email` Edge fn (Resend); `resend-webhook`
extended to log **delivery/bounce** status into threads. Conversations screen = list → thread (reply,
internal note, visibility, go-to-source). Verified e2e on prod (delivered + bounced + restricted
visibility across martin/henry). **Residual:** inbound human-reply auto-capture needs Resend inbound
+ MX (external); replies currently land in berky@comewith.org's inbox (reply_to) — paste as a note.

### 🔁 Carrying forward
- **Round-2 module sign-off (ongoing process)** — as Keith reviews each module, flip it
  `signed_off` from the Team tab to release it to the staff roles whose scope includes it.
  Only **Events / Team / Social Calendar** are released today; the rest are built but gated.
- Events Services Agreement bug fixes + dashboard filter/sort (tracked under "Still-open bugs");
  MSA e-signatures (tracked under "Parked" — still hard-blocked by the financial-view fix below).

### ✅ Done / LIVE on prod — cumulative (through 2026-06-16)
- **Migration & cutover (0–11) + KPI/metrics + money model (015–022)** — Strategy tab, entry forms
  (Log Event / Numbers / Edit Target + create/retire-metric), feedback log + Notes, event edit +
  soft-delete, Add Sponsor, per-event Money panel; canonical revenue/P&L (net P&L incl. tickets).
- **DI #2 impact report + public audit + reusable `/staging/` gate** — "% to mission" framing,
  founder-contribution note. Gated; **not yet public** (consent sweep — see Parked).
- **Data architecture 023–028 APPLIED to prod AND POPULATED with reconciled DI data** — actors /
  roles / event_participants, content_items + tags, workflow (tasks / templates / contracts / files /
  budget_lines + variance / touchpoints), metric_definitions + v_data_points (+ nightly rollup).
  DI#1 loaded at **39% to mission**, DI#2 at **31%**; role-overlap proven (Keith = dj+donor+sponsor+
  team; Crossroads = vendor+sponsor); 17 actors, 5 DI#2 DJ participants, 12 sponsorships; no dup
  actors; anon-401 holds. (`events/dance-infusion/DI_DATA_LOAD_LOG.md`.)
- **Migration 029** — `sponsorships.sponsor_id` nullable (sponsorships attach to actors) + `actor_roles` `donor` role.
- **Tools deployed + admin-gated** on comewith.org — `/tools/actor-inspector|test-checklist|visualizer.html`.
- **MODULE SERIES — Event Hub & Guest layer (migrations 030–040), all live on master/Netlify:**
  - **Event Hub** (sprints 1–2): per-event detail page — Overview/People/Tasks/Money/Equipment/Contracts/Files,
    stage stepper, day-of generator, multi-role participants (`roles[]`), audit triggers, `v_actor_full`,
    bulk add/edit, inline Money fix, contract docs, IG-followers KPI capture.
  - **Venue / contact matrix** (sprint 3a): Venues tab, `venue_contacts`/`vendor_contacts`, "last time" lookup.
  - **Conditional workflows + template editor** (sprint 3b): `events.cw_providing_gear`, gear-aware generation,
    outreach templates auto-assigned via the matrix, in-dashboard Templates editor (future-only), grouped assign picker.
  - **Chain fix** (sprint 4): venue-save display fix, ONE gear task + equipment sheet, venue-as-counterparty
    (`venues.actor_id`), delete-stays-deleted; actors-only historical backfill (DI#1/showcase participants, Signal contacts).
  - **Attendee + Guest module** (sprints 5–7): `guests`/`subscribers`/`guest_event_attendance`, DI#2 ledger import
    (people-only, money never written), guest→actor graduation (`guests.actor_id`), Guests tab w/ lifetime stats +
    filters (subscribed = mailing list), returning-attendee KPI **fixed (fuzzy name+email; DI#2 returning 1→12)**,
    mission/business spend split (DI = MS-Society mission vs CW Parties business).
  - **Counts (prod):** guests **97**, subscribers **86** subscribed (11 opt-out-respected), actors **38**, attendance **108**.
  - **Money discipline held:** no financial rows written from any backfill; DI#1/DI#2 `v_event_summary` unchanged throughout.

### 🟡 Held (committed locally, push held for Keith)
`261797d` (029 + DI load log), `5cbb51e` (roadmap backlog). (Module-series work 030–040 is pushed to master.)

### 🚫 GATED BLOCKER (hard dependency — keep)
**Financial-view security fix — BEFORE any customer/external login:** revoke the 5 financial views
(+ `v_budget_variance`, `v_data_points`, `mv_event_data_points`) from `authenticated`, re-issue as
`security_invoker` over RLS-gated tables (non-admins get ZERO rows); negative tests pass on staging
first (`tools/test-checklist.html` → Security 🔴). ⚠ Covers **existing `customer`-role logins too**
(they're `authenticated`; views revoked from `anon` only today). The dormant actor-self RLS tier is
built (024/026) but **no non-admin login is provisioned**.
>
> **⚠ Update 2026-06-23 — staged migration 043 is the START of this fix, not the whole thing:**
> 043 rebuilds the **5 money views** (`v_event_summary`, `v_kpi_event_financials`, `v_kpi_parties`,
> `v_kpi_dance_infusion`, `v_kpi_dashboard`) as `security_invoker` and gates them on
> `is_master_admin() OR events.audited`. It does **NOT** yet touch **`v_budget_variance`,
> `v_data_points`, or `mv_event_data_points`** — extend 043 (or add a follow-up migration) to cover
> those three before declaring this blocker closed. Also note the **model differs**: 043 implements
> *staff-audited gating* (staff see audited events), whereas this blocker was written for
> *customers/external get zero rows*; reconcile the two intents when applying. As of now **one
> `sub_admin` login (liz) exists** and can still read all of these views via REST — see the staged
> "KNOWN GAP" above.

### 🟦 Queued (dashboard backlog — order owned in planning chat)
1. **Audit cleanup follow-up** — approve the 6 same-human guest↔actor links + review the 8 variant pairs
   in `GUEST_ACTOR_AUDIT.md` (Keith's manual call; includes family records like Francis/Theresa Berkman).
2. ~~Artist module~~ / ~~Vendor module~~ / ~~Sponsor tab repoint~~ / ~~Full Equipment module~~ — **DONE 2026-06-24**:
   legacy tables retired (047), unified **Actors** tab (roles incl. artist/vendor/sponsor + org/venue links),
   and the full equipment module (buckets, edit, usage history, bundling, wishlist) all shipped.
   Remaining slivers: per-role detail tables (`actor_artist_details`/`actor_vendor_details`) if richer
   per-role fields are wanted; equipment **rental ROI / rental-vs-own-use** view.
- Carryover smaller items: actor-inspector "Events" section; Tools nav in the dashboard;
  DI#2 thank-you/survey send; `third_party_donations` actor FK (donations still text `donor_name`);
  YouTube/Instagram auto-pull API; in-app Simplifi importer.

### ❓ Decisions waiting on Keith (block nothing)
- **Cold subscriptions** — keep or drop the ~20 attendees who never ticked RA marketing opt-in.
- **81-name door list** (no emails) — import comps as guests or leave out.
- **Audit merges** — which of the `GUEST_ACTOR_AUDIT.md` same-human links / variant pairs to approve
  (3 flagged pairs are likely *different* people — do not merge).

### ⏸ Parked (each its own session)
- **Actor onboarding + MSA e-signing** — hard-blocked by the financial-view fix above.
- **Roadmap planning tool** — buy not build (Notion vs Trello); separate from this dev roadmap.
- **Flywheel redesign** — `ComeWith_Strategy_Dashboard.html`.
- **`equipment_usage` UI wiring** into the Log Event panel (schema ready in 024).
- **KPI views repoint `series` → `type`** (series exact-match contract kept for now).
- **Impact report → public** — consent sweep (sponsors/team/artists/raffle; Yankees-hats donor) +
  fill placeholders + remove the 2 `/staging/` guard lines; set dashboard `di.cost_to_raise` → 60%-to-mission.
- **Smaller dev items** — Expenses CSV import; per-event line-item editor; reactivate-metric UI;
  `FORM_DEFS` `created_by`-aware handler; DI dashboard `event_date` display fix.

### 🐞 Still-open bugs (re-verify when next in that flow)
- Events Services Agreement (payment-method/recording-rights buttons, fee-total auto-update, client
  auto-populate); dashboard tabs need filter/sort. **Both task boards got filter/sort
  2026-08-25** — the rest of the tabs have not.

---

## Parked options (built, not in active use)

### 📧 Email-to-create ingest (parked 2026-07-27 — per-mailbox cost)
`ingest-email` edge function is BUILT, DEPLOYED, and end-to-end tested (creates
events/expenses/tasks from a templated email; gated by `INGEST_SECRET`; emails a
✓/✗ confirmation back). NOT wired up: it needs an inbound email address pointed
at it, and a dedicated mailbox (Google Workspace etc.) is charged per user, which
we're avoiding for now. **If revisited:** Cloudflare Email Routing gives a free
inbound address (no mailbox) → an Email Worker POSTs to
`…/functions/v1/ingest-email?key=<INGEST_SECRET>`. Template + parser already
support EVENT / EXPENSE / TASK. Function + secret remain in place; just wire an
inbound route to activate. See `supabase/functions/ingest-email/index.ts`.

---

## Reconciled 2026-08-04 — SHOW counter (global) vs episode number (per series)

Two numbers had been sharing one word. **`station_no` = the SHOW counter** — every
broadcast we have ever put out. **`edition_seq` = the episode number inside a
series.** While the NYC weekly was the only series those were the same number, so
both rendered "EP n". The Elements edition broke it: its Ep1 is the 4th show, so
the Control Center read `EP 4 · Come With Elements Radio — Ep1`.

- **Renamed to SHOW** wherever the global counter is displayed: `dashboard.html`
  (44 sites, incl. the per-track ✓ played / ✋ passed / ↩ carried-from badges),
  `radio.html`, `dj.html`, `index.html`, `sc-connect`'s social-post title. Every
  `EP ` occurrence was audited first — all were the global counter.
- **The rendered video deliberately keeps "EP"** — that label is audience-facing,
  so `make_episode.py` now draws the EDITION's sequence when there is one. An
  Elements video says EP 1, not SHOW 4.
- **Migration 137** (APPLIED to prod) rewords the two functions that had the
  string baked in: `radio_publish_station`'s auto social-post title and
  `sc_tracks_block_closed`'s error. Introspected first — those were the only two.
  Post-apply checks: 0 functions still say `EP `, both revokes survived the
  `create or replace` (anon/authenticated still cannot execute
  `radio_publish_station`), trigger still bound, and the guard was fired against a
  live episode inside a rolled-back probe → `SHOW 1 is live — reopen the episode…`.

**Renumbered to broadcast order** (`scripts/renumber_shows.py --apply`, signed off
by Keith). `station_no` is handed out at CREATION, not at airtime, and the Elements
editions were planned after NYC Ep3 but drop two weeks earlier — so the counter ran
3=NYC Ep3 (Aug 20), 4–7=Elements (Aug 6–9). A count of total shows that runs out of
order isn't one.

| | 1 | 2 | 3 | 4 | 5 | 6 | 7 |
|---|---|---|---|---|---|---|---|
| **was** | NYC 1 | NYC 2 | NYC 3 | Elem 1 | Elem 2 | Elem 3 | Elem 4 |
| **now** | NYC 1 | NYC 2 | Elem 1 | Elem 2 | Elem 3 | Elem 4 | NYC 3 |

Elements Ep4 is now **SHOW 6** — 2 NYC + 4 Elements, which is the count Keith was
working from. The script refuses to move a published episode (1 and 2 never
moved; their slugs are untouched), parks numbers in a high range first because
`station_no` is uniquely indexed, and remaps
`sc_song_log.played_station_no` / `passed_station_no` / `sc_playlist_tracks.carried_from`
— those store the NUMBER, not a foreign key, so they would otherwise point at the
wrong show (2 rows moved 3→7). Verified after: 0 out-of-order, 10 distinct numbers
for 10 rows, 39 played rows for shows 1–2 intact. Inverse mapping to undo:
`3->4 4->5 5->6 6->7 7->3`.

---

## Reconciled 2026-08-03 — Elements: uncapped songs + Thursday scope

**Every song cap removed.** Three of them, all invisible in the UI — a short crate
reads as "that's their catalogue", so nobody knew to look further:

| where | was | now |
|---|---|---|
| `elements_sc.fetch_songs` | `want=15`, `max_pages=6` | `want=None` (whole catalogue), 40 pages |
| `dj-station` per artist | `.slice(0, 12)` | none — the 15-min length filter stays |
| `elements_disco.py` | its own 15-item, one-page copy of the rule | imports `fetch_songs` |

Above & Beyond went 15 → **404** songs, A-Trak → 222, ATLiens → 208. `sc-enrich`'s
`.slice(0, 200)` is left alone: it is a jsonb storage guard and nobody is near it.

Two real bugs fixed inside the fetch:
- **Album/playlist tracks came back as id-only stubs.** No duration → the length rule
  read 0 ms and dropped them as clips, so the container merge (added precisely to
  reach catalogues that live in albums) was silently losing them. Now hydrated 50 at
  a time via `/tracks?ids=`.
- **Ownership fell back to "assume ours"** when a track carried no `user`. Harmless on
  `/users/{id}/tracks`, wrong on a container — a DJ's playlists are mostly other
  people's music (Elkind's hold 1,364 tracks, none of them theirs). Containers now
  reject an unprovable owner; `/tracks` still assumes.

**The 0-track artists were three different problems, not one.** Of 19 (not 13):
- **13 are correct matches with genuinely no short-form music** — Lightcode posts
  20-minute guided meditations, Sirens a 60-minute podcast series, Koopmusik live
  sets. 0 songs is the right answer; they are DJs, and `is_producer=false` says so.
- **2 were wrong profiles, conclusively** — repointed by `elements_repoint.py`:
  `Diis` → `@diisdiis` (Brooklyn, credits read "Diis", one track titled *Practice
  Before Elements*); `Cloud Conductor` → `@mderagon`, whose display name is literally
  "Michael Deragon/Cloud Conductor" → **18 songs** recovered. The shell rows were
  deleted so they can't be read as those artists again.
- **3 are still unresolved and deliberately NOT auto-repointed** (see Open / next) —
  a confident-looking wrong guess is worse than a blank, because nobody re-checks a
  profile that looks filled in.

**Thursday (Ep1) now carries the whole festival.** Fri/Sat/Sun stay scoped to their
own night; Thursday is the early slot with a 10-act bill, so `elements_thursday.py`
scopes it to **every producer on the bill, all four days** — 139 artists, ordered
Thu → Fri → Sat → Sun → Disco Den, each tagged with the day it plays. Mix-only acts
are left out rather than padding the crate with dead ends. The day map is derived
from what Ep1–4 already hold, not re-declared, so there is no third copy of the
lineup to drift.

`dj-station` v8 emits `day` per artist + `scope.reach`; `dj.html` gained day filter
chips and a matching blurb. Song rows now render **on expand** — 139 artists × all
their songs is ~8k rows, and building them up front locked the page on a phone.

**Third bug, caught by reconciling the live response against the cache** (8,138
served vs 8,198 stored — worth chasing, not rounding off): a name that exists under
more than one source matched the wrong `ra_artists` row. Brainrack and Flash Gea are
on the Elements bill *and* have thin RA rows with `soundcloud = null`; `byName[n] =
byName[n] || a` kept whichever PostgREST returned first, so both were served an
EMPTY crate while 35 and 25 songs sat in the cache. Now ranks candidates by
"has a profile", then followers. This was hitting **every** edition, not just Ep1.

Verified live on all four: Ep1 139 artists / 8,198 songs, Ep2 (Martin) 85 / 3,704,
Ep3 (Henry) 83 / 3,057, Ep4 82 / 2,816 — cache and wire agree exactly, no DJ sets
leaking through, every artist day-tagged. Ep1's payload is 2.0 MB.

`elements_thursday.py` is re-runnable. The first cut derived the day map from the
episodes' own `dj_search_params`, which meant a second run read back the 139 artists
it had just written into Ep1 and collapsed Fri/Sat/Sun into "Thu". It now parses the
`LINEUP` / `DISCO` literals straight out of the sibling scripts with `ast` (they
execute at import, so they can't be imported) — never take your own output as input.

Files: `Radio/Elements-26/elements_sc.py`, `elements_disco.py`, `elements_tool.py`,
`elements_repoint.py` (new), `elements_thursday.py` (new), `dj.html`,
`supabase/functions/dj-station/index.ts`.

**The station builder was hiding its whole toolset on planned episodes.** ⇪ To
SoundCloud, ↺ Sync from SoundCloud, 🎛 Import Rekordbox, ＋ Add song, 🛒 Where to
buy, ⛶ Arrange, ✎ Details, 📅 drop date, 🗓 tasks and 🚀 Go live were all behind
`isWorking = status === 'building' || 'testing'`. Every episode created by
"➕ Plan a future episode" (130) has status **`planned`** — which is all four
Elements editions — so those opened a builder with only ▶ Play and 📋 Copy.
Nothing had been removed; it was gated on the wrong states.

Replaced by one helper, `raIsEditable()` = **not live and not archived**, which is
exactly what migration 135's trigger enforces, so the buttons you can see and the
writes the database accepts can no longer disagree. It now backs both `isWorking`
sites, the add-track guard (`raStationClosed`), the Rekordbox import and the track
editor. Verified across all five statuses — planned/building/testing editable,
live/archived not, guard agreeing with the gate in every case.

Nothing was needed server-side: `sc-connect`'s export / sync / upload_mix /
finalize carry no status check, and `radio_publish_station` / `radio_publish_due`
accept anything that isn't already live. The ④ Release tick now keys on a mix
being attached rather than `status === 'testing'`, so it lights for every edition.

> **Deploying edge functions:** the CLI (2.111.0) rejects the newer `sbp_v0_…` PAT
> with `LegacyInvalidAccessTokenError`. Use the Management API multipart endpoint
> `POST /v1/projects/<ref>/functions/deploy?slug=<slug>` with `metadata` + `file`
> parts — and send a browser `User-Agent`, or Cloudflare answers 403 code 1010.

---

## Reconciled 2026-07-30 — EP 2 release, Come With Radio module, shared-song-pool

Session ran with **Martin** (sub_admin) rather than Keith. Standing asks captured in
memory: give a severity read before structural changes; reproduce artist names
byte-for-byte; flag a 0-track/low-follower SoundCloud match instead of storing it.

**Shipped to prod**

- **Migration 134** — nav label `Artist Radio` → **Come With Radio** (module key stays
  `ra-market`; role grants and the workflow map reference it).
- **Migration 135** — trigger blocking track INSERTs on a **live/archived** episode. A
  trigger, not RLS, because `dj-station` and `sc-connect` insert with the service role
  and bypass RLS. Removing/editing stays allowed — that is the fix-a-mistake path.
- **Migration 136** — shared song pool: `sc_playlist_tracks.added_by` (default
  `auth.uid()`) + `sc_track_marks` (claimed/maybe/veto, one row per person, admins read
  all / write only their own). Episode-scoped by choice.
- **`radio-publish-due` edge function (new)** — the scheduled release now oembeds the
  mix, flips `sharing=public` when needed, then publishes. pg_cron repointed to it;
  `radio-publish-backstop` keeps the SQL path as a safety net. This is the EP 1
  dead-embed fix.
- **`sc-connect` v15** — action `find_mix` retrieves the mix from `/me/tracks`
  (including private uploads) by runtime match. Pasting a link is now the fallback.
- **`get-station` v14** — episode-list artwork order fixed to
  `cover_url → SHOW artwork → track art`; a track's cover was appearing as the
  homepage lead card.
- **`dj-station` v5** + dashboard — songs-not-DJ-sets enforced at READ time.

**Come With Radio module (dashboard)**

Control Center is now the landing view. The ⛶ Arrange pop-out is a rekordbox-style
track table — sticky columns, Camelot tinted by wheel position, energy as a star
rating, **resizable columns persisted in localStorage** — plus "Added by" and "Calls"
columns for the shared pool. Beatport panel gained a Network-tab token walkthrough.

**Elements pool clean-up**

`elements_tool.py` was writing DJ sets as songs (45s floor, no ceiling): 251 rows
across 73 artists. Rule extracted to `elements_sc.py` and now enforces length +
ownership + **publisher credit** (`publisher_metadata.artist`, which caught
`LEVEL UP - The Other Side` sitting on Zingara's profile) + **duplicate collapse by
clout** (likes+reposts+comments). 157 artists re-pulled. KETTAMA was matched to a
9-follower impostor — real profile pinned.

**Beatport**

The cart API **works** (14-track cart filled). Contract recorded in the APIs map and
memory; the map's "NO purchase API" claim is corrected.

**EP 2 released** — 19 tracks, video at `Radio/Week 2/CWR_Ep2_YouTube.mp4`, tracklist
synced to the site, 19/19 genre + show, 17/19 release dates, scheduled 3pm.
`Radio/NOTES_WEEKLY_RELEASE.md` is the new runbook.

**Open / next**

- **Supabase auth email is capped at 2/hour** — no custom SMTP. This blocked Martin's
  magic link AND silently throttles listener signups. Needs Resend SMTP in the
  Supabase dashboard, then raise `rate_limit_email_sent`. **Highest priority.**
- Marks show only in ⛶ Arrange — not the main tracklist or `dj.html`.
- ~~The radio window can only start today~~ — **resolved 2026-08-15.** The window takes
  any start date, `dj-station` reads it off the episode, and the pulls take `from`/`to`
  out to 180 days. Deployed, **not yet clicked in a browser** (CARRYOVER Parked #1).
- ~~The dashboard silently loaded at most 1000 rows per radio query~~ — **resolved
  2026-08-15** via `sbAll()`. Any NEW radio query must page too — LEARNINGS §18.
- **No cron pulls the market.** `cron.job` runs only publish/retention/YouTube, so the
  discovery pool is only ever as fresh as the last manual "↻ Pull shows". Unresolved.
- ~~13 Elements artists have suspicious 0-track SoundCloud matches~~ — **resolved
  2026-08-03**, see "Elements: uncapped songs + Thursday scope" below. 18 acts still
  show 0 songs and that is the CORRECT answer: they only ever post DJ sets.
  Still worth a human eye: **MLE** (verified `@mlemusicc` has 0 uploads; `@mle8`,
  same city, holds the music), **Sirens** (`@sirens_la` is an LA podcast — may be a
  different act than the one billed), and **DJ Dad** (no confident match exists).
- Version variants (`Toys` vs `Toys (Extended)`) deliberately NOT collapsed — 306 rows;
  awaiting a decision.
- EP 2 artwork is portrait 3:4, so covers letterbox inside the square. Square export
  wanted.
- EP 2 auto-post has no caption — **left to Janelle**. Instagram posting still isn't
  wired, so social posts are reminders.
- Beatport metadata write-back for stations generally; 2 EP 2 tracks have no release
  date (a DJ edit and a Bandcamp-only remix — genuinely absent).

---

## 2026-08-20 — FP&A completed, and the ecosystem audited

**Done.** Migrations 177–194.

- **Payables** — `expenses.status` (accrued → invoiced → paid), `v_payables`. Each view
  picks a basis: P&L counts all three; cash, capital and the 1099 count only `paid`, and
  the 1099 year is now the year it was **paid**.
- **Reconciliation on assign** — a real charge merges into the commitment it settles,
  `external_ref` moving to the survivor first so a re-push cannot resurrect the duplicate.
- **Forecast lines** — money that is planned but not promised, on `budget_lines` scope
  `'event'`. Structurally invisible to the P&L. LEARNINGS §35.
- **Per-event P&L** — the company P&L's own table, scoped to one event, with Forecast /
  Booked / Settled / vs-plan columns and inline editing.
- **Data Health** — 29 checks, waivers with a reason, a nightly auto-link + audit at
  07:00 UTC that writes a summary every run. New master-only module.
- **Events list** — type / stage / status / public inline, state banding, multi-select
  filters, a "not completed" shortcut.
- **Staged recap videos** — a private SoundCloud or YouTube link can be saved on an event
  and kept off the site until its track is public.
- **Security** — 183 guarded three SECURITY DEFINER functions reachable by any signed-in
  listener; **185 closed a live leak of the financial ledger to anonymous callers**; 186
  revoked three internal views. LEARNINGS §37.

### 2026-08-21 — the content list, and the last public view

- **Content module: the timeline view is now a LIST view**, built to the events-list
  spec — same table, same banding, names as links with rename behind the pencil,
  multi-select chip filters, and stage / scheduled date / channels / pillar editable in
  place. The timeline is **deleted**; views are Calendar / List / Board.
  `channels` (an array) and `content_pillar` (free text) needed non-obvious controls so
  that editing a row cannot silently narrow the value — LEARNINGS §38.
- **Security — 187** revoked `v_kpi_targets_current` from anon, the last knowingly-public
  internal view. 186 had left it granted on the premise that `tools/visualizer.html`
  read it with no sign-in; the page has loaded `/staging/guard.js` all along, and its
  other two sources already answered `200 []` / `401` to anon, so nothing was relying on
  the grant. **Nothing in `public` is anon-readable now except the public site feed.**
  LEARNINGS §39.

### 2026-08-21 (part two) — invoicing, end to end

- **Invoices (188–194).** Raise one from the Income list or an event's Money tab;
  it bills income rows that already exist and never creates revenue. Sending moves
  them `accrued → invoiced`; paying in full moves them to `received`. The client
  gets a real PDF attached plus a tokenised link to a branded page with Pay
  buttons. Per-line and whole-invoice discounts, optional tax, deposits and
  partial payments, and a History block carrying sends, opens, payments, notes and
  the Resend delivery status of each send. LEARNINGS §40.
- **A dependency-free PDF writer** (`invoice-doc/pdf.ts`, standard-14 Helvetica),
  unit-tested from Node and validated by an independent parser. The repo had no
  PDF path before this.
- **Payment rails are configurable** — PayPal and the Bluevine wire have their own
  structured fields; anything else (Venmo, Zelle, Cash App) is a row in
  `invoice_settings.extra_methods`.
- **Two bugs worth remembering rather than just fixing:** `invoice_settings` had
  its grant revoked, which made the screen unopenable by everyone including the
  owner (§41 — grants are checked before RLS); and the invoice editor leaked its
  modal chrome into the next screen twice, once as width and once as a missing
  submit button (§42).

**Parked (design-first).**
- **Bluevine reconciliation.** Recording a payment settles the income behind an
  invoice, but nothing matches an imported bank deposit to an open invoice.
  `invoice_payments.income_id` / `auto_matched` exist for it. Wants a suggested-
  match queue confirmed by a human, not an unattended matcher.
- **Card / ACH pay-now.** Bluevine's invoicing is Stripe underneath with no public
  API, so it cannot be driven from here. The path is Keith's own Stripe account
  plus a "Pay by card" method — a settings row, not a rebuild. Wait for a client
  to ask.
- Company-level forecasting: event-scoped forecast lines and period budgets do not talk.
- Soft-delete parity for `ticketing` / `sponsorships` / `third_party_donations` — needs
  ~10 views updated in the same change or it leaves ghost revenue.

**Backlog.** Bulk photographer credit for 502 photos — needs a bulk action on the Photos
tab, and `pruneSelection()` read first (§28); `v_pipeline` reading forecast revenue lines
as well as `expected_revenue`.


## 2026-08-21 — Task templates became named sets, applied one reviewed step at a time

**Done.** Applying a template to an event is no longer a bulk insert you inspect
afterwards. The decision and the write are separate — `plan_event_tasks(event, set)`
returns what would be created and writes nothing; `generate_day_of_tasks` loops that
plan and inserts. The dashboard walks the plan a step at a time in the ordinary task
form, prefilled, with per-step **Skip** (this event only) and **Create remaining N
unedited**. Migration 195, plus `tasks.template_id` so a step renamed at creation time
is still recognised as that template's step.

**Done.** Templates are now named **sets** (`task_template_sets`) rather than one flat
list per event type. `task_templates.event_type` is **gone**; any set applies to any
event and you pick which at apply time. The three existing groups became `Party —
standard` (11 steps), `Dance Infusion — standard` (14), `Showcase — standard` (2), so
no event changed behaviour. The Templates page is CRUD over sets — create, rename,
duplicate, deactivate, delete — with steps managed inside a set.
`events.task_template_set_id` records which set an event runs and is what the calendar
gap panel measures against. Migration 196.

This supersedes the "in-dashboard Templates editor" line in the sprint-3b entry above:
that editor was per-event-type, and per-event-type no longer exists.

**Parked.** Nothing has been exercised in a browser yet — the flow is verified at the
data layer against prod (planner output, RLS as a real authenticated admin, the 3b
suite, `node --check`, headless form assertions), but the modals themselves have not
been clicked. That is the next session's first job.

**Parked.** If the set picker gets long, sort it by how often a set is used on similar
events. A sort — resisting the urge to make it a filter, which is the coupling 196
deliberately removed.

**Backlog.** A "skip the rest and stop" control in the review queue (Cancel/✕ already
does this and reports honestly, so it's a nicety).

---

## 2026-08-21 — Planning: FP&A on units of business, not on events

**The ask.** Keith ran budgets and forecast-vs-actual at Maersk, weekly at times and
usually twice monthly, and wanted the tool to do that job: update future numbers easily,
keep actuals lined up against them, and let him pull levers rather than read reports.
He was explicit that hitting a committed budget matters *less* than continuously
re-forecasting expected earnings — and that the same structure should later serve a
goods business deciding how many units of each SKU to order.

**The discovery.** `budget_lines` already held a hand-built forecast in almost exactly
the right shape — 37 rows, $33,469, one income and one expense line per unit ("Come With
Party #1 (7/11)", "DJ Gig #1", "Equipment Rental #1..#6"), plus standing Marketing and
Software. It could never have produced a variance number: those rows put the *unit's
name* in `category`, and `v_pl_monthly_vs_budget` joins plan to actual **on category**.
Every line had reported 100% variance silently since it was written. The dashboard then
fetched that view on every P&L open and built a `planned` lookup it never read — a
variance feature wired to nothing, on top of a join that could not succeed. LEARNINGS §47.

**Done.** A **Planning** board (Finance, master-only), built on `plan_offerings` — a
repeatable *unit of business* rather than an event. `creates_event` is a flag (a rental
books none) and `scale` is abstract with a per-offering label ("Paid attendance",
"Units"), because the same four tables have to model a SKU later. Three line bases:
`per_unit`, `per_scale`, `pct_revenue` (expense-only by constraint — a
percent-of-revenue income line is defined in terms of itself). Volumes are the lever;
changing one moves the headline, contribution and statement instantly, which is why the
arithmetic exists twice, in SQL for truth and JS for the levers. Columns read three
months back as actuals then forward across a rolling 6, switchable to 9 or 12.
Migrations 197–202.

`v_event_contribution` closes the loop backward: each completed event's real
contribution next to what the model predicted. First reading — every event under model,
Come With 7-11 at **−$900** against a modelled **+$1,150**.

**Decision — a published round is frozen by TRIGGER, not by the dashboard.** A
client-side guard is bypassed by any REST token, and actual-vs-forecast is meaningless
if the forecast can be improved afterwards. Publishing *snapshots* the live plan rather
than closing it, so the working plan stays editable forever — what a rolling forecast
needs. `plan_publish_round()` does the copy in one transaction because the freeze
trigger makes a multi-step client copy impossible to do safely.

**Decision — the legacy 37 rows were preserved, not migrated.** `budget_lines` gained
`version_id`; the planner reads only rows that carry one. The old forecast survives as
history and cannot double-count against the offerings seeded from it.

**Decision — seeded models are labelled, not laundered.** Amounts are Keith's own
figures and real ticket/attendance history. The P&L *category* behind each legacy lump
is not recoverable (the $1,200 against a party covers venue, talent and marketing as one
number), so every seeded line is `needs_review` and its offering reads `provisional`.
Offerings with no cost line report `has_cost_model = false` rather than a confident 100%
margin, and no `$0` line is written where the truth is "not modelled". LEARNINGS §48.

**Parked.** Nothing has been clicked in a browser. Verified at the data layer against
prod — the seed previewed inside a rolled-back transaction, all four views returning
sensible numbers, grants confirmed with `has_table_privilege` — and the inline module
parses. First job next session.

**Parked.** Turning a planned unit into a real event. `plan_offerings.event_type` +
`series` exist so a unit knows what it would become; there is no button. This was the
other half of the ask.

**Parked.** Saved scenarios ("Plan B vs Plan A"), cash runway against the $5,000 float
(`v_cash_position` already has what it needs), and charting forecast drift across frozen
rounds (`plan_publish_round()` stores the history; nothing reads it yet).

**~~Open risk~~ CLOSED 2026-08-22.** The anon REST sweep had not run against the nine
new objects, because the build machine had no publishable key. It turned out not to be
a machine constraint at all: the key is public by design and ships inside
`dashboard.html`. Added to `.env`, swept, **0 FAIL — all nine blocked (401)**, with the
key proved live first.

**Also done.** The P&L's KPI cards were rendering white-on-cream: the stylesheet used
`var(--panel, #fff)` and `--panel` is defined nowhere in the file. Re-toned onto the
real dark palette, along with the total/profit bands, the payee picker and the
charge-detail inputs, which carried the same fallback under `color: inherit`.

---

## 2026-08-25 — One task board, and emailing the view you're looking at

**Done.** The event hub's Tasks tab was a stack of rows with the assignee and due
date buried in a subline. It is now the *same table* as Calendar & Tasks — star,
task, assignees, priority, due, inline status, edit/delete — with the calendar's
whole filter bar (search, status chips, assignee, priority, bucket, due horizon,
milestones-only, unassigned-only, clear-filters, N-of-M count) and sortable
headers. Only the Event column and filter are dropped: every row on an event hub
is already that event's.

**Done.** Both boards can now email their list, and both send the **current
view** — the active filters, in the order on screen — rather than everything.
Default is a flat list in screen order; a checkbox restores the grouped
Overdue/In-progress/Blocked/To-do layout. The filter travels with the mail in the
subject, a scope line and an *N of M* note, because the recipient cannot see your
filter chips (§50). `buildTasksEmailHtml` and the filter-wording helpers are
shared by both boards rather than copied.

**Fixed along the way.** A stale assignee filter carried between events and could
silently empty the board; `hubSetTaskStatus` didn't re-render, so a task marked
done sat in a list that filters on status; and typing in either board's search
box threw focus to the body — one character per click, a bug the calendar had
had unreported because nobody had used the search.

**New:** `scripts/test_task_email.mjs` (30 checks). It runs the real functions
lifted out of `dashboard.html` rather than grepping their source, so a refactor
that changes behaviour fails it.

**Open, and the reason the next session starts there:** prod is on migration
**203**, the repo stops at **202**. `203_plan_line_quantity.sql` was applied from
the laptop on 2026-08-22 and never committed. Its effect was recovered by
introspection (`plan_offering_lines.quantity numeric default 1 NOT NULL`) but no
replacement was authored — a different `sha256` would make the drift permanent
instead of loud. **Next migration number is 204.**

**Also:** the close has been claiming to verify five financial views that
`check_anon_exposure.py` does not test (§51). Prod was fine; the check was
decoration. `scripts/check_financial_views.py` now asserts all five by name, and
both scripts run at every close.

---

## 2026-08-25 (part two) — Gear Watch: all four sources live

**Done.** eBay now scans automatically 3x/day. It had **never run once** since the
tool was built — and not because of a bad key. eBay disables a production keyset
until the account has a working Marketplace Account Deletion endpoint, and a
disabled keyset answers `401 invalid_client`, byte-for-byte what a wrong password
returns. New `ebay-account-deletion` edge function (deployed `--no-verify-jwt`)
answers the challenge hash. Once verified: `NOT CONFIGURED` → `ok — 173
listing(s)`, and the scan's reach went **173 → 346 listings, 4 → 13 matches**.

**Done.** "Run scan now" had **never succeeded** — 19 runs logged, all cron, zero
manual. It was the only path that ran Facebook, whose Apify scrape blocks until it
completes; four targets blew the 150s wall clock and returned 546, and since the
run row is written last, every press left no trace. Now split: **Run scan now** =
the free three (6.9s), **Scan Facebook** = its own button, 110s deadline, cost
confirm. Facebook **rotates** across targets so the tail of the list is not
permanently unsearched, and reports `PARTIAL` naming the gear it did not reach.

**Found:** 5 new hits from the first real Facebook run, including a score-**80**
CDJ-3000 "up to 4 available", $2,000, New York NY — **still unreviewed**, and item
4 at the top of CARRYOVER.

**The correction (§52).** The Supabase Management API returns a **SHA-256 digest**
in a secret's `value` field. Reading a credential back and judging it by its shape
judges the digest. That misread produced two wrong rounds of "your keys are
invalid" before the real cause — the disabled keyset — surfaced. A secret is
write-only: it can be written and exercised, never inspected, renamed or copied.
Now a standing rule in CLAUDE.md.

**Open:** two stray secrets (`App ID`, `Cert ID`) nothing reads; eBay pulls in
parts/accessories (two CDJ-3000 replacement screens scored 65) that may want
exclude tokens; "Blackview wave8" (a phone) scores 75 against AlphaTheta Wave 8;
and two targets still have no serial.

---

## 2026-08-27 — Radio episodes and artist profiles, linked both ways

**Done.** "Mixed by \<name\>" on `radio.html` — the episode page and every hub
card — links to that artist's public profile. **6 of 7 published episodes**
resolve: Berky (SHOW 1, 2, 3), KRNeY (4, 7), Henry (5), and 32LVS (6) once their
profile was published. A credit that resolves to nobody stays plain text, so a
link always goes somewhere real.

**Done.** The reverse: a **Radio** section on `artist.html`, which **leads** the
page when the artist has episodes. Served by a new `?artist=<id>` mode on
`get-station` rather than a new anon view — `sc_playlists` was anon-revoked in
103 precisely so public station reads go through the function. Published
episodes only; a non-public actor gets the same empty answer as an unknown id.

**Matching rule (§55).** On `sc_playlists.mix_by`, the name PRINTED, never
`assigned_actor_id` — the FK is only who was given access to build the episode
and would point "Mixed by \<guest\>" at somebody else's page. Ambiguous names
link nowhere. One helper serves both directions, so they cannot disagree.

**Fixed — a public leak on artist profiles.** `v_artist_gigs` (065) listed the
participants of every **completed** event by name, announced or not: private
bookings and unpublished work went public the moment somebody marked them done.
**204** closed it.

**Corrected — and this was the real find (§54).** 204 gated on `is_public`
alone, which read correctly and dry-ran clean and would have taken gigs from
**60 to 24**, removing **Dance Infusion #1 and #2** from every DI artist's page.
`is_public` is the *upcoming-events* flag (both consumers filter
`event_date >= current_date`); the past-facing flag is `is_featured`, which
drives Recent Rooms. **205** gates on `is_public OR is_featured` — Keith's rule:
*"everything that is showing in recent rooms."* Now **46 gigs across 9 public
artists**, 0 listed that carry neither flag. Only a pre-apply row count caught it.

**Side effect worth keeping.** The four **Growth & Networking** events (Elements,
We Belong Here, Hulaween, JunXion) are festivals the team *attended* to network,
and had been listed as **gigs** on artist profiles all along. They carry neither
flag and no longer appear.

**Also.** The per-station track aggregate in `get-station` is now paged by
primary key — it was a bare select against PostgREST's silent 1000-row cap, which
a weekly show crosses around its fiftieth episode (§18).

**Open:** 32LVS is published with an **empty** profile (no bio, photo or socials)
and renders as a placeholder on the homepage collective until they use their
self-edit link — item 1 in CARRYOVER. Per-track artist links on an episode were
considered and not built: radio tracklists are external NYC acts with no `actors`
row.

---

## 2026-08-27 — Pricing models: a line is quantity × rate, and you can add one

**The ask.** Keith opened the Planning board and could see *"$2,500 of ticket sales"*
but not *"100 tickets at $25"*. He wanted quantity → amount → total on every line,
revenue and cost alike, including where the quantity is 1 ("1 production fee at $500 =
$500"). And he could find no way to add or remove a line at all, so the model was
whatever the seed had guessed.

**Done.** Migration **203** adds `quantity` (default 1) and `unit_label` to
`plan_offering_lines` and recomputes `v_plan_offering_unit` / `v_plan_monthly` through
it. The composition with `basis` is the design: `per_unit` is qty × rate; `per_scale`
is qty × rate × scale, so quantity is a multiplier **on top of** the scale driver ("2
drinks a head") while the ordinary qty-1 case still reads as "$25 a head" and stays live
to the attendance lever; `pct_revenue` pins quantity to 1 **by constraint**, because a
percentage has no count and a field the maths silently drops is worse than one you
cannot fill in wrong.

The tab now reads as a unit-economics statement — revenue lines, revenue per unit, cost
lines, cost per unit, contribution — with qty × rate = total on every row and totals
that repaint **as you type** rather than on blur. Add and remove are per offering;
removal is a soft delete.

**Decision — a new line is created empty and flagged, never pre-filled.** A guessed
category is invisible once saved and joins to the wrong actuals forever; an empty one is
visibly unfinished and holds the offering at `provisional`. The category box is a
**controlled list** built from `v_pl_monthly` + `revenue_streams` — the set a plan line
can actually join to — because `category` is the key `v_plan_vs_actual` matches on and
free text there is precisely how the legacy `budget_lines` rows reported 100% variance
in silence (§47).

**Decision — the UI does not offer what the schema refuses.** "% of revenue" no longer
appears on income lines (expense-only by constraint), and switching a line onto a
percentage sends `quantity: 1` in the same write instead of surfacing a raw check
violation at the user.

**Method note (LEARNINGS §57).** The migration is meant to be inert, and a
before/after fingerprint over every number the planning views produce confirmed it —
but that same evidence is what a column nobody reads looks like. It took a deliberate
perturbation (double one quantity, cost must rise by exactly that line's amount) and a
deliberate violation (a `pct_revenue` line with quantity 2 must be refused) before the
fingerprint meant anything. The dry run separately caught that 199 had replaced
`v_plan_offering_unit` with two extra columns that 198 never defined, which would have
failed the apply.

**Parked — a published round is only HALF frozen.** `plan_publish_round()` snapshots
volumes, overrides and overhead but **not `plan_offering_lines`**, and both views join
lines live with no version filter. Editing a price therefore changes what a *published*
round says it forecast — exactly what the freeze exists to prevent. Found here, not
introduced here; harmless only while nothing is published, and this session's work makes
it far likelier to bite. Fixing it means versioning the lines, which changes the shape
of the planner's core table, so it is scoped and waiting on Keith.

**Parked.** Offerings themselves still cannot be created or retired from the UI — this
session did lines only, which is what was asked for.

**Still parked from 2026-08-21.** Nobody has opened the Planning tab in a browser; six
offerings remain provisional; parties have no per-head ticket price (no paid `ticketing`
row exists against any `party` event, and none was invented); Equipment Rental books no
event.

---

## 2026-08-31 — Link-in-bio pages: a linktree we own, editable without Claude

**Migration 207.** `link_pages` + `link_items`, addressed by slug: `/links`,
`/links/di`, `/links/keith`. A page carries its own title, tagline, avatar, footer
and theme; a link carries a label, URL, optional subtitle, icon and thumbnail, one
of four styles (button / feature card / section heading / social icon), an on-off
switch and an optional `starts_at` / `ends_at` window. The public reads two views
— `v_public_link_pages`, `v_public_link_items` — which filter to published pages
and active, in-window links; both tables are anon-revoked and admin-RLS-d, the 030
pattern. An admin-only `v_link_click_stats` reports 30-day and all-time clicks per
link.

**Multiple pages was the deliberate choice** over a single page. Come With, Dance
Infusion and Keith-as-a-DJ point different audiences at different links, and a
fourth page is now a row Keith adds himself rather than a migration.

**The dashboard preview IS `links.html`** — the same file, in an iframe, in preview
mode, fed unsaved form state over `postMessage`. No second renderer exists, so the
preview cannot drift from the page. It also filters exactly as the public view does,
so it never shows more than a visitor will see. LEARNINGS §59.

**Theming is full-custom with presets on top**, as asked: eight colours, four button
treatments, corner roundness, five typefaces, alignment, avatar shape, optional
background photo with a dimmer. A preset fills the boxes and nothing more.

**Clicks were free.** The existing beacon already counts every link click; each
rendered link is stamped `data-track="link:<uuid>"` so a click is attributed to the
link's identity rather than its URL, and survives the URL being edited.

**`_redirects` is new to the repo** — `/links` and `/links/*` rewrite (200) to
`links.html`, so the bio link is the pretty one.

**Found along the way: `scripts/check_anon_exposure.py` discovers nothing.** Its
comment claimed the schema was swept; it walks two hand-written lists. A full run
came back "Nothing is exposed that should not be" without ever requesting the five
new objects. Comment corrected, objects named, and CLAUDE.md now requires every new
table or view to join one of those lists in the same commit. LEARNINGS §58.

**Parked — social link previews are generic.** The page renders client-side and
crawlers do not run JS, so a pasted `/links/di` shows the site-wide og:image and
title rather than that page's own. `og_image_url` and `seo_description` exist on the
row with nowhere to go until an edge function server-renders the `<head>`. That is
roughly an hour of work and worth doing before the pages are used in anger, since
being pasted into a bio is the entire job — scoped, waiting on Keith.

**Parked — `sw.js` serves `/dashboard.html` for any navigation when offline.** Not
new and not introduced here (it applies to `index.html` and `radio.html` equally),
but a links page is opened from Instagram on a weak connection, so it is likelier to
bite here. Left alone because the service worker is what makes the PWA installable.

**Nothing has been clicked.** No dashboard login exists on this laptop and the
Browser pane cannot open `file://`, so verification was: dry run against prod, all
post-apply checks PASS, anon REST sweep end-to-end (tables 401, public views 200,
zero pages visible while `main` is unpublished), and esprima on the extracted
dashboard block with a control run against `HEAD`. The `main` page is seeded and
deliberately **unpublished**.

---

## 2026-09-01 → 09-02 — Buzz, venue identity, and the capture model (migrations 208–210)

Four days of work off one links-page request, in which most of the value came from
things nobody set out to build. Closed 2026-09-05.

**Done — radio DJ auto-assign.** The week generator pre-ticks the four steps that
are the DJ's own work and assigns them. Resolution is `assigned_actor_id` first,
then `mix_by` by name — necessary because the FK is set on **one** of ten stations
while the name is set on nine. Zero or two name matches assign nobody and say why:
`tasks` carries an "Actors can read assigned tasks" policy, so a bad match is a
disclosure, not a mislabel. Deliberately the **opposite precedence** from the
public episode credit (§55), which must link on the printed name and never the FK.
LEARNINGS §60.

**Done — buzz rebuilt.** Top-track play counts added (already on all 57,291 cached
songs; the score simply ignored them). Three larger faults found while there:
`attending` is published by RA on all 941 future events and by DICE and
Ticketmaster on **none** of their 311, and the null was scored as zero on the
heaviest input — Galantis scored 47; every input was scaled against the **pool
maximum**, so a score moved when somebody else was scanned and nobody could exceed
81; and 191 cache rows are failed scans whose `ok` flag was not even selected. All
three now shrink the denominator instead of entering the numerator as a zero, with
coverage shown. Plays on an **empty catalogue are undefined, not zero** — gating
that wrong scored Ben UFO 56 instead of 76. LEARNINGS §61.

**Done — venue filter.** Canonical keys (three "Refuge" strings, two rendering
identically, held 23/1/1 artists) and matching on **every** room an artist plays in
the window rather than their soonest. 1,228 → 1,499 artist-venue pairs reachable.
`Producers only`, on by default, now reports the third of each room it hides.
LEARNINGS §62.

**Done — venue normalization (208).** Identity moved into the database as **two
mechanisms with different authority**: deterministic folds (accents, case,
punctuation, whitespace) apply automatically and merged 5 duplicate `venues` rows
plus 2,745 historical events onto canonical rooms; trigram similarity **only ever
suggests**, because no threshold separates `randall s island`/`randalls island`
(0.97, same) from `green room`/`green room 42` (0.87, different). `venue_name`
keeps what the feed sent; `venue_id` is the room. LEARNINGS §63.

**Done — links page socials (209, 210).** `link_items.emphasis` renders YouTube,
SoundCloud and Instagram as branded tiles under the bio with their action verb;
contact links drop to the footer. Per link, not hardcoded by platform. 210 exists
because 209 set the column without adding it to the view the page reads.
LEARNINGS §64.

**Done — the capture model.** RA, DICE and Ticketmaster are three of **one kind**:
ticketing marketplaces. Of 23 watchlisted artists only 9 had any upcoming NYC
record and **all 9 came from RA**. Shipped: manual show entry (`source='manual'`),
a watchlist coverage strip that names who is missing, a way to watch an artist who
is not in the pool, and **`pull-bandsintown`** — the first artist-first source,
whose electronic-only guarantee is *who we ask about* rather than a genre filter,
because Bandsintown reports no genre. LEARNINGS §65.

**Parked — `BANDSINTOWN_APP_ID`.** The function is deployed and admin-gated and is
a documented no-op until the secret is set. One step, Keith's.

**Parked — server-rendered `<head>` for link previews.** `/links/<slug>` pasted
into Instagram shows the site-wide card; the columns exist with nowhere to go
until an edge function renders the head. ~1h.

**Parked — lineup coverage in the pulls.** 35% of future RA events and 61% of DICE
ones carry no lineup at all. It is the ceiling on everything venue- and
artist-shaped, and no downstream filter can lift it.

**Still parked from 2026-08-21/27.** The Planning tab has never been opened in a
browser; a published planning round is only half frozen; six offerings remain
provisional; parties still have no per-head ticket price.

---

## 2026-09-12 — The DJ workspace, rebuilt for the first guest mix (no migrations)

SHOW 10 is the first episode mixed by a guest (Miss Vee, drops 8 Oct). Keith
opened the link he'd generated for her and said it didn't feel intuitive. The
session was that review, and the two questions that came out of it.

**Done — the crate cleared.** SHOW 10 was carrying 48 tracks, 46 of them
auto-carried from SHOW 2 back in July. Removed, backed up, and `sc_song_log`
deliberately left alone so they can't reappear in the next station.

**Done — `dj.html` rebuilt.** Measured before designing: the link was serving
**1,103 artists of which 415 had any music scanned**, sorted by date, no song
search across 14.5k songs, and the set being built sat in a collapsed `<details>`
you could not remove from. Now a persistent set panel with running time and
per-track remove, a sticky bar holding the set and the search, song-title search,
sort/genre/paging, and a music-only default that says what it hid. LEARNINGS §77.

**Done — a guest can add their own records.** Most of a guest mix is never in our
crate. `dj-station` takes a track with no `sc_track_id` and gives it the synthetic
`man_` id (102). The artist box is a picker over the crate, so a picked name
matches ↻ Show info first time. LEARNINGS §80.

**Done — the crate window starts at the DROP DATE.** Anchoring on "whenever the
DJ opened the link" filled the crate with bills that are over before the episode
airs. Overridable, with a live echo of the resulting window. LEARNINGS §78.

**Done — the link is now refreshable in place**, and the latent index-keyed
view-state bug that had to be fixed before that could exist. LEARNINGS §79.

**Done — `scripts/check_inline_js.py`.** The extract-and-control syntax check
CLAUDE.md has always mandated, as a command, using esprima because the laptop has
no JS runtime.

**BLOCKED ON A SCAN, not on code — SHOW 10's crate.** Moving the window to the
drop date exposed that scanning runs off a *different* window: 327 artists on
those bills, **57 with any music read**. 🎯 Point the artist window here →
↻ Refresh music & data. Ten minutes, and it is the whole difference for the guest
DJ. Top of CARRYOVER.

**Open question, deliberately not decided.** Should a DJ's typed show info publish
straight to the episode page instead of waiting in `comment` for Keith? One line
either way; the cautious default shipped.

**Still parked from before.** Ep 4 go-live is entirely unset and the drop date has
passed. 183 artists carry a rotten `next_event_date` and the artist pool, Best
Nights, the watchlist strip and now ↻ Show info all still read it. The Planning
tab has never been opened in a browser; a published planning round is only half
frozen.

### 2026-10-12 (laptop)

**Done — a full 90-day pool.** RA, DICE and Ticketmaster pulled 90 days out (RA 956
to Jan 10, DICE 770 to Jan 8, TM 42), and every linked upcoming artist scanned:
939 producers with music to audition, up from 534. The SHOW 10 "blocked on a scan"
note above is superseded for any window inside the next 90 days.

**Done — `pull-dice` v30 saves before it deletes.** LEARNINGS §90.

**Done — social editor Owner box + Mark as posted.** No stage permissions, by
Keith's call. LEARNINGS §91.

**Done — `pull-ra-market` v35 / `pull-ticketmaster` v27 save before they prune**, same
pattern as `pull-dice` v30.

### 2026-10-19 (desktop)

**Done — Radio Ep 7 / SHOW 11 scheduled** for Thu 10/22 3 PM ET, spotlighting Emmy
Adelle ahead of Dance Infusion #3. Cards now name every upcoming show per track, and a
Dance Infusion show turns a card into an orange spotlight (LEARNINGS §96). The
pre-drop dry run is now a standing step (§97). The Âme/&ME key collision is fixed (§98).

**Done — `Radio/` renamed `COMEWITHRADIO/`** (Keith's call). The tools accept both names.

**Backlog.** Show multiple shows and the DI tag on the PUBLIC episode page (a `shows`
list per track through `get-station` → `radio.html`). Validate that the dashboard's
SoundCloud box holds a soundcloud.com URL. Rebuild `CWR_render_tool.zip` with the
multi-show cards.

### 2026-12-04 (desktop)

**Done - Block Planner (258, `block-planner` edge fn, `/planner`).** Keith drops Come With tasks
into his recurring Google Calendar time blocks from a pop-out; completion and edits go back to
`tasks`, the block's Google description becomes a checklist, and the dashboard calendar shows
blocks as a layer (LEARNINGS §131-132). Docs: `docs/planner/`.

**Done same day.** Roadmap seed (259, 22 tasks, Juice = Juicy). Google connected by Keith's sign-in
(260, Internal OAuth; service-account keys are blocked by the org policy). UI reworked after first use:
5-day List default, 50/50 split, edit/done from the task list and the block sub-bullets, owner multi-select.

**Backlog.** JSD Ops task adapter once JSD Ops has a task list; FFBJ adapter when its tool
exists (no migration needed - `task_source` is free text); Juicy as a second planner owner
(`owner_user_id` is already on every row).

### 2026-12-07 (desktop)

**Done - finance import through 12/5 + fixes it exposed.** `ingest-finance` v22 (a re-push never
re-classifies curated rows), 261 (autolink knows Consulting), 262 (cash reserve ties to the bank).
Gear moved to the Consulting ledger (Keith owns it); stolen units retired. LEARNINGS §135-139.

**Backlog.** A `stolen` equipment status; an investment record for Consulting (JSD Drip) if Keith
wants it on the site; import Simplifi's Excluded rows as a standing step.

### 2026-12-07 (desktop, later)

**Done - Block Planner for the whole team (263, 264, `block-planner` v7, `block-planner-oauth` v3).**
Tasks board Planned column (who/when/slack, §140); every admin gets a pop-out with a setup walkthrough,
planner-only blocks, optional own-Google with "Add my blocks" (§141); ◐ worked-on history and
blocks-worked counts (§142); pop-out blocks filter + ☰ tasks per block.

**Next.** A teammate's first live run (walkthrough + Connect Google). **Backlog:** JSD Ops planner for
Keith + Juicy (no comewith.org email for Juicy; separate Supabase project).


### 2026-12-10 (desktop)

**Done - Radio Ep 10 / SHOW 14 (Berky)**, go-live Thu 12/10 3 PM ET. New blend card (two tracks side by side
with a ×; the video may open on one when two tracks start together); title-fill lineups no longer put a
tribute night on a card; SoundCloud now gets the mastered WAV. LEARNINGS §144: when the release is scheduled on
SoundCloud, `scheduled_go_live` must not precede it (the SQL backstop does not wait).

**Backlog.** Optionally have the pre-drop dry run read SoundCloud's scheduled release time and warn when it is
later than `scheduled_go_live`. SHOW 13 missing its YouTube link; SHOW 16/17 both named "Ep12".

### 2026-12-11 (keith-comewith machine)

**Done - CWR YouTube growth plan + the 4-task radio run** (265-267, data only). Ep11-16 carry four tasks each
(tracklist final, record + highlights/copy, render + schedule, post + Premiere) and their YouTube postings as Social
Calendar ideas; 14 one-time growth tasks dated through 3/6. The generator builds the same run for later episodes;
Control Center rows show weekday + assignees; the calendar's Social layer is on by default. LEARNINGS §145-146.

**Backlog.** Link Ep14-16's tasks/cards to their stations once those exist. SHOW 17 still named "Ep12".

### 2026-12-21 (desktop, DJ tool round 8)

**Done - user notes + response KPIs (295), import matching, public venue list (296).** LEARNINGS §163.
**Next.** Resend SMTP, Kristen's first use, radio search tool. **Backlog:** venues outside our list (other cities).

### 2026-12-23 (desktop, equipment + privacy)

**Done - 297-304.** Equipment after the theft, signed-in exposure closed, financial access per person, assign by kind of gear,
load out / load in, damage reports, mass update. LEARNINGS §164-167.
**Backlog.** Rent-to-own contracts (Keith -> Come With -> customer); photos on damage reports; gear serial numbers and prices;
drop the deprecated `equipment_usage.loaded_at` / `loaded_by`; rotate project keys if Henry's machine no longer needs them.

### 2026-12-25 (keith-comewith machine, radio)

**Done - 305 artwork gallery per episode; Ep11 Shorts + recap carousel, with reusable scripts.** LEARNINGS §169.
**Backlog.** The calendar's Asset link is a text box, not a clickable download; one post holds one file, so a carousel goes on as a zip.

### 2026-12-26 (keith-comewith, DJ tool round 9)
**Done - 306: people + stages under a contact, pay per hour, comp, radio, venue type, shows graph, To tidy, import fill-in.** LEARNINGS §170.
**Backlog:** a stage on `events`; a person at more than one venue in the DJ tool.
**Done - 307 (same day): contacts at several venues on both sides, merge, role boxes by kind.** LEARNINGS §171. **Backlog:** merge for back-end actors.
**Done - 308-309 (same day): stages added by artists save on our venues; public venue list in every venue box; Lost Lands is an Ohio festival.** LEARNINGS §172.
**Done - 310 (same day): stages added by artists wait for approval (Venues -> Stages to approve). Hand-typed venues stay with the artist.** LEARNINGS §173. **Backlog (in Notes, open):** stages on our own events; merge for back-end actors.
**Done - 311 (same day): stages on our own events, info icons and the "How it works" map in the DJ tool, notes with their results.** LEARNINGS §174. **Backlog:** merge for back-end actors (open in Notes).
**Done - 312 (same day): merge two actors in the dashboard, with a preview and likely duplicates.** LEARNINGS §175.

### 2026-12-28 (keith-comewith, equipment rentals)
**Done - 315: gear owner split (80/20), rental invoices with work lines, partial payments, refunds, work pay and pay out (2026-12-28).**

**Done - 313-314: one-visit rental form, private form, signed PDF, countersign, pickup / return, Mark paid + receipt, Rental settings, sales tax.** LEARNINGS §177-178.
**Backlog:** late fees and damage are not billed automatically; cancelling does not email the renter; tax held for the state is not shown beside the cash figure.

### 2026-12-30 (keith-comewith, DJ booking tool)
**Done - 319: export on every screen of the DJ tool (Excel, CSV, print / PDF, calendar file, contact cards, download everything); ✉ opens the artist's own email, filled in.** LEARNINGS §182.
**Backlog:** sending from a connected Gmail / Outlook (needs Google's review); a zip of uploaded receipts.

### 2026-12-30 (2) (keith-comewith, Dance Infusion page)
**Done - 320: comewith.org/dance-infusion, short report links, public report data narrowed to a whitelist, DI #3 report and email drafted (not published, not sent).** LEARNINGS §183.

**Done - 321: public site refresh - /danceinfusion (hyphen forwards), one shared menu, new logo, hero with photo, link previews, DI #1 date and gallery.** LEARNINGS §184.

**Done - 322: DI #1 sets repointed; follow links (IG, YouTube, SoundCloud) site-wide; Recent rooms and Watch list only nights with content.**
**Backlog:** send the DI #3 report (needs photos and Keith's ruling on the 50% section); robots.txt and a sitemap; a photo for 32LVS.

### 2026-12-30 (3) (desktop, radio search tool for DJs)
**Done - radio data audit: later shows, share links, silent scan failures, accent search.** LEARNINGS §185.

**Done - 323-324: nightly radio refresh with alerts; Music tab in the DJ tool (private sets, passes, follows), public-data notice, report missing, add a show or artist with approval.** LEARNINGS §186.
**Next (week of 2027-01-04):** finish the first draft for Kristen.
**Backlog:** read RA's and DICE's terms before charging or opening it wider; look for a new SoundCloud link when a saved one is dead; Resend SMTP before inviting more DJs; the flash drive / Rekordbox catalog tool.

### 2026-12-31 (desktop, Ep12 songs)
**Done - Beatport cart button in Where to buy, stricter song matching; Ep12 songs final, tagged and packed as a Rekordbox playlist.** LEARNINGS §187.
**Backlog:** the per-artist Beatport catalogue button (`artist_catalog`) is stopped by the playlist_id check; file tagging + Rekordbox playlist as a step in the flash drive / Rekordbox catalog tool.
