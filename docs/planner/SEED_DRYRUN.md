> **APPLIED 2026-12-04 as migration 259.** Keith: Juicy = actor "Juice"; month-end due dates OK;
> FFBJ corporate pipeline = existing "Frick Frack Pipeline" (skipped). 22 tasks inserted (8 assigned
> to Juice). "Dance Infusion sponsors" was NOT seeded: Keith ruled it a duplicate of DI #4's existing sponsor tasks.

# Block Planner: roadmap seed, dry run (2026-12-04), since applied - see the note above.

The sprint's optional seed: the Dec–Mar roadmap as rows in `public.tasks`, each with
a month target. Below is what a run **would** insert, checked against prod today.
**Not executed: needs Keith's yes on the four questions at the bottom.**

Proposed shape for every row:
- `source='manual'`, `status='todo'`
- `due_date` = the **last day of its month**, used as the month target. There is no
  month-target column, and `due_date` is what the board and the planner filter on.
- `priority` from the roadmap (P1 = high, P2 = medium, P3 = low). Unranked items
  get no priority rather than a guessed one.
- `pillar` = `jsd` for JSD items, `ffbj` for FFBJ items, otherwise as shown.
  (`jsd` and `ffbj` are **new pillar values**. `pillar` is free text with no
  constraint, so this is a data change, not a migration.)

## Would insert (22)

| Month | Task | Pri | Pillar / chip | Owner |
|---|---|---|---|---|
| Dec | JSD Amazon | high | jsd | Keith |
| Dec | JSD Ops dev | medium | jsd | Keith |
| Dec | JSD Festival Plan | – | jsd | Juicy? |
| Dec | Find part-time job | – | ops | Keith |
| Dec | JSD Pattern Dev (spring launch) | – | jsd | Juicy? |
| Dec | JSD Sew Fall Multiples | – | jsd | Juicy? |
| Dec | Refuge Residency | low | parties | Keith |
| Jan | FFBJ Tool dev | – | ffbj | Keith |
| Jan | Vet Aysha idea | – | ops | Keith |
| Jan | Come With website dev | – | site | Keith |
| Jan | JSD Spring Line dev complete (sample photo shoot) | – | jsd | Juicy? |
| Jan | Production Decision | – | ops | Keith |
| Jan | Refuge Residency | – | parties | Keith |
| Jan | JSD Amazon hypercare | – | jsd | Keith |
| Feb | FFBJ Tool launch + hypercare | – | ffbj | Keith |
| Feb | Dance Infusion prep | – | dance_infusion (on DI #4) | Keith |
| Feb | JSD Summer Line dev kickoff | – | jsd | Juicy? |
| Feb | JSD Spring Line production | – | jsd | Juicy? |
| Feb | Aysha idea kickoff | – | ops | Keith |
| Mar | JSD Summer Line dev (→ early May sample shoot) | – | jsd | Juicy? |
| Mar | JSD Spring Line production | – | jsd | Juicy? |
| Mar | Aysha idea | – | ops | Keith |

(27 roadmap items = 22 inserts + 3 skipped + 2 flagged, below. "Refuge Residency" and "JSD Spring Line production" recur
per month as separate rows, as written in the roadmap. Say if you'd rather have
one task each.)

## Would SKIP (already in prod, so they are not duplicated)

| Roadmap item | Already exists |
|---|---|
| Dec: Make a track | **"Ableton - Make a Track"** [todo] |
| Dec: Confirm Dance Infusion | **"Confirm DI #4 and #5 dates with Kim at Signal"** [todo, DI #4] |
| Mar: Dance Infusion (3/6) | the **Dance Infusion #4** event (2027-03-06), per the brief |

## FLAGGED: needs a ruling, not a guess

| Roadmap item | Why |
|---|---|
| Feb: FFBJ corporate pipeline | **"Frick Frack Pipeline"** [todo] exists. Is it the same thing? |
| Jan: Dance Infusion sponsors | DI #4 already holds sponsor tasks from the 11-20 meeting ("Email AOM about a $2,500 title sponsorship", "Ask Erica about the sponsorship coordinator role"). Add a roll-up task, or skip? |

## Questions for Keith

1. **Who is "Juicy"?** Tasks have no owner column. Ownership is a
   `task_assignments` row pointing at an **actor**. Prod has an actor **"Juice"**
   (roles: artist, performer, vendor, host, partner…) and one **"JSD Drip"**
   (the business). Neither is clearly Juicy, so the 8 "Juicy?" rows would go
   in **unassigned** until you say which (or that a new actor should be made).
2. Month target = **last day of the month** as `due_date`. OK?
3. New pillar values `jsd` / `ffbj`. OK? (The planner already labels FFBJ by
   title; `jsd` would give JSD rows their own chip.)
4. The two flagged rows: same as the existing tasks, or new?

On a yes, the run will (per the sprint guardrails): back up `tasks` +
`task_assignments` to `backups/`, dry-run the INSERT inside a rolled-back
transaction, then execute it as a numbered migration.
