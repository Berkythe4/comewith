---
name: project-dj-mvp
description: DJ MVP is the focus — bookings → radio search → Rekordbox catalog; DJ TOOL 'basically ready' per Keith 2026-12-21 (275-293); next Resend SMTP → Kristen → radio search; beta Kristen London
metadata:
  node_type: memory
  type: project
  originSessionId: 0c3b3d49-e41c-4816-93d0-9df7312c62c5
  modified: 2026-12-20T22:03:55.602Z
---

Keith's focus as of 2026-12-20: the minimum viable product for DJs (first target market). Portfolio (artist.html) exists. Tools in priority order: 1) manage bookings, 2) user-ready version of the radio search tool, 3) user-ready flash drive / Rekordbox catalog tool. Beta user: Kristen London.

Booking tool v1 shipped 2026-12-20: bookings.html, migration 269 (owner-only dj_bookings/payments), dj-booking-request + dj-account edge fns, dashboard Artists "Give booking login". Keith uses it himself via his linked actor Berky. Import was required from day one. Round 4 (same day, 272-273): own contact list (pick-or-add everywhere), invoices emailed via dj-invoice (invoice-doc template shared), attach own invoice on a payment, one-way ICS calendar feed for Google (two-way OAuth parked), grouped Bookings list, editable What fans see, Coming in card.

Kristen invited 2026-12-20 at the close (login linked, customer). Round 5 (274): gig cards link to event pages; admin-artists can copy Come With actors/customers into their own contacts. Open tasks: 76f2acfa (booking tool pick-up checklist), f6b68dfb (crate catalog, resume at step 3).

2026-12-21 ("DJ TOOL" parity pass, 275-283, all live): paid = paid TO the artist and only once they press "I received it" (Keith: treat contractors properly); founders bill Come With per event as contractors via "bill to Come With" (see [[project-founder-contractor-pay]]); costs + P&L; invoices with partial payments, CC/subject/defaults, reminders, attachments, CSV; Come With lineups auto-create the artist's booking (artist edits win). Keith's signed-in checklist is in CARRYOVER (first confirm of KB-0001/0002 once Come With pays them). Keith wants backend parity "wherever possible" but no over-complication (skip discounts/tax/tasks for DJs).

Round 2 same day (284-285): every change logged in dj_activity with required reason codes (declined/cancelled/void/not received); customer on a booking; Money screen = 4 tiles + monthly chart + tabbed lists; Settings in tabs incl. full public profile/socials. Keith's taste: back-end look and function, but simpler.

Rounds 3-7 same day (286-293, all live): money filters + export picker, own iCal overlay, gig-date rule (all a gig's money on its date), live updates, no fee + reason, social links + people tagged (290), editor order People/Social/Costs/Invoices/Payments/Files/History. First Come With → artist payment confirmed live (KB-0001/0002). Keith: "this version is basically ready". Next: Resend SMTP, Kristen's first use, then radio search tool. DJ migrations 288/289 were renumbered 292/293 at the close (another session on the same desktop took those numbers); db.py now refuses reused numbers.

Round 8 same day (295-296): Keith wants USER NOTES treated as priority entries with response-time KPIs (24 h starting goal was Claude's pick); import auto/manual matches contacts; public venue list autofills contacts for every artist. Open: is it OK to show 1163 Putnam, ONE 77 and Green Room (195 Morgan) to artists?

Round 9, 2026-12-26 (306, live): Kristen's first feedback, all built. People + stages under a company/venue, "To tidy" in Contacts, import fill-in, pay per hour, comp, radio, venue type, shows graph; `scripts/e2e_dj_bookings.mjs`. Keith: don't say "actor" in the DJ tool, but keep it functionally the same as the back end. "Dancing in Socks" is (he believes) Kristen's own collective. Waiting on Kristen to run To tidy and answer: 26 $0 gigs, a 12 PM set, 16 venue = event names.

Round 10, same day (307, live): contacts at several venues on both sides, merge, role boxes by kind, "Free gig" instead of comp (Keith's wording), Berky's 35 contacts seeded for Keith's testing. Then 308-310: stages artists add wait for approval in dashboard Venues before reaching our venue; hand-typed venues never come over (both Keith's calls: venue facts are shared, contacts are each DJ's own). Lost Lands fixed as an Ohio festival. 311: stages on our own events too, info icons + "How it works" map (assets/dj-help.js). Keith: a person must see the notes they raised AND the result, so feedback is logged under the raiser's own login with the result as a reply (pages "DJ tool: ..."). 312: actors merge in the dashboard (merge_actors, preview, master only); all 25 DJ tool notes done.

2026-12-30 (323-324, live): the radio search tool reached DJs as the Music tab in bookings.html: search, songs, private sets/passes/follows, public-data notice, report missing, add a show or artist (Keith approves). Nightly refresh 5-7 AM NY with a bell on failure. Keith: free to DJs in the collective; "We should not be able to see anything from anyone's accounts", access only when there is no other way to solve a problem. Next: finish the first draft for Kristen the week of 2027-01-04 (Keith's target, set 2026-12-30; the tab is already visible in Kristen's login, Kristen has not been told), then Resend SMTP, then the flash drive / Rekordbox catalog tool.

**Why:** stay focused; don't drift back to Come With internal tooling unprompted.
**How to apply:** prioritise in that order; build for an outside DJ (owner-only data, no admin assumptions). Auth email cap (2/hr) blocks scaling until Resend SMTP is set — see [[project-supabase-auth-email-cap]].

Round 11, 2026-12-30 (319, live): export on every screen (one box, X_SRC/XCOLS), ✉ opens the artist's own mail (assets/dj-share.js, dj_settings.email_app). Kristen liked the earlier rounds. Open: someone must try ✉ signed in to real Gmail/Outlook/Yahoo and on a phone (Settings -> Email -> Try it). Connected-mailbox sending parked (Google review).
