---
name: project-dj-mvp
description: DJ MVP is the focus (2026-12-20) — tool order bookings → radio search → Rekordbox/flash-drive catalog; booking tool v1 live (269); beta Kristen London
metadata:
  node_type: memory
  type: project
  originSessionId: 0c3b3d49-e41c-4816-93d0-9df7312c62c5
  modified: 2026-12-20T22:03:55.602Z
---

Keith's focus as of 2026-12-20: the minimum viable product for DJs (first target market). Portfolio (artist.html) exists. Tools in priority order: 1) manage bookings, 2) user-ready version of the radio search tool, 3) user-ready flash drive / Rekordbox catalog tool. Beta user: Kristen London.

Booking tool v1 shipped 2026-12-20: bookings.html, migration 269 (owner-only dj_bookings/payments), dj-booking-request + dj-account edge fns, dashboard Artists "Give booking login". Keith uses it himself via his linked actor Berky. Import was required from day one. Round 4 (same day, 272-273): own contact list (pick-or-add everywhere), invoices emailed via dj-invoice (invoice-doc template shared), attach own invoice on a payment, one-way ICS calendar feed for Google (two-way OAuth parked), grouped Bookings list, editable What fans see, Coming in card.

Kristen invited 2026-12-20 at the close (login linked, customer). Round 5 (274): gig cards link to event pages; admin-artists can copy Come With actors/customers into their own contacts. Open tasks: 76f2acfa (booking tool pick-up checklist), f6b68dfb (crate catalog, resume at step 3).

**Why:** stay focused; don't drift back to Come With internal tooling unprompted.
**How to apply:** prioritise in that order; build for an outside DJ (owner-only data, no admin assumptions). Auth email cap (2/hr) blocks scaling until Resend SMTP is set — see [[project-supabase-auth-email-cap]].
