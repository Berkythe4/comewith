-- 293_dj_no_fee.sql
-- MERGE NOTE (2026-12-21 close): applied to prod as 289, the same day another session applied
-- 289_social_*. db.py's record is keyed on the number, so this one overwrote the social row. Renumbered
-- to 293 (next free) and the record repaired: both are applied; the social file keeps 289. LEARNINGS §160.
-- Keith, 2026-12-21: "add a no fee option with reason codes". A booking can be marked NO FEE on purpose, which is a
-- different claim from a blank fee ("not agreed yet"): it stops the "record what you were paid" prompts and counts as
-- $0 earned. Ticking it requires a reason code (labels in REASONS.nofee in assets/dj-bookings.js - add a code in both).
-- The change is logged by the existing dj_activity trigger (field-level). Additive.
begin;
alter table public.dj_bookings
  add column if not exists no_fee boolean not null default false,
  add column if not exists no_fee_reason text,
  add column if not exists no_fee_note text;
alter table public.dj_bookings drop constraint if exists dj_bookings_no_fee_reason_check;
alter table public.dj_bookings add constraint dj_bookings_no_fee_reason_check check (
  no_fee_reason is null or no_fee_reason in ('favor', 'promo', 'own_event', 'benefit', 'showcase', 'practice', 'other'));
alter table public.dj_bookings drop constraint if exists dj_bookings_no_fee_needs_reason;
alter table public.dj_bookings add constraint dj_bookings_no_fee_needs_reason check (not no_fee or no_fee_reason is not null);
commit;
