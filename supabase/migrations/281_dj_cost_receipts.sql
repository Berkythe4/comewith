-- 281_dj_cost_receipts.sql
-- A receipt for a business cost (a controller, a Rekordbox subscription) belongs to no gig, so a dj_booking_files row
-- may hang off a cost instead of a booking - but always off one of the two.
begin;
alter table public.dj_booking_files alter column booking_id drop not null;
alter table public.dj_booking_files add constraint dj_booking_files_has_parent check (booking_id is not null or cost_id is not null);
commit;
