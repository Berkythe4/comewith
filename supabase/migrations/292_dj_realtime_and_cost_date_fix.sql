-- 292_dj_realtime_and_cost_date_fix.sql
-- MERGE NOTE (2026-12-21 close): applied to prod as 288, the same day another session applied
-- 288_social_*. db.py's record is keyed on the number, so this one overwrote the social row. Renumbered
-- to 292 (next free) and the record repaired: both are applied; the social file keeps 288. LEARNINGS §160.
-- Keith, 2026-12-21: "another pass on the connectivity of data with dynamic updates".
-- 1. The artist tool listens for changes to the artist's own rows (Supabase Realtime), so a payment Come With records,
--    a lineup edit on the dashboard or an edit from another device shows up without a reload. Realtime applies the
--    tables' RLS (owner-only), so each artist hears only their own rows; anon has no grant on any of these tables.
-- 2. Vampire Ball's per-diem was entered with the day it was typed (Dec 21). Keith: it belongs to the gig (Oct 30).
--    The screens now place gig money on the gig's date anyway; this makes the stored date true as well.
begin;
do $$ declare t text; begin
  foreach t in array array['dj_bookings','dj_booking_payments','dj_invoices','dj_costs','dj_contacts'] loop
    if not exists (select 1 from pg_publication_tables where pubname = 'supabase_realtime' and schemaname = 'public' and tablename = t) then
      execute format('alter publication supabase_realtime add table public.%I', t);
    end if;
  end loop;
end $$;
update public.dj_costs c set cost_date = b.event_date
  from public.dj_bookings b
 where b.id = c.booking_id and b.event_name = 'Vampire Ball' and c.cost_date = date '2026-12-21'
   and c.amount = 50 and c.deleted_at is null and b.event_date = date '2026-10-30';
commit;
