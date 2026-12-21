-- 276_dj_invoice_to_come_with.sql
--
-- An artist's invoice TO Come With becomes a bill in Come With's books.
--
-- The booking tool is walled off from Come With's books (269): an artist's gigs are their business. The one
-- exception is an invoice addressed to Come With itself - that IS Come With's business, exactly like a
-- vendor's PDF arriving by email. So:
--   * dj_invoices.to_come_with marks it. The dj-invoice function's `file_cw` action (service role) writes ONE
--     expenses row per invoice: status 'invoiced', category Contractors, vendor = the artist's actor, on the
--     Come With event the booking is linked to, ledger by the event's series (same rule as ledgerForSeries()),
--     external_ref 'dj_invoice:<id>' (unique, so re-filing updates instead of duplicating). The function
--     refuses unless the artist is on that event's lineup or is an admin, and never touches a paid bill.
--   * dj_invoices.cw_expense_id points at it, so the artist sees "filed with Come With" without reading
--     expenses (they cannot: expenses stay admin-only).
--   * When Come With settles the bill (expenses.status -> 'paid'), dj_invoice_cw_paid() marks the invoice paid
--     for the artist. Paid flows ONE way, Come With -> artist; nothing an artist does can mark a bill paid.

begin;

alter table public.dj_invoices
  add column if not exists to_come_with boolean not null default false,
  add column if not exists cw_expense_id uuid references public.expenses(id) on delete set null;

-- dj_child_guard (273) re-stamped owner_user_id := auth.uid() on UPDATE too. Harmless while only the owner
-- could update (RLS), but the paid-sync below updates an artist's invoice from an ADMIN's session (whoever
-- settles the bill in the dashboard), and that would hand the invoice to the admin. On UPDATE the owner is now
-- kept, the same rule dj_owner_stamp() already follows; RLS's with-check still stops a client changing it.
create or replace function public.dj_child_guard()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  if auth.uid() is not null then
    new.owner_user_id := case when tg_op = 'INSERT' then auth.uid() else old.owner_user_id end;
  end if;
  if new.booking_id is not null and not exists (select 1 from public.dj_bookings b where b.id = new.booking_id and b.owner_user_id = new.owner_user_id) then
    raise exception 'booking not found';
  end if;
  return new;
end $$;

create or replace function public.dj_invoice_cw_paid()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  if new.status = 'paid' and new.deleted_at is null and (old.status is distinct from 'paid') then
    update public.dj_invoices
       set status = 'paid', paid_at = coalesce(new.settled_at, now())
     where cw_expense_id = new.id and to_come_with and status in ('draft', 'sent');
  end if;
  return new;
end $$;
revoke all on function public.dj_invoice_cw_paid() from public, anon;

drop trigger if exists expenses_dj_invoice_paid on public.expenses;
create trigger expenses_dj_invoice_paid after update of status on public.expenses
  for each row when (new.external_ref like 'dj_invoice:%') execute function public.dj_invoice_cw_paid();

notify pgrst, 'reload schema';

commit;
