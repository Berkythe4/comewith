-- 277_dj_paid_means_paid_to_artist.sql
--
-- "Paid" in the booking tool means money paid TO THE ARTIST. Never Come With's revenue (Keith, 2026-12-21).
--
-- 271 loaded Berky's history with Come With's INCOME as his payments: what Frick Frack / JSD Drip paid Come With
-- against invoices CW-2026-0001..0004 ($361, $1,200, $125, $225), and those client prices as his fees. What Come
-- With actually paid Berky is in expenses: $100 (Frick Frack, 2026-09-08) and $900 (Lost Lands, 2026-09-30).
-- An artist must never see what a client paid Come With.
--
-- 1. dj_booking_payments.cw_expense_id: a payment that IS a Come With expense paid to the artist.
-- 2. dj_sync_cw_payment() on expenses: whenever an expense to an actor with a login is paid / changed / removed on
--    a Come With event, the artist's booking for that event gets exactly that payment (or loses it). Delete-then-
--    insert, keyed by cw_expense_id, so it is idempotent. Covers bills filed from the tool (276) AND anything
--    Come With pays the artist directly from the dashboard.
-- 3. dj_payments_guard re-stamped owner := auth.uid(); the sync runs in an ADMIN's session, so it sets
--    dj.cw_sync for the transaction and the guard keeps the booking owner's id. RLS still binds every client write.
-- 4. Backfill: drop the four income rows (listed below for the record), add the two real payments, set the fees to
--    what Come With pays (Frick Frack 100, Lost Lands 900; Refuge + Vampire Ball NOT SET until Berky bills them),
--    and strip the CW invoice numbers / client price from the notes.
--    Removed rows: Frick Frack 361.00 2026-09-28 "Invoice CW-2026-0001"; Lost Lands 1200.00 2026-11-09
--    "Invoice CW-2026-0002"; Vampire Ball 125.00 2026-12-17 "Invoice CW-2026-0003"; Refuge Halloween 225.00
--    2026-12-17 "Invoice CW-2026-0004". Hulaween's in-kind $1,350 is Consulting's (Keith's own) and stays.

begin;

alter table public.dj_booking_payments
  add column if not exists cw_expense_id uuid references public.expenses(id) on delete cascade;
create unique index if not exists dj_booking_payments_cw_expense on public.dj_booking_payments (cw_expense_id) where cw_expense_id is not null;

create or replace function public.dj_payments_guard()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  if auth.uid() is not null and coalesce(current_setting('dj.cw_sync', true), '') <> 'on' then
    new.owner_user_id := auth.uid();
  end if;
  if not exists (select 1 from public.dj_bookings b
                 where b.id = new.booking_id and b.owner_user_id = new.owner_user_id) then
    raise exception 'booking not found';
  end if;
  return new;
end $$;

create or replace function public.dj_sync_cw_payment()
returns trigger language plpgsql security definer set search_path = public as $$
declare e public.expenses%rowtype;
begin
  perform set_config('dj.cw_sync', 'on', true);
  delete from public.dj_booking_payments where cw_expense_id = coalesce(new.id, old.id);
  if tg_op <> 'DELETE' then
    e := new;
    if e.status = 'paid' and e.deleted_at is null and e.vendor_actor_id is not null and e.event_id is not null and e.amount > 0 then
      insert into public.dj_booking_payments (booking_id, owner_user_id, amount, paid_on, kind, method, cw_expense_id)
      select b.id, b.owner_user_id, e.amount, coalesce(e.settled_at::date, e.date), 'balance', 'Paid by Come With', e.id
        from public.dj_bookings b
        join public.actors a on a.id = e.vendor_actor_id and a.user_id = b.owner_user_id
       where b.come_with_event_id = e.event_id and b.deleted_at is null
       order by b.created_at
       limit 1;
    end if;
  end if;
  perform set_config('dj.cw_sync', '', true);
  return null;
end $$;
revoke all on function public.dj_sync_cw_payment() from public, anon;
revoke all on function public.dj_payments_guard() from public, anon;

drop trigger if exists expenses_dj_cw_payment on public.expenses;
create trigger expenses_dj_cw_payment
  after insert or update of status, amount, settled_at, date, deleted_at, vendor_actor_id, event_id or delete on public.expenses
  for each row execute function public.dj_sync_cw_payment();

-- 4. backfill ------------------------------------------------------------------------------------------
do $$
declare n int;
begin
  delete from public.dj_booking_payments p
   using public.dj_bookings b
   where b.id = p.booking_id and p.method ~ '^Invoice CW-2026-000[1-4]$' and p.cw_expense_id is null
     and b.event_name in ('Frick Frack', 'Lost Lands', 'Vampire Ball', 'Refuge Halloween');
  get diagnostics n = row_count;
  if n <> 4 then raise exception 'expected to remove 4 income rows, removed %', n; end if;

  perform set_config('dj.cw_sync', 'on', true);
  insert into public.dj_booking_payments (booking_id, owner_user_id, amount, paid_on, kind, method, cw_expense_id)
  select distinct on (x.id) b.id, b.owner_user_id, x.amount, coalesce(x.settled_at::date, x.date), 'balance', 'Paid by Come With', x.id
    from public.expenses x
    join public.actors a on a.id = x.vendor_actor_id and a.user_id is not null
    join public.dj_bookings b on b.come_with_event_id = x.event_id and b.owner_user_id = a.user_id and b.deleted_at is null
   where x.status = 'paid' and x.deleted_at is null and x.amount > 0
   order by x.id, b.created_at;
  perform set_config('dj.cw_sync', '', true);

  -- The $100 Frick Frack payment was entered by name only; link it to Berky so the sync above (and any later
  -- edit) sees it. Lost Lands already carries vendor_actor_id.
  update public.expenses x set vendor_actor_id = a.id
    from public.actors a join public.profiles p on p.id = a.user_id and p.is_owner
   where x.deleted_at is null and x.vendor = 'Berky' and x.vendor_actor_id is null and x.category = 'Contractors';

  update public.dj_bookings set fee = 100, notes = 'Come With Production: DJ set + production.' where event_name = 'Frick Frack' and come_with_event_id is not null;
  update public.dj_bookings set fee = 900, notes = 'Hosting with Juice / Frick Frack BlackJack / JSD Drip.' where event_name = 'Lost Lands' and come_with_event_id is not null;
  update public.dj_bookings set fee = null, notes = 'Blackjack dealer.' where event_name in ('Vampire Ball', 'Refuge Halloween') and come_with_event_id is not null;
end $$;

notify pgrst, 'reload schema';

commit;
