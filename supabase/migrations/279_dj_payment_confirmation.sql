-- 279_dj_payment_confirmation.sql
--
-- A contractor CONFIRMS money arriving; Come With saying it paid is not the same as the artist having it
-- (Keith, 2026-12-21: "we need to treat contractors properly").
--
-- 1. dj_booking_payments gains confirmed_at (null = reported by Come With, awaiting the artist), disputed_at +
--    dispute_note, reference, invoice_id. Rows an artist types themselves are confirmed on entry (default now()).
--    Only CONFIRMED payments count as received anywhere in the tool.
-- 2. dj_sync_cw_payment() (277) now UPSERTS instead of delete-then-insert, so a confirmation survives an unrelated
--    edit to the expense. If Come With changes the amount or date of a payment, it goes back to unconfirmed -
--    the artist confirmed a different payment. Unpaid / removed on Come With's side -> the row goes.
--    It carries Come With's payment details: method (payment_method, else where the money came from), date,
--    and the expense's description as the reference.
-- 3. The 276 trigger that marked an invoice paid the moment Come With settled is DROPPED. An invoice is paid when
--    its CONFIRMED payments reach its total, and dj_confirm_payment() is what does that.
-- 4. A Come With payment row can only be confirmed / disputed by the artist (the guard freezes every other
--    field and refuses a delete), and only the sync creates one.
-- 5. dj_confirm_payment(payment, received, note): received -> confirmed (and the invoice paid if fully covered);
--    not received -> disputed, and the dispute is written onto Come With's expense (verified_at cleared, a dated
--    line in the description) so the team sees it where the money was recorded.
-- Backfill: the two existing Come With payments (Frick Frack $100, Lost Lands $900, settled in September) and
-- every artist-entered row are confirmed as of their creation.

begin;

alter table public.dj_booking_payments
  add column if not exists confirmed_at timestamptz default now(),
  add column if not exists disputed_at  timestamptz,
  add column if not exists dispute_note text,
  add column if not exists reference    text,
  add column if not exists invoice_id   uuid references public.dj_invoices(id) on delete set null;
update public.dj_booking_payments set confirmed_at = created_at where confirmed_at is null;

-- 4. guard ----------------------------------------------------------------------------------------------------
create or replace function public.dj_payments_guard()
returns trigger language plpgsql security definer set search_path = public as $$
declare sync boolean := coalesce(current_setting('dj.cw_sync', true), '') = 'on';
begin
  if tg_op = 'DELETE' then
    if old.cw_expense_id is not null and not sync and auth.uid() is not null then
      raise exception 'A payment from Come With can only be confirmed or disputed, not removed.';
    end if;
    return old;
  end if;
  if auth.uid() is not null and not sync then
    new.owner_user_id := case when tg_op = 'INSERT' then auth.uid() else old.owner_user_id end;
    if tg_op = 'INSERT' and new.cw_expense_id is not null then raise exception 'Only Come With records its own payments.'; end if;
    if tg_op = 'UPDATE' and old.cw_expense_id is not null then
      new.booking_id := old.booking_id; new.amount := old.amount; new.paid_on := old.paid_on; new.kind := old.kind;
      new.method := old.method; new.reference := old.reference; new.cw_expense_id := old.cw_expense_id;
    end if;
  end if;
  if not exists (select 1 from public.dj_bookings b where b.id = new.booking_id and b.owner_user_id = new.owner_user_id) then
    raise exception 'booking not found';
  end if;
  return new;
end $$;
drop trigger if exists dj_payments_guard on public.dj_booking_payments;
create trigger dj_payments_guard before insert or update or delete on public.dj_booking_payments
  for each row execute function public.dj_payments_guard();

-- 2. sync -----------------------------------------------------------------------------------------------------
create or replace function public.dj_sync_cw_payment()
returns trigger language plpgsql security definer set search_path = public as $$
declare e public.expenses%rowtype; v_booking uuid; v_owner uuid; v_inv uuid; v_on date; v_method text; cur record;
begin
  perform set_config('dj.cw_sync', 'on', true);
  if tg_op = 'DELETE' then
    delete from public.dj_booking_payments where cw_expense_id = old.id;
  else
    e := new;
    if e.status = 'paid' and e.deleted_at is null and e.vendor_actor_id is not null and e.event_id is not null and e.amount > 0 then
      select b.id, b.owner_user_id into v_booking, v_owner
        from public.dj_bookings b join public.actors a on a.id = e.vendor_actor_id and a.user_id = b.owner_user_id
       where b.come_with_event_id = e.event_id and b.deleted_at is null order by b.created_at limit 1;
    end if;
    if v_booking is null then
      delete from public.dj_booking_payments where cw_expense_id = e.id;
    else
      v_on := coalesce(e.settled_at::date, e.date);
      v_method := 'Come With · ' || coalesce(nullif(e.payment_method, ''),
                  case e.cash_source when 'bank' then 'bank transfer' when 'paypal' then 'PayPal' when 'personal' then 'paid personally' else 'payment' end);
      select i.id into v_inv from public.dj_invoices i where i.cw_expense_id = e.id and i.deleted_at is null limit 1;
      select * into cur from public.dj_booking_payments where cw_expense_id = e.id;
      if cur.id is null then
        insert into public.dj_booking_payments (booking_id, owner_user_id, amount, paid_on, kind, method, reference, invoice_id, cw_expense_id, confirmed_at)
        values (v_booking, v_owner, e.amount, v_on, 'balance', v_method, e.description, v_inv, e.id, null);
      else
        update public.dj_booking_payments
           set booking_id = v_booking, method = v_method, reference = e.description, invoice_id = coalesce(v_inv, invoice_id),
               amount = e.amount, paid_on = v_on,
               -- a different amount or date is a different payment: the artist confirms it again
               confirmed_at = case when cur.amount = e.amount and cur.paid_on = v_on then cur.confirmed_at else null end,
               disputed_at  = case when cur.amount = e.amount and cur.paid_on = v_on then cur.disputed_at else null end
         where id = cur.id;
      end if;
    end if;
  end if;
  perform set_config('dj.cw_sync', '', true);
  return null;
end $$;
revoke all on function public.dj_sync_cw_payment() from public, anon;
revoke all on function public.dj_payments_guard() from public, anon;

drop trigger if exists expenses_dj_cw_payment on public.expenses;
create trigger expenses_dj_cw_payment
  after insert or update of status, amount, settled_at, date, deleted_at, vendor_actor_id, event_id, payment_method, cash_source, description
  or delete on public.expenses
  for each row execute function public.dj_sync_cw_payment();

-- 3. no more auto-paid invoices ----------------------------------------------------------------------------------
drop trigger if exists expenses_dj_invoice_paid on public.expenses;
drop function if exists public.dj_invoice_cw_paid();

-- link the existing Come With payments to their invoices where one exists
update public.dj_booking_payments p set invoice_id = i.id
  from public.dj_invoices i where i.cw_expense_id = p.cw_expense_id and p.cw_expense_id is not null and p.invoice_id is null;

-- 5. confirm / dispute ------------------------------------------------------------------------------------------
create or replace function public.dj_confirm_payment(p_payment uuid, p_received boolean, p_note text default null)
returns text language plpgsql security definer set search_path = public as $$
declare p public.dj_booking_payments%rowtype; v_total numeric; v_conf numeric; v_name text;
begin
  select * into p from public.dj_booking_payments where id = p_payment and owner_user_id = auth.uid();
  if p.id is null then raise exception 'payment not found'; end if;
  perform set_config('dj.cw_sync', 'on', true);   -- the guard would otherwise freeze these columns too
  if p_received then
    update public.dj_booking_payments set confirmed_at = now(), disputed_at = null, dispute_note = null where id = p.id;
    if p.invoice_id is not null then
      select coalesce(sum(round(coalesce((l->>'qty')::numeric, 0) * coalesce((l->>'unit_price')::numeric, 0), 2)), 0) into v_total
        from public.dj_invoices i, jsonb_array_elements(i.lines) l where i.id = p.invoice_id;
      select coalesce(sum(amount), 0) into v_conf from public.dj_booking_payments where invoice_id = p.invoice_id and confirmed_at is not null;
      if v_total > 0 and v_conf >= v_total then
        update public.dj_invoices set status = 'paid', paid_at = now() where id = p.invoice_id and status in ('draft', 'sent');
      end if;
    end if;
    perform set_config('dj.cw_sync', '', true);
    return 'confirmed';
  end if;
  update public.dj_booking_payments set confirmed_at = null, disputed_at = now(), dispute_note = nullif(btrim(p_note), '') where id = p.id;
  if p.cw_expense_id is not null then
    select a.display_name into v_name from public.actors a where a.user_id = auth.uid() and a.deleted_at is null order by a.created_at limit 1;
    update public.expenses
       set verified_at = null,
           description = concat_ws(E'\n', description, format('[%s] %s says this payment was NOT received%s', to_char(now(), 'YYYY-MM-DD'),
                                   coalesce(v_name, 'The artist'), coalesce(': ' || nullif(btrim(p_note), ''), '.')))
     where id = p.cw_expense_id;
  end if;
  perform set_config('dj.cw_sync', '', true);
  return 'disputed';
end $$;
revoke all on function public.dj_confirm_payment(uuid, boolean, text) from public, anon;
grant execute on function public.dj_confirm_payment(uuid, boolean, text) to authenticated;

notify pgrst, 'reload schema';

commit;
