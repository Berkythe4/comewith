-- COME WITH - 315 who earns what on a rental: gear owner share, work, invoices, partial payments, refunds
--
-- Keith (Come With Consulting) owns most of the rental gear, and 313 booked every dollar to Come With. Now:
--   * INVOICE. Countersigning makes one invoice in the existing invoice tables. Its LINES are what the customer owes, so work or a
--     late fee added afterwards is a line there and the signed agreement never changes.
--   * PAYMENTS (rental_payments). Any amount up to the balance, spread over gear / delivery / work / tax in proportion to what is still unpaid.
--   * OWNER SHARE. The % and who owns what are saved at the countersignature (agreements.owner_share_pct, rental_split). Each payment books
--     that share of its GEAR part (late fees included; never tax, deposit, delivery or work).
--   * PAYABLES (rental_payables). One row per amount owed to a person, tied to its come_with expense. When the person is Keith it is also
--     tied to a consulting income row: the same money seen from the other set of books, so both carry internal = true and a combined
--     total leaves both out.
--   * Rental money is never filed on an event: an event cost paid to an artist's actor becomes a payment in their booking tool (271).
-- Additive for the live site: the functions 313 shipped keep their argument names.

begin;

-- ---------------------------------------------------------------- settings, owners
alter table public.rental_settings
  add column owner_share_pct numeric not null default 80 check (owner_share_pct between 0 and 100),
  add column company_name text not null default 'Come With LLC' check (length(trim(company_name)) > 0),
  add column signer_name  text not null default 'Keith Berkman' check (length(trim(signer_name)) > 0),
  add column signer_title text not null default 'Member';

-- Keith as a payee = the actor linked to the owner's login. Come With Consulting is their sole proprietorship, not an actor.
create function public.rental_me() returns uuid language sql stable security definer set search_path = public as $$
  select a.id from actors a join profiles p on p.id = a.user_id where p.is_owner and a.deleted_at is null order by a.created_at limit 1
$$;

-- Who owns each kind of gear. No rows for a kind = Come With Consulting owns all of it.
create table public.rental_owners (
  id         uuid primary key default gen_random_uuid(),
  pool       text not null,
  actor_id   uuid not null references public.actors(id),
  pct        numeric not null check (pct > 0 and pct <= 100),
  created_at timestamptz not null default now()
);
create index rental_owners_pool on public.rental_owners (pool);

insert into public.actors (kind, display_name)
select 'person', 'Kyle Taber' where not exists (select 1 from public.actors where lower(display_name) = 'kyle taber' and deleted_at is null);
do $$
declare v_kyle uuid; v_me uuid := public.rental_me();
begin
  select id into v_kyle from public.actors where lower(display_name) = 'kyle taber' and deleted_at is null order by created_at limit 1;
  if v_me is null then raise exception '315: no actor is linked to the owner''s login'; end if;
  insert into public.rental_owners (pool, actor_id, pct) values ('sub', v_me, 50), ('sub', v_kyle, 50);
end $$;

-- ---------------------------------------------------------------- the agreement, the invoice
alter table public.agreements
  add column owner_share_pct numeric check (owner_share_pct between 0 and 100),    -- saved at the countersignature
  add column balance_due     numeric;                                              -- null until there is an invoice

create table public.rental_split (                   -- each owner's fraction of the gear money, saved at the countersignature
  id           uuid primary key default gen_random_uuid(),
  agreement_id uuid not null references public.agreements(id) on delete cascade,
  actor_id     uuid not null references public.actors(id),
  fraction     numeric not null check (fraction >= 0 and fraction <= 1),
  created_at   timestamptz not null default now()
);
create index rental_split_agreement on public.rental_split (agreement_id);

alter table public.invoices
  add column agreement_id uuid references public.agreements(id),
  add column issuer_name  text;                      -- the company printed under FROM on a rental invoice, as it was when issued
create unique index invoices_one_per_rental on public.invoices (agreement_id) where agreement_id is not null and deleted_at is null;
alter table public.invoice_lines
  add column rental_kind  text check (rental_kind in ('gear', 'late_fee', 'delivery', 'work')),
  add column rental_ref   text,                      -- the catalog key, or the type of work
  add column rental_extra boolean not null default false;   -- added after the customer signed
alter table public.invoice_payments drop constraint invoice_payments_method_check;
alter table public.invoice_payments add constraint invoice_payments_method_check check (method in ('paypal', 'wire', 'cash', 'check', 'other', 'venmo', 'zelle'));

-- ---------------------------------------------------------------- payments and what is owed
create table public.rental_payments (                -- a refund is a negative row
  id           uuid primary key default gen_random_uuid(),
  agreement_id uuid not null references public.agreements(id),
  paid_on      date not null,
  method       text not null,
  cash_source  text not null,
  amount       numeric not null check (amount <> 0),
  gear         numeric not null,
  delivery     numeric not null,
  work         numeric not null,
  tax          numeric not null,
  taxable      numeric not null,
  created_at   timestamptz not null default clock_timestamp(),
  created_by   uuid,
  check (gear + delivery + work + tax = amount)
);
create index rental_payments_agreement on public.rental_payments (agreement_id);

alter table public.income   add column internal boolean not null default false;    -- Come With paying Keith: in both books, so in neither
alter table public.expenses add column internal boolean not null default false;    -- once the books are added together

create table public.rental_payables (
  id           uuid primary key default gen_random_uuid(),
  agreement_id uuid not null references public.agreements(id),
  payment_id   uuid references public.rental_payments(id),
  kind         text not null check (kind in ('gear', 'work')),
  actor_id     uuid not null references public.actors(id),
  amount       numeric not null check (amount > 0),
  work_type    text, description text, hours numeric, rate numeric,
  expense_id   uuid not null references public.expenses(id),
  income_id    uuid references public.income(id),    -- only when the person is Keith
  reversed_at  timestamptz,
  created_at   timestamptz not null default clock_timestamp(),
  created_by   uuid
);
create index rental_payables_agreement on public.rental_payables (agreement_id);
create unique index rental_payables_expense on public.rental_payables (expense_id);
create unique index rental_payables_income on public.rental_payables (income_id) where income_id is not null;

-- Several payments per rental means several tax rows. (The table is empty.)
alter table public.rental_tax_log drop constraint rental_tax_log_pkey;
alter table public.rental_tax_log add primary key (id);
alter table public.rental_tax_log add column payment_id uuid references public.rental_payments(id);
create index rental_tax_log_agreement on public.rental_tax_log (agreement_id);

do $$ declare t text; begin
  foreach t in array array['rental_owners', 'rental_split', 'rental_payments', 'rental_payables'] loop
    execute format('alter table public.%I enable row level security', t);
    execute format('create policy "Financial viewers read" on public.%I for select using (public.can_see_financials())', t);
    execute format('revoke all on public.%I from anon', t);
    execute format('revoke insert, update, delete, truncate on public.%I from authenticated', t);
    execute format('create trigger audit_%s after insert or update or delete on public.%I for each row execute function public.audit_trigger_function()', t, t);
  end loop;
end $$;

-- ---------------------------------------------------------------- guards: rental money is changed from the rental
-- A cost may still be SETTLED anywhere (Expenses screen, the card importer): its consulting side follows by itself.
create function public.rental_money_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare v_mine boolean; o jsonb := to_jsonb(old); n jsonb := case when tg_op = 'UPDATE' then to_jsonb(new) end; k text;
begin
  if auth.uid() is null then return coalesce(new, old); end if;
  if tg_table_name = 'expenses' then v_mine := exists (select 1 from rental_payables where expense_id = old.id);
  else v_mine := exists (select 1 from rental_payables where income_id = old.id) or exists (select 1 from rental_payments p where o->>'external_ref' like 'rental:' || p.id || ':%'); end if;
  if not v_mine then return coalesce(new, old); end if;
  if tg_op = 'DELETE' then raise exception 'This comes from a rental. Change it in Agreements, on the rental.'; end if;
  foreach k in array array['amount', 'ledger', 'deleted_at', 'internal', 'event_id', 'vendor_actor_id', 'actor_id', 'agreement_id', 'funded_by'] || case when tg_table_name = 'income' then array['status', 'date'] else '{}' end loop
    if o->k is distinct from n->k then raise exception 'This comes from a rental. Change it in Agreements, on the rental.'; end if;
  end loop;
  return new;
end $$;
create trigger rental_money_guard before update or delete on public.expenses for each row execute function public.rental_money_guard();
create trigger rental_money_guard before update or delete on public.income for each row execute function public.rental_money_guard();

create function public.rental_payout_sync() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  update income i set status = case when new.status = 'paid' then 'received' else 'accrued' end,
         settled_at = case when new.status = 'paid' then coalesce(new.settled_at, now()) end,
         payment_method = new.payment_method, cash_source = case when new.status = 'paid' then 'personal' end
    from rental_payables p where p.expense_id = new.id and i.id = p.income_id;
  return null;
end $$;
create trigger rental_payout_sync after update of status, settled_at, payment_method on public.expenses for each row
  when (new.internal) execute function public.rental_payout_sync();

create function public.rental_invoice_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare v_inv uuid; v_new jsonb := case when tg_op <> 'DELETE' then to_jsonb(new) end; v_old jsonb := case when tg_op <> 'INSERT' then to_jsonb(old) end;
begin
  if auth.uid() is not null then
    if tg_table_name = 'invoices' then
      if v_old->>'agreement_id' is not null or v_new->>'agreement_id' is not null then raise exception 'This invoice belongs to a rental. Change it in Agreements, on the rental.'; end if;
    elsif exists (select 1 from invoices where id in ((v_old->>'invoice_id')::uuid, (v_new->>'invoice_id')::uuid) and agreement_id is not null) then
      raise exception 'This invoice belongs to a rental. Change it in Agreements, on the rental.';
    end if;
  end if;
  return coalesce(new, old);
end $$;
create trigger rental_invoice_guard before insert or update or delete on public.invoices for each row execute function public.rental_invoice_guard();
create trigger rental_invoice_guard before insert or update or delete on public.invoice_lines for each row execute function public.rental_invoice_guard();
create trigger rental_invoice_guard before insert or update or delete on public.invoice_payments for each row execute function public.rental_invoice_guard();

-- A second guard beside 313's: the saved %, the balance, cancelling and deleting.
create function public.rental_guard_money() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if new.agreement_type <> 'rental' then return new; end if;
  if old.admin_signed_at is not null and new.owner_share_pct is distinct from old.owner_share_pct then
    raise exception 'The gear owner share was saved when this rental was countersigned.';
  end if;
  if auth.uid() is not null then
    if (new.owner_share_pct, new.balance_due) is distinct from (old.owner_share_pct, old.balance_due) then raise exception 'Change this from the rental screen.'; end if;
    if old.admin_signed_at is not null and new.status is distinct from old.status then raise exception 'Use "Cancel rental", so the money is put right too.'; end if;
    if new.deleted_at is not null and old.deleted_at is null and old.admin_signed_at is not null
       and (old.status <> 'cancelled' or exists (select 1 from rental_payments where agreement_id = old.id) or exists (select 1 from rental_payables where agreement_id = old.id and reversed_at is null)) then
      raise exception 'This rental is confirmed or has money on it, so it stays on file. Cancel it instead.';
    end if;
  end if;
  return new;
end $$;
create trigger rental_guard_money before update on public.agreements for each row execute function public.rental_guard_money();

-- ---------------------------------------------------------------- the money
-- What the customer owes, from the invoice lines. The same sums as v_invoice_totals (188) and computeTotals (invoice-doc).
create function public.rental_owes(p_id uuid, out invoice_id uuid, out gear numeric, out delivery numeric, out work numeric, out taxable numeric, out tax numeric, out total numeric, out paid numeric)
language sql stable security definer set search_path = public as $$
  with i as (select * from invoices where agreement_id = p_id and deleted_at is null),
       l as (select x.rental_kind k, x.taxable t, round(x.qty * x.unit_price, 2) - round(case when x.discount_kind = 'amount' then least(x.discount_value, x.qty * x.unit_price) else 0 end, 2) a
               from invoice_lines x join i on i.id = x.invoice_id),
       s as (select coalesce(sum(a) filter (where k in ('gear', 'late_fee')), 0) g, coalesce(sum(a) filter (where k = 'delivery'), 0) d, coalesce(sum(a) filter (where k = 'work'), 0) w,
                    coalesce(sum(a) filter (where t), 0) tb from l)
  select i.id, g, d, w, case when i.tax_enabled then tb else 0 end, x.tax, g + d + w + x.tax,
         (select coalesce(sum(amount), 0) from invoice_payments p where p.invoice_id = i.id)
    from i cross join s cross join lateral (select case when i.tax_enabled then round(tb * i.tax_rate / 100, 2) else 0 end tax) x
$$;

-- Splits an amount over parts in proportion, to the cent, adding up exactly and never giving a part more than it has.
create function public.rental_spread(p_amount numeric, p_parts numeric[]) returns numeric[]
language sql immutable set search_path = public as $$
  select array_agg(r - lag_r order by n) from (
    select n, r, coalesce(lag(r) over (order by n), 0) lag_r from (
      select n, case when tot = 0 then 0 else round(p_amount * run / tot, 2) end r
        from (select n, sum(greatest(v, 0)) over (order by n) run, sum(greatest(v, 0)) over () tot from unnest(p_parts) with ordinality u(v, n)) a) b) c
$$;

create function public.rental_payable_add(a public.agreements, p_kind text, p_actor uuid, p_amount numeric, p_date date, p_payment uuid, p_user uuid, p_work jsonb default '{}') returns uuid
language plpgsql security definer set search_path = public as $$
declare v_id uuid := gen_random_uuid(); v_exp uuid; v_inc uuid; v_me boolean := p_actor = rental_me(); v_name text; v_what text;
begin
  select display_name into v_name from actors where id = p_actor;
  v_what := case when p_kind = 'gear' then 'Gear owner share' else 'Rental work' || coalesce(' (' || nullif(p_work->>'description', '') || ')', '') end || ': ' || coalesce(a.customer_name, 'rental') || ', '
            || to_char(a.rental_start at time zone 'America/New_York', 'Mon FMDD, YYYY');
  insert into expenses (date, amount, category, vendor, vendor_actor_id, description, ledger, status, expected_amount, event_na, internal, external_ref, created_by, verified_at, verified_by)
  values (p_date, p_amount, case when p_kind = 'gear' then 'Gear owner share' else 'Contractors' end, case when v_me then 'Come With Consulting' else v_name end, p_actor, v_what,
          'come_with', 'accrued', p_amount, true, v_me, 'rental-owed:' || v_id, p_user, now(), p_user) returning id into v_exp;
  if v_me then
    insert into income (date, amount, category, description, ledger, status, expected_amount, event_na, internal, external_ref, created_by, verified_at, verified_by)
    values (p_date, p_amount, case when p_kind = 'gear' then 'Gear owner share' else 'Rental work' end, v_what || ' (from Come With)', 'consulting', 'accrued', p_amount, true, true,
            'rental-owed:' || v_id, p_user, now(), p_user) returning id into v_inc;
  end if;
  insert into rental_payables (id, agreement_id, payment_id, kind, actor_id, amount, work_type, description, hours, rate, expense_id, income_id, created_by)
  values (v_id, a.id, p_payment, p_kind, p_actor, p_amount, p_work->>'type', p_work->>'description', (p_work->>'hours')::numeric, (p_work->>'rate')::numeric, v_exp, v_inc, p_user);
  return v_id;
end $$;

-- Takes back up to p_amount of what is still UNPAID, newest first. What was already paid out is never touched: rental_money flags it.
create function public.rental_payable_cut(p_id uuid, p_kind text, p_actor uuid, p_amount numeric) returns void
language plpgsql security definer set search_path = public as $$
declare r record; v_left numeric := p_amount;
begin
  for r in select p.* from rental_payables p join expenses e on e.id = p.expense_id
            where p.agreement_id = p_id and p.kind = p_kind and (p_actor is null or p.actor_id = p_actor) and p.reversed_at is null and e.status <> 'paid' and e.deleted_at is null
            order by p.created_at desc for update of p, e loop
    exit when v_left <= 0;
    if r.amount <= v_left then
      update rental_payables set reversed_at = now() where id = r.id;
      update expenses set deleted_at = now() where id = r.expense_id;
      update income set deleted_at = now() where id = r.income_id;
      v_left := v_left - r.amount;
    else
      update rental_payables set amount = r.amount - v_left where id = r.id;
      update expenses set amount = r.amount - v_left, expected_amount = r.amount - v_left where id = r.expense_id;
      update income set amount = r.amount - v_left, expected_amount = r.amount - v_left where id = r.income_id;
      v_left := 0;
    end if;
  end loop;
end $$;

-- What each owner's part of that much gear money comes to. The owners' part is rounded once; Come With keeps the remainder.
create function public.rental_shares(p_id uuid, p_gear numeric) returns table (actor_id uuid, amount numeric)
language sql stable security definer set search_path = public as $$
  with o as (select r.actor_id, sum(r.fraction) f, row_number() over (order by r.actor_id)::integer n from rental_split r where r.agreement_id = p_id group by r.actor_id)
  select o.actor_id, coalesce(v[o.n], 0) from o cross join (select rental_spread(round(p_gear * a.owner_share_pct / 100, 2), (select array_agg(f order by n) from o)) v from agreements a where a.id = p_id) z
$$;

-- Brings what each owner is owed in line with the gear money kept so far.
create function public.rental_book_share(a public.agreements, p_payment uuid, p_date date, p_user uuid) returns void
language plpgsql security definer set search_path = public as $$
declare s record; v_gear numeric; v_diff numeric;
begin
  select coalesce(sum(gear), 0) into v_gear from rental_payments where agreement_id = a.id;
  for s in select * from rental_shares(a.id, v_gear) loop
    v_diff := s.amount - (select coalesce(sum(amount), 0) from rental_payables where agreement_id = a.id and kind = 'gear' and actor_id = s.actor_id and reversed_at is null);
    if v_diff > 0 then perform rental_payable_add(a, 'gear', s.actor_id, v_diff, p_date, p_payment, p_user);
    elsif v_diff < 0 then perform rental_payable_cut(a.id, 'gear', s.actor_id, -v_diff); end if;
  end loop;
end $$;

create function public.rental_balance(p_id uuid) returns numeric      -- recomputes and stamps the balance everywhere it is shown
language plpgsql security definer set search_path = public as $$
declare o record; v numeric;
begin
  select * into o from rental_owes(p_id); v := o.total - o.paid;
  update agreements set balance_due = v, paid_at = case when v <= 0 then coalesce(paid_at, now()) end where id = p_id;
  update invoices set status = case when v <= 0 then 'paid' else 'sent' end, paid_at = case when v <= 0 then coalesce(paid_at, now()) end where id = o.invoice_id and status <> 'void';
  return v;
end $$;

create function public.rental_invoice_make(a public.agreements, p_user uuid) returns void
language plpgsql security definer set search_path = public as $$
declare v_inv uuid; v_no integer; v_y integer := extract(year from now() at time zone 'America/New_York'); s jsonb := a.signed_snapshot; m jsonb := a.signed_snapshot->'money';
        v_disc numeric[]; l jsonb; n integer := 0; v_days numeric := (a.signed_snapshot->'money'->>'days')::numeric;
begin
  insert into invoice_counters (year, seq) values (v_y, 1) on conflict (year) do update set seq = invoice_counters.seq + 1 returning seq into v_no;
  insert into invoices (invoice_no, status, bill_to_actor_id, bill_to_name, bill_to_email, bill_to_address, issue_date, tax_enabled, tax_rate, tax_label, notes, pay_paypal, pay_wire, sent_at, ledger, created_by, agreement_id, issuer_name)
  values (coalesce((select nullif(trim(number_prefix), '') from invoice_settings limit 1), 'CW') || '-' || v_y || '-' || lpad(v_no::text, 4, '0'), 'sent', a.actor_id, a.customer_name, a.customer_email, a.delivery_address,
          (now() at time zone 'America/New_York')::date, a.tax_rate is not null, coalesce(a.tax_rate, 0), 'Sales tax',
          'Equipment rental, ' || to_char(a.rental_start at time zone 'America/New_York', 'FMMon FMDD, YYYY') || ' to ' || to_char(a.rental_return at time zone 'America/New_York', 'FMMon FMDD, YYYY')
            || '. The signed rental agreement applies.' || case when a.tax_exempt then ' Tax-exempt sale.' else '' end,
          false, false, now(), 'come_with', p_user, a.id, coalesce(s->>'company', 'Come With'))
  returning id into v_inv;
  -- the discount, spread over the gear by daily rate
  select rental_spread(a.discount, array_agg((x->>'rate')::numeric order by o)) into v_disc from jsonb_array_elements(s->'lines') with ordinality z(x, o);
  for l in select x from jsonb_array_elements(s->'lines') with ordinality z(x, o) order by o loop
    n := n + 1;
    insert into invoice_lines (invoice_id, position, description, detail, qty, unit_price, discount_kind, discount_value, taxable, rental_kind, rental_ref)
    values (v_inv, n, l->>'label', case when v_days = 1 then 'Per day, 1 day' else 'Per day, ' || v_days || ' days' end, v_days, (l->>'rate')::numeric, case when v_disc[n] > 0 then 'amount' end, v_disc[n], true, 'gear', l->>'key');
  end loop;
  if a.delivery_fee > 0 then
    n := n + 1;
    insert into invoice_lines (invoice_id, position, description, qty, unit_price, taxable, rental_kind) values (v_inv, n, 'Delivery', 1, a.delivery_fee, coalesce((m->>'tax_delivery')::boolean, true), 'delivery');
  end if;
  for l in select x from jsonb_array_elements(coalesce(s->'work', '[]')) x loop
    n := n + 1;
    insert into invoice_lines (invoice_id, position, description, detail, qty, unit_price, taxable, rental_kind, rental_ref)
    values (v_inv, n, l->>'description', case when (l->>'hourly')::boolean then 'Per hour' end, (l->>'qty')::numeric, (l->>'rate')::numeric, (l->>'taxable')::boolean, 'work', l->>'type');
  end loop;
  insert into invoice_events (invoice_id, kind, by_profile, detail) values (v_inv, 'created', p_user, jsonb_build_object('rental', a.id));
  if (select total from rental_owes(a.id)) <> a.total_amount then
    raise exception 'The invoice would not match the signed total. Nothing was changed; please report this.';
  end if;
  perform rental_balance(a.id);
end $$;

drop function public.rental_mark(uuid, text, text);
create function public.rental_mark(p_id uuid, p_what text, p_name text default null, p_pct numeric default null, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; v_did boolean := false; v_actor uuid; v_pct numeric;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null or (a.status = 'cancelled' and p_what <> 'deposit_returned') then raise exception 'RENTAL_GONE'; end if;
  if a.client_signed_at is null then raise exception 'The renter has not signed yet.'; end if;
  if p_what = 'countersign' then
    if a.source = 'public' and a.offer->>'delivery' is not null then
      raise exception 'This rental needs a delivery fee first: add it and send it for approval.';
    end if;
    if a.source = 'public' and a.tax_amount > 0 and rental_is_exempt(a.customer_email) then
      raise exception 'This rental charges sales tax, but the customer is tax-exempt. Send the form again and the tax comes off.';
    end if;
    if a.admin_signed_at is null then            -- 313's trigger checks the gear again here for a public signature
      if a.actor_id is null then
        select id into v_actor from actors where lower(email) = lower(a.customer_email) and deleted_at is null order by created_at limit 1;
        if v_actor is null then
          insert into actors (kind, display_name, email, phone) values ('person', a.customer_name, a.customer_email, a.customer_phone) returning id into v_actor;
        end if;
        insert into actor_roles (actor_id, role) values (v_actor, 'customer') on conflict (actor_id, role) do nothing;
      end if;
      v_pct := coalesce(p_pct, (select owner_share_pct from rental_settings));
      update agreements set admin_signed_at = now(), admin_signature_url = p_name, actor_id = coalesce(a.actor_id, v_actor), owner_share_pct = v_pct where id = p_id returning * into a;
      -- each line weighs in at its daily rate; its owners share the owners' part
      insert into rental_split (agreement_id, actor_id, fraction)
      select a.id, w.actor_id, sum(v_pct / 100 * w.pct / 100 * (l->>'rate')::numeric) / nullif((select sum((x->>'rate')::numeric) from jsonb_array_elements(a.equipment) x), 0)
        from jsonb_array_elements(a.equipment) l
        cross join lateral (select actor_id, pct from rental_owners o where o.pool = l->>'pool'
                            union all select rental_me(), 100 where not exists (select 1 from rental_owners o where o.pool = l->>'pool')) w
       group by w.actor_id;
      perform rental_invoice_make(a, p_user);
      v_did := true;
    end if;
  elsif p_what = 'picked_up' then
    if a.admin_signed_at is null then raise exception 'Countersign before the gear leaves.'; end if;
    if a.picked_up_at is null then update agreements set picked_up_at = now() where id = p_id; v_did := true; end if;
  elsif p_what = 'returned' then
    if a.picked_up_at is null then raise exception 'Mark it picked up first.'; end if;
    if a.returned_at is null then update agreements set returned_at = now(), status = 'completed' where id = p_id; v_did := true; end if;
  elsif p_what = 'deposit_returned' then
    if a.deposit_received_at is null then raise exception 'This rental has no deposit on file.'; end if;
    if a.deposit_returned_at is null then update agreements set deposit_returned_at = now() where id = p_id; v_did := true; end if;
  else raise exception 'Unknown step';
  end if;
  return jsonb_build_object('did', v_did);
end $$;

-- One payment row (or refund, negative) and everything that follows from it. p_have = what each part can still give.
create function public.rental_money_in(a public.agreements, p_amount numeric, p_have numeric[], p_taxable numeric, p_date date, p_method text, p_source text, p_user uuid) returns uuid
language plpgsql security definer set search_path = public as $$
declare v_id uuid := gen_random_uuid(); v numeric[]; v_items text; i integer; v_tb numeric := 0;
begin
  v := rental_spread(p_amount, p_have);
  if (select sum(x) from unnest(p_have) x) > 0 then v_tb := round(p_taxable * p_amount / (select sum(x) from unnest(p_have) x), 2); end if;
  insert into rental_payments (id, agreement_id, paid_on, method, cash_source, amount, gear, delivery, work, tax, taxable, created_by)
  values (v_id, a.id, p_date, p_method, p_source, p_amount, v[1], v[2], v[3], v[4], v_tb, p_user);
  select string_agg(l->>'label', ' + ') into v_items from jsonb_array_elements(a.equipment) l;
  for i in 1..3 loop
    if v[i] <> 0 then
      insert into income (date, amount, category, payment_method, description, agreement_id, event_na, actor_id, ledger, status, settled_at, cash_source, created_by, external_ref, verified_at, verified_by)
      values (p_date, v[i], (array['Equipment rental', 'Rental delivery', 'Rental work'])[i], p_method,
              case when p_amount < 0 then 'Refund: ' else '' end || (array['Equipment rental', 'Rental delivery', 'Rental work'])[i] || ': ' || a.customer_name || ', ' || v_items,
              a.id, true, a.actor_id, 'come_with', 'received', p_date + time '12:00', p_source, p_user, 'rental:' || v_id || ':' || (array['gear', 'delivery', 'work'])[i], now(), p_user);
    end if;
  end loop;
  insert into rental_tax_log (agreement_id, payment_id, paid_on, sales, taxable, tax_rate, tax, exempt)
  values (a.id, v_id, p_date, v[1] + v[2] + v[3], v_tb, a.tax_rate, v[4], a.tax_exempt);
  perform rental_book_share(a, v_id, p_date, p_user);
  return v_id;
end $$;

drop function public.rental_paid(uuid, date, text, text, boolean, uuid);
create function public.rental_paid(p_id uuid, p_date date, p_method text, p_cash_source text, p_deposit boolean, p_user uuid default null, p_amount numeric default null, p_balance numeric default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; o record; g record; v_bal numeric; v_amt numeric; v_pay uuid; v_dep boolean;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null or a.status = 'cancelled' then raise exception 'RENTAL_GONE'; end if;
  if a.admin_signed_at is null then raise exception 'Countersign before marking it paid.'; end if;
  select * into o from rental_owes(p_id); v_bal := o.total - o.paid; v_amt := coalesce(p_amount, v_bal);
  if p_balance is not null and p_balance <> v_bal then raise exception 'This rental changed: % is left to pay. Close this and open it again.', to_char(v_bal, 'FM$999,990.00'); end if;
  if v_amt < 0 or v_amt > v_bal then raise exception 'This rental has % left to pay.', to_char(v_bal, 'FM$999,990.00'); end if;
  v_dep := coalesce(p_deposit, false) and a.deposit_amount > 0 and a.deposit_received_at is null;
  if v_amt = 0 and not v_dep and a.paid_at is not null then return jsonb_build_object('did', false); end if;
  if v_amt = 0 and not v_dep and v_bal > 0 then raise exception 'This rental needs an amount.'; end if;
  if v_amt > 0 then
    select coalesce(sum(gear), 0) g, coalesce(sum(delivery), 0) d, coalesce(sum(work), 0) w, coalesce(sum(tax), 0) t, coalesce(sum(taxable), 0) tb into g from rental_payments where agreement_id = p_id and amount > 0;
    v_pay := rental_money_in(a, v_amt, array[o.gear - g.g, o.delivery - g.d, o.work - g.w, o.tax - g.t], greatest(o.taxable - g.tb, 0), p_date, p_method, p_cash_source, p_user);
    insert into invoice_payments (invoice_id, paid_on, amount, method, created_by) values (o.invoice_id, p_date, v_amt, lower(p_method), p_user);
    insert into invoice_events (invoice_id, kind, by_profile, detail) values (o.invoice_id, 'payment', p_user, jsonb_build_object('amount', v_amt, 'method', p_method, 'paid_on', p_date));
  end if;
  if v_dep then update agreements set deposit_received_at = now() where id = p_id; end if;
  v_bal := rental_balance(p_id);
  return jsonb_build_object('did', true, 'amount', v_amt, 'balance', v_bal, 'deposit', v_dep);
end $$;

-- Work or a late fee added after the customer signed: lines on the invoice, never a change to the agreement.
create function public.rental_charge(p_id uuid, p_lines jsonb, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; o record; l jsonb; n integer; v_days integer;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null or a.status = 'cancelled' then raise exception 'RENTAL_GONE'; end if;
  if a.admin_signed_at is null then raise exception 'Countersign first. Then work and late fees go on the invoice.'; end if;
  select * into o from rental_owes(p_id);
  select coalesce(max(position), 0) into n from invoice_lines where invoice_id = o.invoice_id;
  for l in select x from jsonb_array_elements(p_lines) x loop
    n := n + 1;
    if l->>'type' = 'late_fee' then
      if exists (select 1 from invoice_lines where invoice_id = o.invoice_id and rental_kind = 'late_fee') then raise exception 'This rental already has a late fee on its invoice. Remove it first.'; end if;
      v_days := (l->>'qty')::integer;
      insert into invoice_lines (invoice_id, position, description, detail, qty, unit_price, taxable, rental_kind, rental_extra)
      values (o.invoice_id, n, 'Late return', 'Half the daily rate, per day late', v_days, a.late_fee_per_day, coalesce((l->>'taxable')::boolean, true), 'late_fee', true);
    else
      insert into invoice_lines (invoice_id, position, description, detail, qty, unit_price, taxable, rental_kind, rental_ref, rental_extra)
      values (o.invoice_id, n, l->>'description', case when (l->>'hourly')::boolean then 'Per hour' end, (l->>'qty')::numeric, (l->>'rate')::numeric, (l->>'taxable')::boolean, 'work', l->>'type', true);
    end if;
  end loop;
  insert into invoice_events (invoice_id, kind, by_profile, detail) values (o.invoice_id, 'note', p_user, jsonb_build_object('text', 'Charges added after signing'));
  return jsonb_build_object('balance', rental_balance(p_id));
end $$;

create function public.rental_uncharge(p_id uuid, p_line uuid) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; l invoice_lines;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null or a.status = 'cancelled' then raise exception 'RENTAL_GONE'; end if;
  select x.* into l from invoice_lines x join invoices i on i.id = x.invoice_id where x.id = p_line and i.agreement_id = p_id and x.rental_extra;
  if l.id is null then raise exception 'This rental was signed with that line, so it stays.'; end if;
  if exists (select 1 from rental_payments where agreement_id = p_id and amount > 0 and created_at > l.created_at) then
    raise exception 'This rental has a payment that covers part of that line. Refund it instead.';
  end if;
  delete from invoice_lines where id = l.id;
  return jsonb_build_object('balance', rental_balance(p_id));
end $$;

create function public.rental_refund(p_id uuid, p_amount numeric, p_date date, p_method text, p_cash_source text, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; g record;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null then raise exception 'RENTAL_GONE'; end if;
  select coalesce(sum(amount), 0) t, coalesce(sum(gear), 0) g, coalesce(sum(delivery), 0) d, coalesce(sum(work), 0) w, coalesce(sum(tax), 0) x, coalesce(sum(taxable), 0) tb into g from rental_payments where agreement_id = p_id;
  if not p_amount > 0 or p_amount > g.t then raise exception 'This rental has % to refund at most.', to_char(g.t, 'FM$999,990.00'); end if;
  perform rental_money_in(a, -p_amount, array[g.g, g.d, g.w, g.x], g.tb, p_date, p_method, p_cash_source, p_user);
  if p_amount = g.t then perform rental_payable_cut(p_id, 'work', null, 1e9); end if;     -- everything back: unpaid work pay too
  insert into invoice_events (invoice_id, kind, by_profile, detail) select id, 'note', p_user, jsonb_build_object('text', 'Refunded ' || to_char(p_amount, 'FM$999,990.00')) from invoices where agreement_id = p_id and deleted_at is null;
  return jsonb_build_object('refunded', p_amount, 'kept', g.t - p_amount);
end $$;

create function public.rental_cancel(p_id uuid, p_refund numeric default 0, p_date date default null, p_method text default null, p_cash_source text default null, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null then raise exception 'RENTAL_GONE'; end if;
  if a.status = 'cancelled' then return jsonb_build_object('did', false); end if;
  if a.picked_up_at is not null then raise exception 'This rental has already gone out. Mark it returned, then use Refund.'; end if;
  if coalesce(p_refund, 0) > 0 then perform rental_refund(p_id, p_refund, p_date, p_method, p_cash_source, p_user); end if;
  perform rental_payable_cut(p_id, 'work', null, 1e9);
  update agreements set status = 'cancelled', balance_due = case when a.admin_signed_at is not null then 0 end where id = p_id;
  update invoices set status = 'void', voided_at = now() where agreement_id = p_id and deleted_at is null and status <> 'void';
  return jsonb_build_object('did', true);
end $$;

-- What we pay a worker. Nothing is owed until this is called. An edit replaces the old amount.
create function public.rental_work_save(p_id uuid, p jsonb, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; r record; v_actor uuid := (p->>'actor_id')::uuid; v_amt numeric := round((p->>'amount')::numeric, 2);
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null or a.status = 'cancelled' then raise exception 'RENTAL_GONE'; end if;
  if a.admin_signed_at is null then raise exception 'Countersign before adding work pay.'; end if;
  if p->>'payable_id' is not null then
    select x.id, x.amount, x.expense_id, x.income_id, e.status into r from rental_payables x join expenses e on e.id = x.expense_id
     where x.id = (p->>'payable_id')::uuid and x.agreement_id = p_id and x.kind = 'work' and x.reversed_at is null for update of x, e;
    if r.id is null then raise exception 'This rental no longer has that work pay.'; end if;
    if r.status = 'paid' then raise exception 'This rental work was already paid out, so it cannot be changed.'; end if;
    update rental_payables set reversed_at = now() where id = r.id;
    update expenses set deleted_at = now() where id = r.expense_id; update income set deleted_at = now() where id = r.income_id;
    if (p->>'remove')::boolean then return jsonb_build_object('did', true); end if;
  end if;
  if not exists (select 1 from actors where id = v_actor and deleted_at is null) then raise exception 'This rental work needs a person.'; end if;
  if not v_amt > 0 then raise exception 'This rental work needs an amount.'; end if;
  return jsonb_build_object('did', true, 'id', rental_payable_add(a, 'work', v_actor, v_amt, (now() at time zone 'America/New_York')::date, null, p_user, p));
end $$;

create function public.rental_payout(p_ids uuid[], p_date date, p_method text, p_cash_source text, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare v_n integer; v_sum numeric;
begin
  perform 1 from rental_payables p join expenses e on e.id = p.expense_id where p.id = any(p_ids) order by p.id for update of p, e;
  select count(*), sum(p.amount) into v_n, v_sum from rental_payables p join expenses e on e.id = p.expense_id where p.id = any(p_ids) and p.reversed_at is null and e.status <> 'paid';
  if v_n = 0 or v_n <> cardinality(p_ids) then raise exception 'This rental money changed since you opened this list. Close it and open it again.'; end if;
  update expenses set status = 'paid', settled_at = p_date + time '12:00', payment_method = p_method, cash_source = p_cash_source where id in (select expense_id from rental_payables where id = any(p_ids));
  return jsonb_build_object('n', v_n, 'total', v_sum);
end $$;

create function public.rental_owners_set(p_pool text, p_owners jsonb) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not exists (select 1 from rental_items where pool = p_pool) then raise exception 'This rental gear does not exist.'; end if;
  delete from rental_owners where pool = p_pool;
  insert into rental_owners (pool, actor_id, pct) select p_pool, (x->>'actor_id')::uuid, (x->>'pct')::numeric from jsonb_array_elements(p_owners) x;
  if (select coalesce(sum(pct), 100) from rental_owners where pool = p_pool) <> 100 then raise exception 'This rental gear''s owners have to add up to 100%%.'; end if;
end $$;

-- ---------------------------------------------------------------- what the screens read
create function public.rental_people() returns jsonb language sql stable security definer set search_path = public as $$
  select jsonb_build_object('me', rental_me(), 'people', (select coalesce(jsonb_agg(jsonb_build_object('id', id, 'name', display_name) order by lower(display_name)), '[]') from actors where deleted_at is null),
    'owners', (select coalesce(jsonb_agg(jsonb_build_object('pool', pool, 'actor_id', actor_id, 'pct', pct) order by created_at, id), '[]') from rental_owners))
$$;

create function public.rental_money(p_id uuid) returns jsonb
language plpgsql stable security definer set search_path = public as $$
declare a agreements; o record; i invoices; g record; v_share numeric; v_work numeric; v_full jsonb; v_over boolean; v jsonb;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null;
  if a.id is null then return null; end if;
  select * into o from rental_owes(p_id); select * into i from invoices where agreement_id = p_id and deleted_at is null;
  select coalesce(sum(amount), 0) net, coalesce(sum(tax), 0) tax, coalesce(sum(gear), 0) gear, coalesce(-sum(amount) filter (where amount < 0), 0) refunded, coalesce(-sum(gear) filter (where amount < 0), 0) gear_back, coalesce(-sum(tax) filter (where amount < 0), 0) tax_back into g from rental_payments where agreement_id = p_id;
  select coalesce(sum(amount) filter (where kind = 'gear'), 0), coalesce(sum(amount) filter (where kind = 'work'), 0) into v_share, v_work from rental_payables where agreement_id = p_id and reversed_at is null;
  v_over := a.status = 'cancelled' or (g.refunded > 0 and g.net = 0);
  if v_over then v_full := jsonb_build_object('paid', g.net, 'tax', g.tax, 'share', v_share, 'work', v_work, 'keeps', g.net - g.tax - v_share - v_work);
  else
    select jsonb_build_object('paid', o.total - g.refunded, 'tax', o.tax - g.tax_back, 'share', z.s, 'work', v_work, 'keeps', o.total - g.refunded - (o.tax - g.tax_back) - z.s - v_work)
      into v_full from (select coalesce(sum(amount), 0) s from rental_shares(p_id, o.gear - g.gear_back)) z;
  end if;
  v := jsonb_build_object('pct', coalesce(a.owner_share_pct, (select owner_share_pct from rental_settings)), 'countersigned', a.admin_signed_at is not null, 'late_fee', a.late_fee_per_day,
    'deposit', a.deposit_amount, 'deposit_state', case when a.deposit_returned_at is not null then 'returned' when a.deposit_received_at is not null then 'held' else 'due' end, 'me', rental_me());
  if i.id is null then return v; end if;
  return v || jsonb_build_object(
    'invoice', jsonb_build_object('id', i.id, 'no', i.invoice_no, 'token', i.public_token, 'status', i.status, 'tax_on', i.tax_enabled, 'tax_rate', i.tax_rate),
    'lines', (select coalesce(jsonb_agg(jsonb_build_object('id', l.id, 'kind', l.rental_kind, 'type', l.rental_ref, 'description', l.description, 'qty', l.qty, 'rate', l.unit_price, 'discount', l.discount_value, 'taxable', l.taxable, 'extra', l.rental_extra,
                'hourly', l.detail = 'Per hour', 'amount', round(l.qty * l.unit_price, 2) - l.discount_value) order by l.position), '[]') from invoice_lines l where l.invoice_id = i.id),
    'totals', jsonb_build_object('gear', o.gear, 'delivery', o.delivery, 'work', o.work, 'tax', o.tax, 'total', o.total, 'paid', o.paid, 'balance', case when a.status = 'cancelled' then 0 else o.total - o.paid end, 'refunded', g.refunded, 'net', g.net),
    'payments', (select coalesce(jsonb_agg(jsonb_build_object('on', paid_on, 'method', method, 'amount', amount, 'gear', gear, 'delivery', delivery, 'work', work, 'tax', tax) order by created_at), '[]') from rental_payments where agreement_id = p_id),
    'payables', (select coalesce(jsonb_agg(jsonb_build_object('id', p.id, 'kind', p.kind, 'actor_id', p.actor_id, 'name', x.display_name, 'amount', p.amount, 'type', p.work_type, 'description', p.description, 'hours', p.hours, 'rate', p.rate,
                'paid', e.status = 'paid', 'paid_on', e.settled_at, 'method', e.payment_method) order by p.created_at), '[]') from rental_payables p join expenses e on e.id = p.expense_id join actors x on x.id = p.actor_id where p.agreement_id = p_id and p.reversed_at is null),
    'now', jsonb_build_object('paid', g.net, 'tax', g.tax, 'share', v_share, 'work', v_work, 'keeps', g.net - g.tax - v_share - v_work),
    'full', v_full,
    -- already paid out for money that went back to the customer
    'flags', (select coalesce(jsonb_agg(jsonb_build_object('name', display_name, 'kind', kind, 'amount', over_amount)), '[]') from (
        select x.display_name, 'gear' kind, sum(p.amount) - coalesce((select s.amount from rental_shares(p_id, g.gear) s where s.actor_id = p.actor_id), 0) over_amount
          from rental_payables p join expenses e on e.id = p.expense_id and e.status = 'paid' join actors x on x.id = p.actor_id where p.agreement_id = p_id and p.kind = 'gear' and p.reversed_at is null group by p.actor_id, x.display_name
        union all
        select x.display_name, 'work', sum(p.amount) from rental_payables p join expenses e on e.id = p.expense_id and e.status = 'paid' join actors x on x.id = p.actor_id
         where v_over and p.agreement_id = p_id and p.kind = 'work' and p.reversed_at is null group by x.display_name) z where over_amount > 0.02));     -- a cent or two is rounding between owners
end $$;

create function public.rental_owed() returns jsonb
language sql stable security definer set search_path = public as $$
  select jsonb_build_object('me', rental_me(),
    'owed', (select coalesce(jsonb_agg(jsonb_build_object('id', p.id, 'actor_id', p.actor_id, 'name', x.display_name, 'kind', p.kind, 'amount', p.amount, 'description', p.description, 'rental', a.id, 'customer', a.customer_name, 'start', a.rental_start) order by x.display_name, p.kind, p.created_at), '[]')
               from rental_payables p join expenses e on e.id = p.expense_id join actors x on x.id = p.actor_id join agreements a on a.id = p.agreement_id where p.reversed_at is null and e.status <> 'paid'),
    'flags', (select coalesce(jsonb_agg(f || jsonb_build_object('rental', a.id, 'customer', a.customer_name)), '[]') from agreements a
               cross join lateral jsonb_array_elements(rental_money(a.id)->'flags') f where a.agreement_type = 'rental' and exists (select 1 from rental_payments r where r.agreement_id = a.id and r.amount < 0)))
$$;

-- ---------------------------------------------------------------- books added together count Come With paying Keith once
create view public.v_pl_internal as
  select to_char(date, 'YYYY-MM') period, category, sum(revenue) revenue, sum(cost) cost
    from (select date, category, amount revenue, 0::numeric cost from income where internal and deleted_at is null
          union all select date, category, 0, amount from expenses where internal and deleted_at is null) x
   where public.internal_reader() and public.finance_reader()
   group by 1, 2;
revoke all on public.v_pl_internal from anon;
revoke insert, update, delete, truncate on public.v_pl_internal from authenticated;
do $$
declare d text; n text;
begin                      -- edits the live definitions, so their gates stay exactly as they are
  d := pg_get_viewdef('public.v_tax_year'::regclass);
  n := replace(d, '(expenses.deleted_at IS NULL)', '((expenses.deleted_at IS NULL) AND (NOT expenses.internal))');
  if n = d then raise exception '315: v_tax_year is not what was expected'; end if;
  execute 'create or replace view public.v_tax_year as ' || n;
  d := pg_get_viewdef('public.v_pl_monthly_vs_budget'::regclass);
  n := replace(d, 'FROM v_pl_monthly', 'FROM (select period, category, cost, revenue from public.v_pl_monthly union all select period, category, -cost, -revenue from public.v_pl_internal) v_pl_monthly');
  if n = d then raise exception '315: v_pl_monthly_vs_budget is not what was expected'; end if;
  execute 'create or replace view public.v_pl_monthly_vs_budget as ' || n;
end $$;

create or replace function public.rental_config() returns jsonb
language sql stable security definer set search_path = public as $$
  select jsonb_build_object('methods', s.methods, 'pickup_time', to_char(s.pickup_time, 'HH24:MI'), 'return_time', to_char(s.return_time, 'HH24:MI'),
                            'tax_on', s.tax_on, 'tax_rate', s.tax_rate, 'tax_delivery', s.tax_delivery, 'pickup_location', s.pickup_location, 'alert_email', coalesce(s.alert_email, (select email from profiles where is_owner limit 1)),
                            'company', s.company_name, 'signer', s.signer_name || coalesce(', ' || nullif(trim(s.signer_title), ''), '') || ', ' || s.company_name)
    from rental_settings s
$$;

-- Service role only, every one of them, the trigger functions included (LEARNINGS 45).
do $$
declare f regprocedure;
begin
  for f in select p.oid::regprocedure from pg_proc p where p.pronamespace = 'public'::regnamespace and p.proname like 'rental\_%' loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
    execute format('grant execute on function %s to service_role', f);
  end loop;
end $$;

commit;
