-- COME WITH - 316 filming and editing: packages, an 80/20 split with who does the job, bookings without gear, and two more things to rent
--
--   * DJI Osmo Pocket 3 (C001) and the Focusrite interface (M004) join the catalog. Owner: Come With Consulting (no rental_owners row).
--   * Prices live in rental_settings.film_rates; what each package contains is assets/rental-rules.js (FILM).
--   * On the invoice they are lines of kind 'film' (types shoot_*, edit_*, film_rush), apart from 'work', which keeps its own rules.
--   * SPLIT: film_share_pct (default 80) of the filming money after discounts and before tax goes to rental_film_crew, shared by their pct.
--     Work pay (rental_payables, kind 'film') follows by itself: when the people are picked, when a line is added or removed, on a refund.
--     It covers their gear too, so the gear held for a shoot is never a gear line and earns no owner share.
--   * A shoot HOLDS the camera and interface (agreements.reserves) from midnight of that day to noon the next, like our own events do.
--   * agreements.service_only = a filming or editing booking with no gear rented. Still agreement_type 'rental': same steps, own terms.
-- Additive: every function keeps the arguments the live site calls it with, and no signed agreement is touched.

begin;

-- ---------------------------------------------------------------- two more things to rent
do $$
declare v_n integer;
begin
  select count(*) into v_n from public.equipment_inventory where serial_number in ('C001', 'M004') and deleted_at is null and status = 'available' and rental_pool is null;
  if v_n <> 2 then raise exception '316: expected C001 and M004, once each, available and not in a pool yet; got %', v_n; end if;
end $$;
update public.equipment_inventory e set daily_rate = v.rate, rental_pool = v.pool
  from (values ('C001', 54, 'osmo'), ('M004', 15, 'interface')) v(tag, rate, pool) where e.serial_number = v.tag and e.deleted_at is null;
insert into public.rental_items (key, label, detail, equipment_id, pool, units, sort)
select v.key, v.label, v.detail, e.id, v.pool, 1, v.sort
  from (values ('osmo_pocket3', 'DJI Osmo Pocket 3', 'Pocket gimbal camera', 'C001', 'osmo', 112),
               ('audio_interface', 'Focusrite audio interface', 'USB audio interface, for recording from the mixer', 'M004', 'interface', 114)) v(key, label, detail, tag, pool, sort)
  join public.equipment_inventory e on e.serial_number = v.tag and e.deleted_at is null;

-- ---------------------------------------------------------------- settings, the booking, the money columns
alter table public.rental_settings
  add column film_rates jsonb not null default '{"record":175,"set_video":250,"set_social":325,"full_night":650,"event":750,"cut_sets":150,"clips":75,"extra_hour":100,"edit_hour":75,"rush_pct":25}'
    check (film_rates ?& array['record','set_video','set_social','full_night','event','cut_sets','clips','extra_hour','edit_hour','rush_pct']
           and not jsonb_path_exists(film_rates, '$.* ? (@.type() != "number")') and not jsonb_path_exists(film_rates, '$.* ? (@ <= 0)')),
  add column film_share_pct numeric not null default 80 check (film_share_pct between 0 and 100);

alter table public.agreements
  add column service_only   boolean not null default false,
  add column reserves       jsonb not null default '[]' check (jsonb_typeof(reserves) = 'array'),   -- catalog keys held for a shoot, not charged for
  add column hold_start     timestamptz,
  add column hold_end       timestamptz,
  add column film_share_pct numeric check (film_share_pct between 0 and 100);

create table public.rental_film_crew (              -- who does the filming and editing, and their part of the share
  id           uuid primary key default gen_random_uuid(),
  agreement_id uuid not null references public.agreements(id) on delete cascade,
  actor_id     uuid not null references public.actors(id),
  pct          numeric not null check (pct > 0 and pct <= 100),
  position     integer not null default 1,
  created_at   timestamptz not null default now(),
  unique (agreement_id, actor_id)
);
create index rental_film_crew_actor on public.rental_film_crew (actor_id);
alter table public.rental_film_crew enable row level security;
create policy "Financial viewers read" on public.rental_film_crew for select using (public.can_see_financials());
revoke all on public.rental_film_crew from anon;
revoke insert, update, delete, truncate on public.rental_film_crew from authenticated;
create trigger audit_rental_film_crew after insert or update or delete on public.rental_film_crew for each row execute function public.audit_trigger_function();

alter table public.invoice_lines drop constraint invoice_lines_rental_kind_check;
alter table public.invoice_lines add constraint invoice_lines_rental_kind_check check (rental_kind in ('gear', 'late_fee', 'delivery', 'work', 'film'));
alter table public.rental_payables drop constraint rental_payables_kind_check;
alter table public.rental_payables add constraint rental_payables_kind_check check (kind in ('gear', 'work', 'film'));
alter table public.rental_payments add column film numeric not null default 0;
alter table public.rental_payments drop constraint rental_payments_check;
alter table public.rental_payments add constraint rental_payments_check check (gear + delivery + work + film + tax = amount);

-- ---------------------------------------------------------------- who has what, when
create or replace function public.rental_busy(p_exclude uuid default null)
returns table (kind text, what text, pool text, units integer, s timestamptz, e timestamptz)
language sql stable security definer set search_path = public as $$
  select 'rental', coalesce(a.customer_name, 'Rental'), i.pool, i.units, a.rental_start,
         case when a.picked_up_at is not null then greatest(a.rental_return, now() + interval '1 day') else a.rental_return end
    from agreements a
    cross join lateral jsonb_array_elements(a.equipment) l
    join rental_items i on i.key = l->>'key'
   where a.agreement_type = 'rental' and rental_holds(a) and a.id is distinct from p_exclude
  union all            -- held for a shoot: the dates bound it, so marking the job done early changes nothing
  select 'rental', coalesce(a.customer_name, 'Booking') || ' (filming)', i.pool, i.units, a.hold_start, a.hold_end
    from agreements a
    cross join lateral jsonb_array_elements_text(a.reserves) k
    join rental_items i on i.key = k
   where a.agreement_type = 'rental' and a.offer is not null and a.deleted_at is null and a.id is distinct from p_exclude
     and ((a.status in ('signed', 'completed') and (a.source <> 'public' or a.admin_signed_at is not null)) or (a.status = 'sent' and coalesce(a.hold_until > now(), false)))
  union all
  select 'event', ev.name, q.rental_pool, 1,
         ev.event_date::timestamp at time zone 'America/New_York',
         (coalesce(ev.end_date, ev.event_date) + 1 + time '12:00') at time zone 'America/New_York'
    from equipment_usage u
    join events ev on ev.id = u.event_id
    join equipment_inventory q on q.id = u.equipment_id
   where q.rental_pool is not null and ev.deleted_at is null and ev.status is distinct from 'cancelled'
     and ev.event_date is not null and u.returned_at is null
$$;

-- Everything one booking needs: the gear it rents, the gear its shoot holds, and the two against each other.
create function public.rental_check(p_items text[], p_start timestamptz, p_end timestamptz, p_reserves text[], p_hold_start timestamptz, p_hold_end timestamptz, p_exclude uuid default null)
returns jsonb language plpgsql stable security definer set search_path = public as $$
declare v jsonb := '[]'; r record; v_cap integer; v_used integer;
begin
  if cardinality(p_items) > 0 then v := rental_conflicts(p_items, p_start, p_end, p_exclude); end if;
  if cardinality(p_reserves) > 0 then v := v || rental_conflicts(p_reserves, p_hold_start, p_hold_end, p_exclude); end if;
  if v = '[]' and cardinality(p_items) > 0 and cardinality(p_reserves) > 0 and p_start < p_hold_end and p_end > p_hold_start then
    for r in select h.pool, h.label, h.units need, sum(i.units)::integer mine from rental_items h join rental_items i on i.pool = h.pool
              where h.key = any(p_reserves) and i.key = any(p_items) group by h.pool, h.label, h.units loop
      select count(*) into v_cap from equipment_inventory where rental_pool = r.pool and status = 'available' and deleted_at is null;
      v_used := r.mine + rental_peak(r.pool, greatest(p_start, p_hold_start), least(p_end, p_hold_end), p_exclude);
      if v_used + r.need > v_cap then
        v := v || jsonb_build_array(jsonb_build_object('pool', r.pool, 'label', r.label, 'need', r.need, 'have', v_cap, 'free', greatest(v_cap - v_used, 0), 'with', jsonb_build_array('rented in this same booking')));
      end if;
    end loop;
  end if;
  return v;
end $$;

create or replace function public.rental_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare
  v_items text[]; v_res text[]; v_conf jsonb; v_new boolean; v_old boolean := false; c jsonb;
begin
  if tg_op = 'UPDATE' and old.offer is not null and new.agreement_type <> 'rental' then
    raise exception 'A rental stays a rental.';
  end if;
  if new.agreement_type <> 'rental' then return new; end if;

  -- Signatures, the offer and the handover stamps are written by the rental function, never by a browser.
  if auth.uid() is not null then
    if tg_op = 'INSERT' then
      if new.offer is not null or new.signed_snapshot is not null or new.client_signed_at is not null or new.admin_signed_at is not null then
        raise exception 'Use "Send rental form" for a rental.';
      end if;
    elsif (new.offer, new.offer_rev, new.hold_until, new.signed_snapshot, new.client_signed_at, new.client_signature_url, new.admin_signed_at,
           new.admin_signature_url, new.picked_up_at, new.returned_at, new.paid_at, new.deposit_received_at, new.deposit_returned_at, new.source)
       is distinct from
          (old.offer, old.offer_rev, old.hold_until, old.signed_snapshot, old.client_signed_at, old.client_signature_url, old.admin_signed_at,
           old.admin_signature_url, old.picked_up_at, old.returned_at, old.paid_at, old.deposit_received_at, old.deposit_returned_at, old.source) then
      raise exception 'Signatures and the signed copy cannot be edited here.';
    elsif old.offer is not null and (new.equipment, new.rental_start, new.rental_return, new.subtotal, new.discount, new.delivery_fee, new.tax_rate, new.tax_amount, new.taxable_amount, new.tax_exempt, new.total_amount, new.deposit_amount)
       is distinct from (old.equipment, old.rental_start, old.rental_return, old.subtotal, old.discount, old.delivery_fee, old.tax_rate, old.tax_amount, old.taxable_amount, old.tax_exempt, old.total_amount, old.deposit_amount) then
      raise exception 'Change a rental with "Edit / resend", so the renter sees the new terms.';
    end if;
  end if;

  if auth.uid() is not null and tg_op = 'UPDATE' and (new.reserves, new.hold_start, new.hold_end, new.service_only, new.film_share_pct)
     is distinct from (old.reserves, old.hold_start, old.hold_end, old.service_only, old.film_share_pct) then
    raise exception 'Change this from the booking screen.';
  end if;

  -- Nobody signs a rental without the full terms being saved with it (closes the old mark-signed path).
  if new.client_signed_at is not null and new.signed_snapshot is null then
    raise exception 'A rental cannot be signed without its terms.';
  end if;
  if new.offer is not null and new.status in ('signed', 'completed') and new.signed_snapshot is null then
    raise exception 'This rental has not been signed yet.';
  end if;

  -- What was signed is what stays, for every caller.
  if tg_op = 'UPDATE' and old.client_signed_at is not null and
     (new.customer_name, new.customer_email, new.equipment, new.rental_start, new.rental_return, new.rental_days, new.subtotal, new.discount,
      new.tax_rate, new.tax_amount, new.taxable_amount, new.tax_exempt, new.delivery_fee, new.total_amount, new.deposit_amount, new.late_fee_per_day, new.offer, new.signed_snapshot, new.client_signed_at,
      new.client_signature_url, new.source, new.service_only)
     is distinct from
     (old.customer_name, old.customer_email, old.equipment, old.rental_start, old.rental_return, old.rental_days, old.subtotal, old.discount,
      old.tax_rate, old.tax_amount, old.taxable_amount, old.tax_exempt, old.delivery_fee, old.total_amount, old.deposit_amount, old.late_fee_per_day, old.offer, old.signed_snapshot, old.client_signed_at,
      old.client_signature_url, old.source, old.service_only) then
    raise exception 'This rental is signed. Cancel it and send a new form instead of changing it.';
  end if;

  -- Double-booking. Checked whenever a booking starts to hold gear, or changes what or when it holds.
  v_new := rental_holds(new);
  if tg_op = 'UPDATE' then v_old := rental_holds(old); end if;
  if v_new and (not v_old or (new.equipment, new.rental_start, new.rental_return) is distinct from (old.equipment, old.rental_start, old.rental_return)
                or (new.reserves <> '[]' and (new.reserves, new.hold_start, new.hold_end) is distinct from (old.reserves, old.hold_start, old.hold_end))) then
    perform pg_advisory_xact_lock(hashtext('rental_gear'));   -- two forms sent at once are checked one after the other
    select array_agg(l->>'key') into v_items from jsonb_array_elements(new.equipment) l;
    select array_agg(k) into v_res from jsonb_array_elements_text(new.reserves) k;
    v_conf := rental_check(v_items, new.rental_start, new.rental_return, v_res, new.hold_start, new.hold_end, new.id);
    if jsonb_array_length(v_conf) > 0 then
      c := v_conf->0;
      raise exception 'RENTAL_CONFLICT: %: needs %, only % of % free on those dates (%)', c->>'label', c->>'need', c->>'free', c->>'have',
        coalesce((select string_agg(x, ', ') from jsonb_array_elements_text(c->'with') x), '');
    end if;
  end if;
  return new;
end $$;

create or replace function public.rental_send(p jsonb, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; o agreements; v_actor uuid; v_exp timestamptz; v_token text; v_start timestamptz := (p->>'start')::timestamptz;
begin
  if p->>'id' is not null then
    select * into a from agreements where id = (p->>'id')::uuid and agreement_type = 'rental' and deleted_at is null for update;
    if a.id is null then raise exception 'RENTAL_GONE'; end if;
    if a.client_signed_at is not null then
      -- Signed on the public form and not countersigned: keep that signature as it is, close it, and send a fresh form to approve.
      if a.source <> 'public' or a.admin_signed_at is not null or a.status = 'cancelled' then
        raise exception 'This rental is signed. Cancel it and send a new form instead of changing it.';
      end if;
      update agreements set status = 'cancelled' where id = a.id;
      o := a; a := null;
    end if;
  end if;

  select id into v_actor from actors where lower(email) = lower(p->>'email') and deleted_at is null order by created_at limit 1;
  if v_actor is null then
    insert into actors (kind, display_name, email) values ('person', p->>'name', lower(p->>'email')) returning id into v_actor;
  end if;
  insert into actor_roles (actor_id, role) values (v_actor, 'customer') on conflict (actor_id, role) do nothing;

  v_exp := greatest(least(now() + interval '14 days', v_start), now() + interval '6 hours');
  if a.id is null then
    insert into agreements (agreement_type, status, created_by, replaces, customer_phone, payment_method, notes, event_id)
    values ('rental', 'draft', p_user, o.id, o.customer_phone, o.payment_method, o.notes, o.event_id) returning * into a;
  end if;
  update agreements set
    status = 'sent', actor_id = v_actor, customer_name = p->>'name', customer_email = lower(p->>'email'),
    delivery_address = p->>'delivery_address', delivery_fee = (p->>'delivery_fee')::numeric, discount = (p->>'discount')::numeric,
    equipment = p->'lines', rental_start = v_start, rental_return = (p->>'end')::timestamptz, rental_days = (p->>'days')::integer,
    event_date = left(p->>'pickup_local', 10)::date, subtotal = (p->>'subtotal')::numeric, total_amount = (p->>'total')::numeric,
    tax_rate = (p->>'tax_rate')::numeric, tax_amount = (p->>'tax_amount')::numeric, taxable_amount = (p->>'taxable_amount')::numeric, tax_exempt = (p->>'tax_exempt')::boolean,
    service_only = coalesce((p->>'service_only')::boolean, false), reserves = coalesce(p->'reserves', '[]'), hold_start = (p->>'hold_start')::timestamptz, hold_end = (p->>'hold_end')::timestamptz,
    venue_name = coalesce(p->>'location', venue_name), deposit_amount = (p->>'deposit')::numeric, late_fee_per_day = (p->>'late_fee')::numeric,
    offer_rev = a.offer_rev + 1, offer = (p->'offer') || jsonb_build_object('id', a.id, 'rev', a.offer_rev + 1), hold_until = v_exp
  where id = a.id;
  delete from agreement_links where agreement_id = a.id;
  insert into agreement_links (agreement_id, expires_at) values (a.id, v_exp) returning token into v_token;
  return jsonb_build_object('id', a.id, 'token', v_token, 'expires_at', v_exp);
end $$;

-- ---------------------------------------------------------------- the money
drop function public.rental_owes(uuid);
create function public.rental_owes(p_id uuid, out invoice_id uuid, out gear numeric, out delivery numeric, out work numeric, out film numeric, out taxable numeric, out tax numeric, out total numeric, out paid numeric)
language sql stable security definer set search_path = public as $$
  with i as (select * from invoices where agreement_id = p_id and deleted_at is null),
       l as (select x.rental_kind k, x.taxable t, round(x.qty * x.unit_price, 2) - round(case when x.discount_kind = 'amount' then least(x.discount_value, x.qty * x.unit_price) else 0 end, 2) a
               from invoice_lines x join i on i.id = x.invoice_id),
       s as (select coalesce(sum(a) filter (where k in ('gear', 'late_fee')), 0) g, coalesce(sum(a) filter (where k = 'delivery'), 0) d, coalesce(sum(a) filter (where k = 'work'), 0) w, coalesce(sum(a) filter (where k = 'film'), 0) f,
                    coalesce(sum(a) filter (where t), 0) tb from l)
  select i.id, g, d, w, f, case when i.tax_enabled then tb else 0 end, x.tax, g + d + w + f + x.tax,
         (select coalesce(sum(amount), 0) from invoice_payments p where p.invoice_id = i.id)
    from i cross join s cross join lateral (select case when i.tax_enabled then round(tb * i.tax_rate / 100, 2) else 0 end tax) x
$$;

create or replace function public.rental_payable_add(a public.agreements, p_kind text, p_actor uuid, p_amount numeric, p_date date, p_payment uuid, p_user uuid, p_work jsonb default '{}') returns uuid
language plpgsql security definer set search_path = public as $$
declare v_id uuid := gen_random_uuid(); v_exp uuid; v_inc uuid; v_me boolean := p_actor = rental_me(); v_name text; v_what text;
begin
  select display_name into v_name from actors where id = p_actor;
  v_what := case p_kind when 'gear' then 'Gear owner share' when 'film' then 'Filming and editing' else 'Rental work' || coalesce(' (' || nullif(p_work->>'description', '') || ')', '') end || ': ' || coalesce(a.customer_name, 'rental') || ', '
            || to_char(a.rental_start at time zone 'America/New_York', 'Mon FMDD, YYYY');
  insert into expenses (date, amount, category, vendor, vendor_actor_id, description, ledger, status, expected_amount, event_na, internal, external_ref, created_by, verified_at, verified_by)
  values (p_date, p_amount, case when p_kind = 'gear' then 'Gear owner share' else 'Contractors' end, case when v_me then 'Come With Consulting' else v_name end, p_actor, v_what,
          'come_with', 'accrued', p_amount, true, v_me, 'rental-owed:' || v_id, p_user, now(), p_user) returning id into v_exp;
  if v_me then
    insert into income (date, amount, category, description, ledger, status, expected_amount, event_na, internal, external_ref, created_by, verified_at, verified_by)
    values (p_date, p_amount, case p_kind when 'gear' then 'Gear owner share' when 'film' then 'Filming and editing' else 'Rental work' end, v_what || ' (from Come With)', 'consulting', 'accrued', p_amount, true, true,
            'rental-owed:' || v_id, p_user, now(), p_user) returning id into v_inc;
  end if;
  insert into rental_payables (id, agreement_id, payment_id, kind, actor_id, amount, work_type, description, hours, rate, expense_id, income_id, created_by)
  values (v_id, a.id, p_payment, p_kind, p_actor, p_amount, p_work->>'type', p_work->>'description', (p_work->>'hours')::numeric, (p_work->>'rate')::numeric, v_exp, v_inc, p_user);
  return v_id;
end $$;

-- The filming share of a booking as it stands: after discounts and refunds, before tax. Rounded once; Come With keeps the remainder.
create function public.rental_film_due(p_id uuid) returns numeric
language sql stable security definer set search_path = public as $$
  select case when a.status = 'cancelled' or (p.back > 0 and p.net = 0) then 0
              else round((o.film - p.film_back) * coalesce(a.film_share_pct, (select film_share_pct from rental_settings)) / 100, 2) end
    from agreements a cross join lateral rental_owes(a.id) o
    cross join lateral (select coalesce(sum(amount), 0) net, coalesce(-sum(amount) filter (where amount < 0), 0) back, coalesce(-sum(film) filter (where amount < 0), 0) film_back
                          from rental_payments where agreement_id = a.id) p
   where a.id = p_id
$$;
create function public.rental_film_shares(p_id uuid) returns table (actor_id uuid, amount numeric)
language sql stable security definer set search_path = public as $$
  with c as (select x.actor_id, x.pct, row_number() over (order by x.position, x.actor_id)::integer n from rental_film_crew x where x.agreement_id = p_id)
  select c.actor_id, coalesce(v[c.n], 0) from c cross join (select rental_spread(rental_film_due(p_id), (select array_agg(pct order by n) from c)) v) z
$$;

-- Brings the filming work pay in line with the invoice and the people picked. What was already paid out is never touched: it is flagged.
create function public.rental_film_sync(p_id uuid, p_user uuid default null) returns void
language plpgsql security definer set search_path = public as $$
declare a agreements; s record; r record; v_diff numeric; v_what text;
begin
  select * into a from agreements where id = p_id;
  if a.admin_signed_at is null then return; end if;
  select left(string_agg(l.description, ' + ' order by l.position), 200) into v_what
    from invoice_lines l join invoices i on i.id = l.invoice_id where i.agreement_id = p_id and i.deleted_at is null and l.rental_kind = 'film';
  for s in select x.actor_id, coalesce(f.amount, 0) amount
             from (select f0.actor_id from rental_film_shares(p_id) f0 union select p.actor_id from rental_payables p where p.agreement_id = p_id and p.kind = 'film' and p.reversed_at is null) x
             left join rental_film_shares(p_id) f on f.actor_id = x.actor_id loop
    v_diff := s.amount - (select coalesce(sum(amount), 0) from rental_payables where agreement_id = p_id and kind = 'film' and actor_id = s.actor_id and reversed_at is null);
    if v_diff > 0 then
      select p.id, p.expense_id, p.income_id, p.amount into r from rental_payables p join expenses e on e.id = p.expense_id
       where p.agreement_id = p_id and p.kind = 'film' and p.actor_id = s.actor_id and p.reversed_at is null and e.status <> 'paid' and e.deleted_at is null order by p.created_at desc limit 1 for update of p, e;
      if r.id is null then
        perform rental_payable_add(a, 'film', s.actor_id, v_diff, (now() at time zone 'America/New_York')::date, null, p_user, jsonb_build_object('type', 'film', 'description', v_what));
      else
        update rental_payables set amount = r.amount + v_diff where id = r.id;
        update expenses set amount = r.amount + v_diff, expected_amount = r.amount + v_diff where id = r.expense_id;
        update income set amount = r.amount + v_diff, expected_amount = r.amount + v_diff where id = r.income_id;
      end if;
    elsif v_diff < 0 then perform rental_payable_cut(p_id, 'film', s.actor_id, -v_diff); end if;
  end loop;
  update rental_payables p set description = v_what from expenses e where e.id = p.expense_id and p.agreement_id = p_id and p.kind = 'film' and p.reversed_at is null and e.status <> 'paid' and v_what is not null;
end $$;

-- Pick who does the job, and the share for this job. The work pay is made from it.
create function public.rental_crew_set(p_id uuid, p_pct numeric, p_crew jsonb, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null or a.status = 'cancelled' then raise exception 'RENTAL_GONE'; end if;
  if a.admin_signed_at is null then raise exception 'Countersign before picking who does the job.'; end if;
  if not (select film > 0 from rental_owes(p_id)) then raise exception 'This booking has no filming or editing on it.'; end if;
  if exists (select 1 from jsonb_array_elements(p_crew) x where not exists (select 1 from actors where id = (x->>'actor_id')::uuid and deleted_at is null)) then raise exception 'This booking needs a person on each row.'; end if;
  delete from rental_film_crew where agreement_id = p_id;
  insert into rental_film_crew (agreement_id, actor_id, pct, position) select p_id, (x->>'actor_id')::uuid, (x->>'pct')::numeric, n from jsonb_array_elements(p_crew) with ordinality z(x, n);
  if (select coalesce(sum(pct), 100) from rental_film_crew where agreement_id = p_id) <> 100 then raise exception 'This booking''s people have to add up to 100%%.'; end if;
  update agreements set film_share_pct = coalesce(p_pct, film_share_pct, (select film_share_pct from rental_settings)) where id = p_id;
  perform rental_film_sync(p_id, p_user);
  if exists (select 1 from rental_payables p join expenses e on e.id = p.expense_id and e.status = 'paid' where p.agreement_id = p_id and p.kind = 'film' and p.reversed_at is null
              group by p.actor_id having sum(p.amount) > coalesce((select f.amount from rental_film_shares(p_id) f where f.actor_id = p.actor_id), 0)) then
    raise exception 'This booking already paid someone out for more than that, so their part cannot go down.';
  end if;
  return jsonb_build_object('did', true);
end $$;

create or replace function public.rental_invoice_make(a public.agreements, p_user uuid) returns void
language plpgsql security definer set search_path = public as $$
declare v_inv uuid; v_no integer; v_y integer := extract(year from now() at time zone 'America/New_York'); s jsonb := a.signed_snapshot; m jsonb := a.signed_snapshot->'money';
        v_disc numeric[]; l jsonb; n integer := 0; v_days numeric := (a.signed_snapshot->'money'->>'days')::numeric;
begin
  insert into invoice_counters (year, seq) values (v_y, 1) on conflict (year) do update set seq = invoice_counters.seq + 1 returning seq into v_no;
  insert into invoices (invoice_no, status, bill_to_actor_id, bill_to_name, bill_to_email, bill_to_address, issue_date, tax_enabled, tax_rate, tax_label, notes, pay_paypal, pay_wire, sent_at, ledger, created_by, agreement_id, issuer_name)
  values (coalesce((select nullif(trim(number_prefix), '') from invoice_settings limit 1), 'CW') || '-' || v_y || '-' || lpad(v_no::text, 4, '0'), 'sent', a.actor_id, a.customer_name, a.customer_email, a.delivery_address,
          (now() at time zone 'America/New_York')::date, a.tax_rate is not null, coalesce(a.tax_rate, 0), 'Sales tax',
          case when a.service_only then 'Filming and editing, ' || to_char(a.rental_start at time zone 'America/New_York', 'FMMon FMDD, YYYY') || '. The signed agreement applies.'
               else 'Equipment rental, ' || to_char(a.rental_start at time zone 'America/New_York', 'FMMon FMDD, YYYY') || ' to ' || to_char(a.rental_return at time zone 'America/New_York', 'FMMon FMDD, YYYY')
            || '. The signed rental agreement applies.' end || case when a.tax_exempt then ' Tax-exempt sale.' else '' end,
          false, false, now(), 'come_with', p_user, a.id, coalesce(s->>'company', 'Come With'))
  returning id into v_inv;
  -- the discount, spread over the gear and filming lines by what each one costs (spread() in rental-rules.js)
  select rental_spread(a.discount, array_agg(v order by k, o)) into v_disc from (
    select 1 k, o, (x->>'rate')::numeric * v_days v from jsonb_array_elements(s->'lines') with ordinality z(x, o)
    union all select 2, o, round((x->>'qty')::numeric * (x->>'rate')::numeric, 2) from jsonb_array_elements(coalesce(s->'work', '[]')) with ordinality z(x, o) where x->>'type' ~ '^(shoot|edit|film)_') u;
  for l in select x from jsonb_array_elements(s->'lines') with ordinality z(x, o) order by o loop
    n := n + 1;
    insert into invoice_lines (invoice_id, position, description, detail, qty, unit_price, discount_kind, discount_value, taxable, rental_kind, rental_ref)
    values (v_inv, n, l->>'label', case when v_days = 1 then 'Per day, 1 day' else 'Per day, ' || v_days || ' days' end, v_days, (l->>'rate')::numeric, case when v_disc[n] > 0 then 'amount' end, v_disc[n], true, 'gear', l->>'key');
  end loop;
  for l in select x from jsonb_array_elements(coalesce(s->'work', '[]')) with ordinality z(x, o) where x->>'type' ~ '^(shoot|edit|film)_' order by o loop
    n := n + 1;
    insert into invoice_lines (invoice_id, position, description, detail, qty, unit_price, discount_kind, discount_value, taxable, rental_kind, rental_ref)
    values (v_inv, n, l->>'description', nullif(l->>'detail', ''), (l->>'qty')::numeric, (l->>'rate')::numeric, case when v_disc[n] > 0 then 'amount' end, v_disc[n], (l->>'taxable')::boolean, 'film', l->>'type');
  end loop;
  if a.delivery_fee > 0 then
    n := n + 1;
    insert into invoice_lines (invoice_id, position, description, qty, unit_price, taxable, rental_kind) values (v_inv, n, 'Delivery', 1, a.delivery_fee, coalesce((m->>'tax_delivery')::boolean, true), 'delivery');
  end if;
  for l in select x from jsonb_array_elements(coalesce(s->'work', '[]')) with ordinality z(x, o) where x->>'type' !~ '^(shoot|edit|film)_' order by o loop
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

create or replace function public.rental_mark(p_id uuid, p_what text, p_name text default null, p_pct numeric default null, p_user uuid default null) returns jsonb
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
      update agreements set admin_signed_at = now(), admin_signature_url = p_name, actor_id = coalesce(a.actor_id, v_actor), owner_share_pct = v_pct, film_share_pct = coalesce(film_share_pct, (select film_share_pct from rental_settings)) where id = p_id returning * into a;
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
  elsif p_what = 'done' then                     -- a booking with no gear to hand over
    if not a.service_only then raise exception 'This rental has gear on it: mark it returned.'; end if;
    if a.admin_signed_at is null then raise exception 'Countersign first.'; end if;
    if a.returned_at is null then update agreements set returned_at = now(), status = 'completed' where id = p_id; v_did := true; end if;
  elsif p_what = 'picked_up' then
    if a.service_only then raise exception 'This booking has no gear to pick up.'; end if;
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

create or replace function public.rental_money_in(a public.agreements, p_amount numeric, p_have numeric[], p_taxable numeric, p_date date, p_method text, p_source text, p_user uuid) returns uuid
language plpgsql security definer set search_path = public as $$
declare v_id uuid := gen_random_uuid(); v numeric[]; v_items text; i integer; v_tb numeric := 0;
begin
  v := rental_spread(p_amount, p_have);
  if (select sum(x) from unnest(p_have) x) > 0 then v_tb := round(p_taxable * p_amount / (select sum(x) from unnest(p_have) x), 2); end if;
  insert into rental_payments (id, agreement_id, paid_on, method, cash_source, amount, gear, delivery, work, film, tax, taxable, created_by)
  values (v_id, a.id, p_date, p_method, p_source, p_amount, v[1], v[2], v[3], v[4], v[5], v_tb, p_user);
  select string_agg(l->>'label', ' + ') into v_items from jsonb_array_elements(a.equipment) l;
  for i in 1..4 loop
    if v[i] <> 0 then
      insert into income (date, amount, category, payment_method, description, agreement_id, event_na, actor_id, ledger, status, settled_at, cash_source, created_by, external_ref, verified_at, verified_by)
      values (p_date, v[i], (array['Equipment rental', 'Rental delivery', 'Rental work', 'Filming and editing'])[i], p_method,
              case when p_amount < 0 then 'Refund: ' else '' end || (array['Equipment rental', 'Rental delivery', 'Rental work', 'Filming and editing'])[i] || ': ' || a.customer_name || coalesce(', ' || v_items, ''),
              a.id, true, a.actor_id, 'come_with', 'received', p_date + time '12:00', p_source, p_user, 'rental:' || v_id || ':' || (array['gear', 'delivery', 'work', 'film'])[i], now(), p_user);
    end if;
  end loop;
  insert into rental_tax_log (agreement_id, payment_id, paid_on, sales, taxable, tax_rate, tax, exempt)
  values (a.id, v_id, p_date, v[1] + v[2] + v[3] + v[4], v_tb, a.tax_rate, v[5], a.tax_exempt);
  perform rental_book_share(a, v_id, p_date, p_user);
  perform rental_film_sync(a.id, p_user);
  return v_id;
end $$;

create or replace function public.rental_paid(p_id uuid, p_date date, p_method text, p_cash_source text, p_deposit boolean, p_user uuid default null, p_amount numeric default null, p_balance numeric default null) returns jsonb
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
    select coalesce(sum(gear), 0) g, coalesce(sum(delivery), 0) d, coalesce(sum(work), 0) w, coalesce(sum(film), 0) f, coalesce(sum(tax), 0) t, coalesce(sum(taxable), 0) tb into g from rental_payments where agreement_id = p_id and amount > 0;
    v_pay := rental_money_in(a, v_amt, array[o.gear - g.g, o.delivery - g.d, o.work - g.w, o.film - g.f, o.tax - g.t], greatest(o.taxable - g.tb, 0), p_date, p_method, p_cash_source, p_user);
    insert into invoice_payments (invoice_id, paid_on, amount, method, created_by) values (o.invoice_id, p_date, v_amt, lower(p_method), p_user);
    insert into invoice_events (invoice_id, kind, by_profile, detail) values (o.invoice_id, 'payment', p_user, jsonb_build_object('amount', v_amt, 'method', p_method, 'paid_on', p_date));
  end if;
  if v_dep then update agreements set deposit_received_at = now() where id = p_id; end if;
  v_bal := rental_balance(p_id);
  return jsonb_build_object('did', true, 'amount', v_amt, 'balance', v_bal, 'deposit', v_dep);
end $$;

create or replace function public.rental_charge(p_id uuid, p_lines jsonb, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; o record; l jsonb; n integer; v_days integer;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null or a.status = 'cancelled' then raise exception 'RENTAL_GONE'; end if;
  if a.admin_signed_at is null then raise exception 'Countersign first. Then work and late fees go on the invoice.'; end if;
  select * into o from rental_owes(p_id);
  l := p_lines->0->'hold';                      -- a shoot added after signing holds the gear too; the trigger refuses if it is taken
  if l is not null then update agreements set reserves = l->'reserves', hold_start = (l->>'start')::timestamptz, hold_end = (l->>'end')::timestamptz where id = p_id; end if;
  select coalesce(max(position), 0) into n from invoice_lines where invoice_id = o.invoice_id;
  for l in select x from jsonb_array_elements(p_lines) x loop
    n := n + 1;
    if l->>'type' = 'late_fee' then
      if exists (select 1 from invoice_lines where invoice_id = o.invoice_id and rental_kind = 'late_fee') then raise exception 'This rental already has a late fee on its invoice. Remove it first.'; end if;
      v_days := (l->>'qty')::integer;
      insert into invoice_lines (invoice_id, position, description, detail, qty, unit_price, taxable, rental_kind, rental_extra)
      values (o.invoice_id, n, 'Late return', 'Half the daily rate, per day late', v_days, a.late_fee_per_day, coalesce((l->>'taxable')::boolean, true), 'late_fee', true);
    elsif l->>'type' ~ '^(shoot|edit|film)_' then
      insert into invoice_lines (invoice_id, position, description, detail, qty, unit_price, taxable, rental_kind, rental_ref, rental_extra)
      values (o.invoice_id, n, l->>'description', nullif(l->>'detail', ''), (l->>'qty')::numeric, (l->>'rate')::numeric, (l->>'taxable')::boolean, 'film', l->>'type', true);
    else
      insert into invoice_lines (invoice_id, position, description, detail, qty, unit_price, taxable, rental_kind, rental_ref, rental_extra)
      values (o.invoice_id, n, l->>'description', case when (l->>'hourly')::boolean then 'Per hour' end, (l->>'qty')::numeric, (l->>'rate')::numeric, (l->>'taxable')::boolean, 'work', l->>'type', true);
    end if;
  end loop;
  update agreements set film_share_pct = coalesce(film_share_pct, (select film_share_pct from rental_settings)) where id = p_id and film_share_pct is null;
  perform rental_film_sync(p_id, p_user);
  insert into invoice_events (invoice_id, kind, by_profile, detail) values (o.invoice_id, 'note', p_user, jsonb_build_object('text', 'Charges added after signing'));
  return jsonb_build_object('balance', rental_balance(p_id));
end $$;

create or replace function public.rental_uncharge(p_id uuid, p_line uuid) returns jsonb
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
  if l.rental_kind = 'film' and l.rental_ref <> 'film_rush' and exists (select 1 from invoice_lines where invoice_id = l.invoice_id and rental_ref = 'film_rush' and rental_extra and position > l.position) then
    raise exception 'This booking has a rush fee worked out from that line. Remove the rush first.';
  end if;
  delete from invoice_lines where id = l.id;
  if l.rental_ref like 'shoot%' and not exists (select 1 from invoice_lines where invoice_id = l.invoice_id and rental_ref like 'shoot%') then
    update agreements set reserves = '[]', hold_start = null, hold_end = null where id = p_id;
  end if;
  perform rental_film_sync(p_id);
  return jsonb_build_object('balance', rental_balance(p_id));
end $$;

create or replace function public.rental_refund(p_id uuid, p_amount numeric, p_date date, p_method text, p_cash_source text, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; g record;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null then raise exception 'RENTAL_GONE'; end if;
  select coalesce(sum(amount), 0) t, coalesce(sum(gear), 0) g, coalesce(sum(delivery), 0) d, coalesce(sum(work), 0) w, coalesce(sum(film), 0) f, coalesce(sum(tax), 0) x, coalesce(sum(taxable), 0) tb into g from rental_payments where agreement_id = p_id;
  if not p_amount > 0 or p_amount > g.t then raise exception 'This rental has % to refund at most.', to_char(g.t, 'FM$999,990.00'); end if;
  perform rental_money_in(a, -p_amount, array[g.g, g.d, g.w, g.f, g.x], g.tb, p_date, p_method, p_cash_source, p_user);
  if p_amount = g.t then perform rental_payable_cut(p_id, 'work', null, 1e9); end if;     -- everything back: unpaid work pay too
  insert into invoice_events (invoice_id, kind, by_profile, detail) select id, 'note', p_user, jsonb_build_object('text', 'Refunded ' || to_char(p_amount, 'FM$999,990.00')) from invoices where agreement_id = p_id and deleted_at is null;
  return jsonb_build_object('refunded', p_amount, 'kept', g.t - p_amount);
end $$;

create or replace function public.rental_cancel(p_id uuid, p_refund numeric default 0, p_date date default null, p_method text default null, p_cash_source text default null, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null then raise exception 'RENTAL_GONE'; end if;
  if a.status = 'cancelled' then return jsonb_build_object('did', false); end if;
  if a.picked_up_at is not null then raise exception 'This rental has already gone out. Mark it returned, then use Refund.'; end if;
  if coalesce(p_refund, 0) > 0 then perform rental_refund(p_id, p_refund, p_date, p_method, p_cash_source, p_user); end if;
  perform rental_payable_cut(p_id, 'work', null, 1e9);
  perform rental_payable_cut(p_id, 'film', null, 1e9);
  update agreements set status = 'cancelled', balance_due = case when a.admin_signed_at is not null then 0 end where id = p_id;
  update invoices set status = 'void', voided_at = now() where agreement_id = p_id and deleted_at is null and status <> 'void';
  return jsonb_build_object('did', true);
end $$;

create or replace function public.rental_money(p_id uuid) returns jsonb
language plpgsql stable security definer set search_path = public as $$
declare a agreements; o record; i invoices; g record; v_share numeric; v_work numeric; v_film numeric; v_full jsonb; v_over boolean; v jsonb;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null;
  if a.id is null then return null; end if;
  select * into o from rental_owes(p_id); select * into i from invoices where agreement_id = p_id and deleted_at is null;
  select coalesce(sum(amount), 0) net, coalesce(sum(tax), 0) tax, coalesce(sum(gear), 0) gear, coalesce(-sum(amount) filter (where amount < 0), 0) refunded, coalesce(-sum(gear) filter (where amount < 0), 0) gear_back, coalesce(-sum(tax) filter (where amount < 0), 0) tax_back into g from rental_payments where agreement_id = p_id;
  select coalesce(sum(amount) filter (where kind = 'gear'), 0), coalesce(sum(amount) filter (where kind = 'work'), 0), coalesce(sum(amount) filter (where kind = 'film'), 0) into v_share, v_work, v_film from rental_payables where agreement_id = p_id and reversed_at is null;
  v_over := a.status = 'cancelled' or (g.refunded > 0 and g.net = 0);
  if v_over then v_full := jsonb_build_object('paid', g.net, 'tax', g.tax, 'share', v_share, 'work', v_work, 'film', v_film, 'keeps', g.net - g.tax - v_share - v_work - v_film);
  else
    select jsonb_build_object('paid', o.total - g.refunded, 'tax', o.tax - g.tax_back, 'share', z.s, 'work', v_work, 'film', z.f, 'keeps', o.total - g.refunded - (o.tax - g.tax_back) - z.s - v_work - z.f)
      into v_full from (select coalesce(sum(amount), 0) s, greatest(coalesce(rental_film_due(p_id), 0), v_film) f from rental_shares(p_id, o.gear - g.gear_back)) z;
  end if;
  v := jsonb_build_object('pct', coalesce(a.owner_share_pct, (select owner_share_pct from rental_settings)), 'countersigned', a.admin_signed_at is not null, 'late_fee', a.late_fee_per_day,
    'deposit', a.deposit_amount, 'deposit_state', case when a.deposit_returned_at is not null then 'returned' when a.deposit_received_at is not null then 'held' else 'due' end, 'me', rental_me(), 'service', a.service_only,
    'film', jsonb_build_object('pct', coalesce(a.film_share_pct, (select film_share_pct from rental_settings)), 'due', coalesce(rental_film_due(p_id), 0), 'net', coalesce(o.film, 0),
      'crew', (select coalesce(jsonb_agg(jsonb_build_object('actor_id', c.actor_id, 'name', x.display_name, 'pct', c.pct, 'amount', f.amount) order by c.position), '[]')
                 from rental_film_crew c join actors x on x.id = c.actor_id left join rental_film_shares(p_id) f on f.actor_id = c.actor_id where c.agreement_id = p_id)));
  if i.id is null then return v; end if;
  return v || jsonb_build_object(
    'invoice', jsonb_build_object('id', i.id, 'no', i.invoice_no, 'token', i.public_token, 'status', i.status, 'tax_on', i.tax_enabled, 'tax_rate', i.tax_rate),
    'lines', (select coalesce(jsonb_agg(jsonb_build_object('id', l.id, 'kind', l.rental_kind, 'type', l.rental_ref, 'description', l.description, 'qty', l.qty, 'rate', l.unit_price, 'discount', l.discount_value, 'taxable', l.taxable, 'extra', l.rental_extra,
                'hourly', l.detail = 'Per hour', 'detail', l.detail, 'amount', round(l.qty * l.unit_price, 2) - l.discount_value) order by l.position), '[]') from invoice_lines l where l.invoice_id = i.id),
    'totals', jsonb_build_object('gear', o.gear, 'delivery', o.delivery, 'work', o.work, 'film', o.film, 'tax', o.tax, 'total', o.total, 'paid', o.paid, 'balance', case when a.status = 'cancelled' then 0 else o.total - o.paid end, 'refunded', g.refunded, 'net', g.net),
    'payments', (select coalesce(jsonb_agg(jsonb_build_object('on', paid_on, 'method', method, 'amount', amount, 'gear', gear, 'delivery', delivery, 'work', work, 'film', film, 'tax', tax) order by created_at), '[]') from rental_payments where agreement_id = p_id),
    'payables', (select coalesce(jsonb_agg(jsonb_build_object('id', p.id, 'kind', p.kind, 'actor_id', p.actor_id, 'name', x.display_name, 'amount', p.amount, 'type', p.work_type, 'description', p.description, 'hours', p.hours, 'rate', p.rate,
                'paid', e.status = 'paid', 'paid_on', e.settled_at, 'method', e.payment_method) order by p.created_at), '[]') from rental_payables p join expenses e on e.id = p.expense_id join actors x on x.id = p.actor_id where p.agreement_id = p_id and p.reversed_at is null),
    'now', jsonb_build_object('paid', g.net, 'tax', g.tax, 'share', v_share, 'work', v_work, 'film', v_film, 'keeps', g.net - g.tax - v_share - v_work - v_film),
    'full', v_full,
    -- already paid out for money that went back to the customer
    'flags', (select coalesce(jsonb_agg(jsonb_build_object('name', display_name, 'kind', kind, 'amount', over_amount)), '[]') from (
        select x.display_name, 'gear' kind, sum(p.amount) - coalesce((select s.amount from rental_shares(p_id, g.gear) s where s.actor_id = p.actor_id), 0) over_amount
          from rental_payables p join expenses e on e.id = p.expense_id and e.status = 'paid' join actors x on x.id = p.actor_id where p.agreement_id = p_id and p.kind = 'gear' and p.reversed_at is null group by p.actor_id, x.display_name
        union all
        select x.display_name, 'work', sum(p.amount) - coalesce((select s.amount from rental_film_shares(p_id) s where s.actor_id = p.actor_id), 0)
          from rental_payables p join expenses e on e.id = p.expense_id and e.status = 'paid' join actors x on x.id = p.actor_id where p.agreement_id = p_id and p.kind = 'film' and p.reversed_at is null group by p.actor_id, x.display_name
        union all
        select x.display_name, 'work', sum(p.amount) from rental_payables p join expenses e on e.id = p.expense_id and e.status = 'paid' join actors x on x.id = p.actor_id
         where v_over and p.agreement_id = p_id and p.kind = 'work' and p.reversed_at is null group by x.display_name) z where over_amount > 0.02));     -- a cent or two is rounding between owners
end $$;

create or replace function public.rental_owed() returns jsonb
language sql stable security definer set search_path = public as $$
  select jsonb_build_object('me', rental_me(),
    'owed', (select coalesce(jsonb_agg(jsonb_build_object('id', p.id, 'actor_id', p.actor_id, 'name', x.display_name, 'kind', case p.kind when 'film' then 'work' else p.kind end, 'amount', p.amount, 'description', p.description, 'rental', a.id, 'customer', a.customer_name, 'start', a.rental_start) order by x.display_name, p.kind, p.created_at), '[]')
               from rental_payables p join expenses e on e.id = p.expense_id join actors x on x.id = p.actor_id join agreements a on a.id = p.agreement_id where p.reversed_at is null and e.status <> 'paid'),
    'flags', (select coalesce(jsonb_agg(f || jsonb_build_object('rental', a.id, 'customer', a.customer_name)), '[]') from agreements a
               cross join lateral jsonb_array_elements(rental_money(a.id)->'flags') f where a.agreement_type = 'rental' and exists (select 1 from rental_payments r where r.agreement_id = a.id and r.amount < 0)))
$$;

create or replace function public.rental_config() returns jsonb
language sql stable security definer set search_path = public as $$
  select jsonb_build_object('methods', s.methods, 'pickup_time', to_char(s.pickup_time, 'HH24:MI'), 'return_time', to_char(s.return_time, 'HH24:MI'),
                            'tax_on', s.tax_on, 'tax_rate', s.tax_rate, 'tax_delivery', s.tax_delivery, 'pickup_location', s.pickup_location, 'alert_email', coalesce(s.alert_email, (select email from profiles where is_owner limit 1)),
                            'company', s.company_name, 'film_rates', s.film_rates, 'film_share_pct', s.film_share_pct, 'signer', s.signer_name || coalesce(', ' || nullif(trim(s.signer_title), ''), '') || ', ' || s.company_name)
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
