-- COME WITH - 313 equipment rentals, start to finish on a phone
--
-- Reuses agreements + agreement_links + sign.html. What is new:
--   * rental_items: what can be rented. The PRICE is not stored there, it is read from
--     equipment_inventory.daily_rate, so there is one price per thing in the database.
--   * equipment_inventory.rental_pool: units that stand in for each other (three CDJ-3000s, two Wave 8s).
--   * agreements gains the renter's details, the OFFER he is shown (items, prices, full terms)
--     and the SNAPSHOT he signed. The snapshot can never be edited afterwards, by anyone.
--   * Double-booking is refused by TRIGGER, so no screen, script or token can get past it. It counts
--     other rentals AND gear assigned to our own events (12/31 already has all three CDJs).
-- All rental_* functions are service-role only: the browser reaches them through the `rental` edge function.

begin;

-- ---------------------------------------------------------------- inventory: pools and rates
alter table public.equipment_inventory add column if not exists rental_pool text;

update public.equipment_inventory e set rental_pool = v.pool
  from (values ('D006','cdj3000'), ('D007','cdj3000'), ('D008','cdj3000'), ('D010','djmv10'), ('D001','flx4'), ('D005','sl1200'),
               ('S007','wave8'), ('S008','wave8'), ('S003','sub18'), ('S005','krk5'), ('A006','jackery')) v(tag, pool)
 where e.serial_number = v.tag and e.deleted_at is null;
update public.equipment_inventory set rental_pool = 'headphones'
 where name = 'DJ Headphones' and status = 'available' and deleted_at is null;

-- RATES: equipment-list.html is the price list (Keith, 2026-12-28).
update public.equipment_inventory e set daily_rate = v.rate
  from (values ('D006',198), ('D007',198), ('D008',198),   -- CDJ-3000 single, was 220
               ('D010',154), ('D001',83), ('D005',121),    -- V10, FLX4, Technics: had none
               ('S003',99), ('S005',28), ('A006',60)       -- 18" sub, KRK single, Jackery with solar panel: had none
       ) v(tag, rate)
 where e.serial_number = v.tag and e.deleted_at is null;
update public.equipment_inventory set daily_rate = 396     -- CDJ-3000 pair, was 440
 where name = 'Pioneer CDJ-3000 (Pair)' and part = 'listing' and status = 'available' and deleted_at is null;
insert into public.equipment_inventory (name, category, brand, model, status, daily_rate, part, used_with, notes)
select 'Pioneer CDJ-3000 (All three)', 'DJ', 'Pioneer DJ', 'CDJ-3000', 'available', 550, 'listing', '{cdj}',
       'Rental listing for units C, D and E together (D006-D008). Cost is on the units.'
 where not exists (select 1 from public.equipment_inventory where name = 'Pioneer CDJ-3000 (All three)' and deleted_at is null);

-- ---------------------------------------------------------------- what can be rented
create table public.rental_items (
  key           text primary key,
  label         text not null,
  detail        text,
  equipment_id  uuid not null references public.equipment_inventory(id),   -- the row whose daily_rate is the price
  pool          text not null,
  units         integer not null default 1 check (units > 0),
  sort          integer not null default 100,
  is_active     boolean not null default true
);
alter table public.rental_items enable row level security;
create policy "Admins read rental items" on public.rental_items for select using (public.is_admin());
revoke all on public.rental_items from anon;

insert into public.rental_items (key, label, detail, equipment_id, pool, units, sort)
select v.key, v.label, v.detail, e.id, v.pool, v.units, v.sort
  from (values
    ('cdj_single', 'Pioneer CDJ-3000 (Single)',       'One unit, case included',               'D006', null,                               'cdj3000',   1, 10),
    ('cdj_pair',   'Pioneer CDJ-3000 (Pair)',         'Any two units, cases included',         null,   'Pioneer CDJ-3000 (Pair)',          'cdj3000',   2, 20),
    ('cdj_trio',   'Pioneer CDJ-3000 (All 3 units)',  'Bundle, cases included',                null,   'Pioneer CDJ-3000 (All three)',     'cdj3000',   3, 30),
    ('djm_v10',    'Pioneer DJM-V10-LF mixer',        '6-channel, case included',              'D010', null,                               'djmv10',    1, 40),
    ('ddj_flx4',   'Pioneer DDJ-FLX4',                '2-channel controller',                  'D001', null,                               'flx4',      1, 50),
    ('sl1200',     'Technics SL-1200M7B',             'Turntable, Ortofon cartridge included', 'D005', null,                               'sl1200',    1, 60),
    ('wave8_pair', 'AlphaTheta Wave 8 (Pair)',        'Stands included',                       null,   'Alpha Theta Wave 8 Speaker (Pair)', 'wave8',    2, 70),
    ('wave8_single','AlphaTheta Wave 8 (Single)',     'One speaker',                           'S007', null,                               'wave8',     1, 80),
    ('thump118s',  'Mackie Thump118S 18" subwoofer',  'Powered, wired PA sub',                 'S003', null,                               'sub18',     1, 90),
    ('krk5',       'KRK Rokit 5 (Single)',            'One studio monitor',                    'S005', null,                               'krk5',      1, 100),
    ('jackery',    'Jackery Explorer 300 + solar panel', 'Portable power',                     'A006', null,                               'jackery',   1, 110),
    ('headphones', 'DJ headphones',                   null,                                    null,   'DJ Headphones',                    'headphones', 1, 120)
  ) v(key, label, detail, tag, nm, pool, units, sort)
  join public.equipment_inventory e
    on e.deleted_at is null and e.status = 'available'
   and ((v.tag is not null and e.serial_number = v.tag) or (v.tag is null and e.name = v.nm));

do $$
begin
  if (select count(*) from public.rental_items) <> 12 then
    raise exception '313: expected 12 rental items, got %', (select count(*) from public.rental_items);
  end if;
  if exists (select 1 from public.rental_items r join public.equipment_inventory e on e.id = r.equipment_id where e.daily_rate is null) then
    raise exception '313: a rental item has no price';
  end if;
  if (select count(*) from public.equipment_inventory where rental_pool = 'cdj3000') <> 3 then
    raise exception '313: the CDJ-3000 pool must hold exactly 3 units';
  end if;
end $$;

-- ---------------------------------------------------------------- the agreement
alter table public.agreements
  add column if not exists source           text not null default 'dashboard',
  add column if not exists customer_name    text,
  add column if not exists customer_email   text,
  add column if not exists customer_phone   text,
  add column if not exists delivery_address text,
  add column if not exists delivery_fee     numeric not null default 0,
  add column if not exists discount         numeric not null default 0,
  add column if not exists rental_days      integer,
  add column if not exists late_fee_per_day numeric,
  add column if not exists offer            jsonb,        -- exactly what the renter is shown
  add column if not exists offer_rev        integer not null default 0,
  add column if not exists hold_until       timestamptz,  -- an unsigned form holds the gear until its link expires
  add column if not exists signed_snapshot  jsonb,        -- exactly what he signed
  add column if not exists picked_up_at     timestamptz,
  add column if not exists returned_at      timestamptz,
  add column if not exists email_log        jsonb not null default '{}'::jsonb;

create index if not exists idx_agreements_rental_window on public.agreements (rental_start, rental_return) where agreement_type = 'rental';

-- RLS already hid these from anon; now the grant is gone too (401, not an empty list).
revoke all on public.agreements, public.agreement_links from anon;

-- ---------------------------------------------------------------- who has what, when
-- One row per booking per pool. A rental holds gear while its form is out (until hold_until) and once signed,
-- until it is marked returned. An event holds its assigned units from midnight of the day to noon after the last day.
create function public.rental_busy(p_exclude uuid default null)
returns table (kind text, what text, pool text, units integer, s timestamptz, e timestamptz)
language sql stable security definer set search_path = public as $$
  select 'rental', coalesce(a.customer_name, 'Rental'), i.pool, i.units, a.rental_start,
         case when a.picked_up_at is not null then greatest(a.rental_return, now() + interval '1 day') else a.rental_return end
    from agreements a
    cross join lateral jsonb_array_elements(a.equipment) l
    join rental_items i on i.key = l->>'key'
   where a.agreement_type = 'rental' and a.deleted_at is null and a.offer is not null and a.returned_at is null
     and (a.status = 'signed' or (a.status = 'sent' and a.hold_until > now()))
     and a.id is distinct from p_exclude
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

-- The most units of a pool in use at any one moment of a window. (Adding up every overlap would refuse
-- two rentals that merely follow each other.)
create function public.rental_peak(p_pool text, p_start timestamptz, p_end timestamptz, p_exclude uuid default null)
returns integer language sql stable security definer set search_path = public as $$
  with b as (select * from rental_busy(p_exclude) x where x.pool = p_pool and x.s < p_end and x.e > p_start),
       t as (select p_start as at union select s from b where s > p_start)
  select coalesce(max(n), 0)::integer from (select (select coalesce(sum(b.units), 0) from b where b.s <= t.at and b.e > t.at) n from t) z
$$;

create function public.rental_conflicts(p_items text[], p_start timestamptz, p_end timestamptz, p_exclude uuid default null)
returns jsonb language sql stable security definer set search_path = public as $$
  with need as (select pool, sum(units)::integer n, string_agg(label, ' + ' order by sort) label
                  from rental_items where key = any(p_items) group by pool),
       have as (select n.*, (select count(*)::integer from equipment_inventory q
                              where q.rental_pool = n.pool and q.status = 'available' and q.deleted_at is null) cap,
                       rental_peak(n.pool, p_start, p_end, p_exclude) used from need n)
  select coalesce(jsonb_agg(jsonb_build_object('pool', pool, 'label', label, 'need', n, 'have', cap, 'free', greatest(cap - used, 0),
           'with', (select coalesce(jsonb_agg(distinct b.what), '[]') from rental_busy(p_exclude) b
                     where b.pool = have.pool and b.s < p_end and b.e > p_start))), '[]'::jsonb)
    from have where n + used > cap
$$;

-- ---------------------------------------------------------------- the guard
create function public.rental_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare
  v_items text[]; v_conf jsonb; v_new boolean; v_old boolean := false; c jsonb;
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
           new.admin_signature_url, new.picked_up_at, new.returned_at)
       is distinct from
          (old.offer, old.offer_rev, old.hold_until, old.signed_snapshot, old.client_signed_at, old.client_signature_url, old.admin_signed_at,
           old.admin_signature_url, old.picked_up_at, old.returned_at) then
      raise exception 'Signatures and the signed copy cannot be edited here.';
    end if;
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
      new.delivery_fee, new.total_amount, new.deposit_amount, new.late_fee_per_day, new.offer, new.signed_snapshot, new.client_signed_at,
      new.client_signature_url)
     is distinct from
     (old.customer_name, old.customer_email, old.equipment, old.rental_start, old.rental_return, old.rental_days, old.subtotal, old.discount,
      old.delivery_fee, old.total_amount, old.deposit_amount, old.late_fee_per_day, old.offer, old.signed_snapshot, old.client_signed_at,
      old.client_signature_url) then
    raise exception 'This rental is signed. Cancel it and send a new form instead of changing it.';
  end if;

  -- Double-booking. Checked whenever a booking starts to hold gear, or changes what or when it holds.
  v_new := new.offer is not null and new.deleted_at is null and new.returned_at is null
           and (new.status = 'signed' or (new.status = 'sent' and new.hold_until > now()));
  if tg_op = 'UPDATE' then
    v_old := old.offer is not null and old.deleted_at is null and old.returned_at is null
             and (old.status = 'signed' or (old.status = 'sent' and old.hold_until > now()));
  end if;
  if v_new and (not v_old or (new.equipment, new.rental_start, new.rental_return) is distinct from (old.equipment, old.rental_start, old.rental_return)) then
    perform pg_advisory_xact_lock(hashtext('rental_gear'));   -- two forms sent at once are checked one after the other
    select array_agg(l->>'key') into v_items from jsonb_array_elements(new.equipment) l;
    v_conf := rental_conflicts(v_items, new.rental_start, new.rental_return, new.id);
    if jsonb_array_length(v_conf) > 0 then
      c := v_conf->0;
      raise exception 'RENTAL_CONFLICT: %: needs %, only % of % free on those dates (%)', c->>'label', c->>'need', c->>'free', c->>'have',
        coalesce((select string_agg(x, ', ') from jsonb_array_elements_text(c->'with') x), '');
    end if;
  end if;
  return new;
end $$;
create trigger rental_guard before insert or update on public.agreements for each row execute function public.rental_guard();

-- The other direction: gear already promised to a renter cannot be assigned to one of our events.
create function public.rental_usage_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare v_pool text; v_cap integer; v_s timestamptz; v_e timestamptz; v_who text;
begin
  select rental_pool into v_pool from equipment_inventory where id = new.equipment_id;
  if v_pool is null or new.event_id is null then return null; end if;
  select event_date::timestamp at time zone 'America/New_York', (coalesce(end_date, event_date) + 1 + time '12:00') at time zone 'America/New_York'
    into v_s, v_e from events where id = new.event_id and event_date is not null;
  if v_s is null then return null; end if;
  perform pg_advisory_xact_lock(hashtext('rental_gear'));
  select string_agg(distinct what, ', ') into v_who from rental_busy() where kind = 'rental' and pool = v_pool and s < v_e and e > v_s;
  if v_who is null then return null; end if;                  -- no renter involved: events behave exactly as before
  select count(*) into v_cap from equipment_inventory where rental_pool = v_pool and status = 'available' and deleted_at is null;
  if rental_peak(v_pool, v_s, v_e) > v_cap then
    raise exception 'That gear is rented out on this date (%).', v_who;
  end if;
  return null;
end $$;
create trigger rental_usage_guard after insert on public.equipment_usage for each row execute function public.rental_usage_guard();

-- ---------------------------------------------------------------- what the edge function calls
create function public.rental_catalog() returns jsonb
language sql stable security definer set search_path = public as $$
  select coalesce(jsonb_agg(jsonb_build_object('key', r.key, 'label', r.label, 'detail', r.detail, 'rate', e.daily_rate,
                                              'pool', r.pool, 'units', r.units) order by r.sort), '[]'::jsonb)
    from rental_items r join equipment_inventory e on e.id = r.equipment_id
   where r.is_active and e.daily_rate > 0 and e.status = 'available' and e.deleted_at is null
$$;

-- A public request becomes a DRAFT: no offer, no link, holds nothing, sends the renter nothing.
create function public.rental_request(p jsonb) returns uuid
language plpgsql security definer set search_path = public as $$
declare v_id uuid;
begin
  perform pg_advisory_xact_lock(hashtext('rental_request'));
  if (select count(*) from agreements where source = 'request' and created_at > now() - interval '1 day'
        and lower(customer_email) = lower(p->>'email')) >= 3
     or (select count(*) from agreements where source = 'request' and created_at > now() - interval '1 day') >= 40 then
    raise exception 'RENTAL_LIMIT';
  end if;
  insert into agreements (agreement_type, status, source, customer_name, customer_email, customer_phone, equipment, rental_start, rental_return,
                          rental_days, event_date, subtotal, total_amount, late_fee_per_day, notes)
  values ('rental', 'draft', 'request', p->>'name', lower(p->>'email'), p->>'phone', p->'lines', (p->>'start')::timestamptz, (p->>'end')::timestamptz,
          (p->>'days')::integer, left(p->>'pickup_local', 10)::date, (p->>'subtotal')::numeric, (p->>'subtotal')::numeric,
          (p->>'late_fee')::numeric, p->>'message')
  returning id into v_id;
  return v_id;
end $$;

-- Create or re-send. One transaction: the row, the hold (checked by the trigger), a fresh link; old links die.
create function public.rental_send(p jsonb, p_user uuid default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; v_actor uuid; v_exp timestamptz; v_token text; v_start timestamptz := (p->>'start')::timestamptz;
begin
  if p->>'id' is not null then
    select * into a from agreements where id = (p->>'id')::uuid and agreement_type = 'rental' and deleted_at is null for update;
    if a.id is null then raise exception 'RENTAL_GONE'; end if;
    if a.client_signed_at is not null then raise exception 'This rental is signed. Cancel it and send a new form instead of changing it.'; end if;
  end if;

  select id into v_actor from actors where lower(email) = lower(p->>'email') and deleted_at is null order by created_at limit 1;
  if v_actor is null then
    insert into actors (kind, display_name, email) values ('person', p->>'name', lower(p->>'email')) returning id into v_actor;
  end if;
  insert into actor_roles (actor_id, role) values (v_actor, 'customer') on conflict (actor_id, role) do nothing;

  v_exp := greatest(least(now() + interval '14 days', v_start), now() + interval '6 hours');
  if a.id is null then
    insert into agreements (agreement_type, status, created_by) values ('rental', 'draft', p_user) returning * into a;
  end if;
  update agreements set
    status = 'sent', actor_id = v_actor, customer_name = p->>'name', customer_email = lower(p->>'email'),
    delivery_address = p->>'delivery_address', delivery_fee = (p->>'delivery_fee')::numeric, discount = (p->>'discount')::numeric,
    equipment = p->'lines', rental_start = v_start, rental_return = (p->>'end')::timestamptz, rental_days = (p->>'days')::integer,
    event_date = left(p->>'pickup_local', 10)::date, subtotal = (p->>'subtotal')::numeric, total_amount = (p->>'total')::numeric,
    deposit_amount = (p->>'deposit')::numeric, late_fee_per_day = (p->>'late_fee')::numeric,
    offer_rev = a.offer_rev + 1, offer = (p->'offer') || jsonb_build_object('id', a.id, 'rev', a.offer_rev + 1), hold_until = v_exp
  where id = a.id;
  delete from agreement_links where agreement_id = a.id;
  insert into agreement_links (agreement_id, expires_at) values (a.id, v_exp) returning token into v_token;
  return jsonb_build_object('id', a.id, 'token', v_token, 'expires_at', v_exp);
end $$;

create function public.rental_get(p_id uuid default null, p_token text default null) returns jsonb
language sql stable security definer set search_path = public as $$
  select to_jsonb(a) || jsonb_build_object('link_token', l.token, 'link_expires_at', l.expires_at)
    from agreements a left join agreement_links l on l.agreement_id = a.id
   where a.agreement_type = 'rental' and a.deleted_at is null and num_nonnulls(p_id, p_token) = 1
     and (a.id = p_id or l.token = p_token)
   order by l.created_at desc nulls last limit 1
$$;

create function public.rental_sign(p_token text, p_rev integer, p_name text, p_phone text, p_payment text, p_ip text, p_agent text) returns uuid
language plpgsql security definer set search_path = public as $$
declare a agreements; l agreement_links;
begin
  select * into l from agreement_links where token = p_token;
  if l.id is null then raise exception 'RENTAL_GONE'; end if;
  select * into a from agreements where id = l.agreement_id for update;
  if a.id is null or a.agreement_type <> 'rental' or a.offer is null or a.deleted_at is not null or a.status = 'cancelled' then raise exception 'RENTAL_GONE'; end if;
  if a.client_signed_at is not null then raise exception 'RENTAL_SIGNED'; end if;
  if a.status <> 'sent' or l.expires_at < now() then raise exception 'RENTAL_EXPIRED'; end if;
  if a.offer_rev <> p_rev then raise exception 'RENTAL_CHANGED'; end if;
  update agreements set status = 'signed', client_signed_at = now(), client_signature_url = p_name, customer_phone = p_phone, payment_method = p_payment,
    signed_snapshot = a.offer || jsonb_build_object('signed', jsonb_build_object(
      'name', p_name, 'phone', p_phone, 'payment_method', p_payment, 'at', now(), 'ip', p_ip, 'agent', p_agent))
  where id = a.id;
  update agreement_links set used_at = now() where id = l.id;
  return a.id;
end $$;

-- Countersign, hand over, take back. Each works once; a second press changes nothing.
create function public.rental_mark(p_id uuid, p_what text, p_name text default null) returns jsonb
language plpgsql security definer set search_path = public as $$
declare a agreements; v_did boolean := false;
begin
  select * into a from agreements where id = p_id and agreement_type = 'rental' and deleted_at is null for update;
  if a.id is null or a.status = 'cancelled' then raise exception 'RENTAL_GONE'; end if;
  if a.client_signed_at is null then raise exception 'The renter has not signed yet.'; end if;
  if p_what = 'countersign' then
    if a.admin_signed_at is null then
      update agreements set admin_signed_at = now(), admin_signature_url = p_name where id = p_id; v_did := true;
    end if;
  elsif p_what = 'picked_up' then
    if a.admin_signed_at is null then raise exception 'Countersign before the gear leaves.'; end if;
    if a.picked_up_at is null then update agreements set picked_up_at = now() where id = p_id; v_did := true; end if;
  elsif p_what = 'returned' then
    if a.picked_up_at is null then raise exception 'Mark it picked up first.'; end if;
    if a.returned_at is null then update agreements set returned_at = now(), status = 'completed' where id = p_id; v_did := true; end if;
  else raise exception 'Unknown step';
  end if;
  return jsonb_build_object('did', v_did);
end $$;

create function public.rental_log_email(p_id uuid, p_entry jsonb) returns void
language sql security definer set search_path = public as $$
  update agreements set email_log = email_log || p_entry where id = p_id
$$;

-- Service role only, every one of them (LEARNINGS 45: revoke from PUBLIC, not from anon).
do $$
declare f regprocedure;
begin
  for f in select p.oid::regprocedure from pg_proc p where p.pronamespace = 'public'::regnamespace and p.proname in
    ('rental_busy','rental_peak','rental_conflicts','rental_guard','rental_usage_guard','rental_catalog','rental_request','rental_send','rental_get',
     'rental_sign','rental_mark','rental_log_email') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
    execute format('grant execute on function %s to service_role', f);
  end loop;
end $$;

commit;
