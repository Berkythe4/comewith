-- 269_dj_bookings.sql
--
-- The DJ booking tool (bookings.html), first product for DJs. Beta user: Kristen London.
--
-- A DJ's gigs are THEIR business, not Come With's. So:
--   * Nothing here is joined into events / the P&L / the KPI views. A booking may point at a
--     Come With event (come_with_event_id) when Come With is the one booking the DJ, nothing more.
--   * Every row is OWNER-only (owner_user_id = auth.uid()), like the planner tables. Come With
--     admins do not see a DJ's fees or promoter contacts through the app.
--   * Only a login LINKED TO AN ARTIST PROFILE (actors.user_id) may write here: dj_is_artist().
--     A radio-listener account (also role 'customer') cannot start using it by accident.
--
-- "Paid" is DERIVED (fee vs sum of payments), never a stored status, so there is one truth.
-- A NULL fee means "not agreed / not entered" and must never render as $0 (§23).
--
-- Public: a booking marked is_public, confirmed or played, shows on the DJ's profile through
-- v_artist_gigs (event_id null). Promoter, fee and notes never leave the table.
-- Anon: both tables anon-revoked (401), and listed in check_anon_exposure.py MUST_BE_EMPTY.

begin;

-- 1. Who may use the tool -------------------------------------------------------------
create or replace function public.dj_is_artist()
returns boolean
language sql stable security definer
set search_path = public
as $$
  select exists (
    select 1 from public.actors a
    join public.profiles p on p.id = a.user_id
    where a.user_id = auth.uid() and a.deleted_at is null and p.deleted_at is null
  );
$$;
revoke all on function public.dj_is_artist() from public, anon;
grant execute on function public.dj_is_artist() to authenticated;

-- 2. Bookings -------------------------------------------------------------------------
create table public.dj_bookings (
  id                 uuid primary key default gen_random_uuid(),
  owner_user_id      uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  actor_id           uuid references public.actors(id) on delete set null,   -- the DJ's profile
  status             text not null default 'inquiry'
                       check (status in ('inquiry','hold','confirmed','played','declined','cancelled')),
  event_date         date,
  set_start          time,
  set_end            time,
  event_name         text,
  venue_name         text,
  city               text,
  promoter_name      text,
  promoter_company   text,
  promoter_email     text,
  promoter_phone     text,
  fee                numeric(10,2) check (fee is null or fee >= 0),        -- null = not set, NOT zero
  deposit_amount     numeric(10,2) check (deposit_amount is null or deposit_amount >= 0),
  deposit_due        date,
  notes              text,
  request_message    text,                                                  -- what a "Book me" sender wrote
  is_public          boolean not null default false,
  source             text not null default 'manual' check (source in ('manual','request','import')),
  external_ref       text,                                                  -- import dedupe key
  come_with_event_id uuid references public.events(id) on delete set null,
  created_at         timestamptz not null default now(),
  updated_at         timestamptz not null default now(),
  deleted_at         timestamptz
);
-- Covers deleted rows on purpose: re-importing the same sheet must not resurrect a gig the DJ removed (§128).
create unique index dj_bookings_owner_ref on public.dj_bookings (owner_user_id, external_ref) where external_ref is not null;
create index dj_bookings_owner_date on public.dj_bookings (owner_user_id, event_date);
create index dj_bookings_actor_public on public.dj_bookings (actor_id) where is_public and deleted_at is null;

-- actor_id is always the owner's own profile: set it server-side, never trust the client.
create or replace function public.dj_bookings_fill()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  if auth.uid() is not null then
    new.owner_user_id := case when tg_op = 'INSERT' then auth.uid() else old.owner_user_id end;
    new.actor_id := (select a.id from public.actors a
                     where a.user_id = new.owner_user_id and a.deleted_at is null
                     order by a.created_at limit 1);
  end if;
  new.updated_at := now();
  return new;
end $$;
create trigger dj_bookings_fill before insert or update on public.dj_bookings
  for each row execute function public.dj_bookings_fill();

alter table public.dj_bookings enable row level security;
create policy dj_bookings_owner on public.dj_bookings for all to authenticated
  using (owner_user_id = auth.uid())
  with check (owner_user_id = auth.uid() and public.dj_is_artist());

-- 3. Payments received ----------------------------------------------------------------
create table public.dj_booking_payments (
  id            uuid primary key default gen_random_uuid(),
  booking_id    uuid not null references public.dj_bookings(id) on delete cascade,
  owner_user_id uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  amount        numeric(10,2) not null check (amount > 0),
  paid_on       date not null default current_date,
  kind          text not null default 'balance' check (kind in ('deposit','balance','other')),
  method        text,
  note          text,
  created_at    timestamptz not null default now()
);
create index dj_booking_payments_booking on public.dj_booking_payments (booking_id);

-- A payment can only hang off a booking of the same owner.
create or replace function public.dj_payments_guard()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  if auth.uid() is not null then new.owner_user_id := auth.uid(); end if;
  if not exists (select 1 from public.dj_bookings b
                 where b.id = new.booking_id and b.owner_user_id = new.owner_user_id) then
    raise exception 'booking not found';
  end if;
  return new;
end $$;
create trigger dj_payments_guard before insert or update on public.dj_booking_payments
  for each row execute function public.dj_payments_guard();

alter table public.dj_booking_payments enable row level security;
create policy dj_booking_payments_owner on public.dj_booking_payments for all to authenticated
  using (owner_user_id = auth.uid())
  with check (owner_user_id = auth.uid() and public.dj_is_artist());

revoke all on public.dj_bookings, public.dj_booking_payments from anon;

-- 4. "Book me" switch on the profile ----------------------------------------------------
alter table public.actors add column if not exists booking_requests_open boolean not null default false;

-- The DJ's own view of themself (customers cannot read actors directly).
create or replace function public.dj_me()
returns table (actor_id uuid, display_name text, public_profile boolean, booking_requests_open boolean)
language sql stable security definer set search_path = public as $$
  select a.id, a.display_name, a.public_profile, a.booking_requests_open
  from public.actors a
  where a.user_id = auth.uid() and a.deleted_at is null
  order by a.created_at limit 1;
$$;
revoke all on function public.dj_me() from public, anon;
grant execute on function public.dj_me() to authenticated;

create or replace function public.dj_set_booking_requests(p_open boolean)
returns boolean
language plpgsql security definer set search_path = public as $$
begin
  if not public.dj_is_artist() then raise exception 'not an artist account'; end if;
  update public.actors set booking_requests_open = p_open
   where user_id = auth.uid() and deleted_at is null;
  return p_open;
end $$;
revoke all on function public.dj_set_booking_requests(boolean) from public, anon;
grant execute on function public.dj_set_booking_requests(boolean) to authenticated;

-- 5. Public surfaces (column lists unchanged except the APPENDED flag) -------------------
create or replace view public.v_public_artists as
  select a.id, a.display_name, a.photo_path, a.bio,
         a.instagram, a.soundcloud, a.tiktok, a.website, a.collective_rank,
         a.booking_requests_open
  from public.actors a
  where a.public_profile = true and a.deleted_at is null
  order by a.collective_rank asc, a.display_name asc;

-- Same gate as 205 for Come With events, plus the DJ's own public gigs. A booking already linked
-- to a Come With event the profile lists is not shown twice.
create or replace view public.v_artist_gigs as
  select ep.actor_id, e.id as event_id, e.name as event_name, e.event_date,
         v.name as venue_name, ep.role
  from public.event_participants ep
  join public.events e on e.id = ep.event_id and e.deleted_at is null
  left join public.venues v on v.id = e.venue_id
  where e.is_public = true or e.is_featured = true
  union all
  select b.actor_id, null::uuid, coalesce(b.event_name, b.venue_name), b.event_date,
         b.venue_name, 'dj'::text
  from public.dj_bookings b
  join public.actors a on a.id = b.actor_id and a.public_profile = true and a.deleted_at is null
  where b.is_public and b.deleted_at is null
    and b.status in ('confirmed','played') and b.event_date is not null
    and not exists (select 1 from public.event_participants ep2
                    join public.events e2 on e2.id = ep2.event_id and e2.deleted_at is null
                    where ep2.actor_id = b.actor_id and e2.id = b.come_with_event_id
                      and (e2.is_public or e2.is_featured));

notify pgrst, 'reload schema';

commit;
