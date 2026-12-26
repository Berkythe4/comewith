-- 306_dj_people_stages_pay.sql
-- Alpha feedback on the DJ booking tool (Kristen London, 2026-12-26), aligned with the back end's actor model (Keith:
-- "the functionalities should be basically the same front and back end").
--
-- 1. PEOPLE BELONG TO A COMPANY OR VENUE. dj_contacts.org_id = the same idea and name as actors.org_id. The old free
--    text `company` stays as a snapshot of that name (invoices and older readers print it). contact_function = the
--    same list as venue_contacts.function on the dashboard.
-- 2. STAGES. dj_contacts.rooms on a venue; dj_bookings.venue_room is the one played. venue_name stays the printed
--    snapshot ("Elsewhere Chatroom"), so the ICS feed, public gigs and invoices need no change. "room", not "stage",
--    because events.stage already means the pipeline stage. The back end's venues table gets the same two columns
--    (venue_type, rooms) and dj_public_venues() hands them to every artist.
-- 3. WHO BOOKED YOU can be a company or venue (contact_id, already allowed) plus the person there (booker_person_id).
-- 4. PAY. fee stays what the ARTIST gets, because every money screen reads it. pay_type / pay_percent say how it was
--    agreed; set_total / dj_count / set_hours are how a shared set backs into it and into pay per hour. Comp is NOT a
--    pay_type: it is the existing no_fee + reason (293), one truth.
-- 5. engagement gains 'radio' (Radio show).
--
-- Additive, except: dj_public_venues() is dropped and recreated in this transaction because its return type grows (the
-- deployed page ignores the extra columns), and dj_contact_snapshots() is replaced.
begin;

-- ---------------------------------------------------------------- columns
alter table public.dj_contacts
  add column if not exists org_id uuid references public.dj_contacts(id) on delete set null,
  add column if not exists contact_function text,
  add column if not exists venue_type text,
  add column if not exists rooms text[] not null default '{}';
create index if not exists dj_contacts_org_idx on public.dj_contacts(org_id) where org_id is not null;
alter table public.dj_contacts
  add constraint dj_contacts_function_check check (contact_function in ('booking', 'sound', 'day_of', 'gm', 'security', 'other')),
  add constraint dj_contacts_venue_type_check check (venue_type in ('club', 'bar', 'diy', 'restaurant', 'festival', 'outdoor', 'radio', 'private', 'other')),
  add constraint dj_contacts_rooms_check check (cardinality(rooms) <= 40);

alter table public.dj_bookings
  add column if not exists venue_room text,
  add column if not exists booker_person_id uuid references public.dj_contacts(id) on delete set null,
  add column if not exists pay_type text,
  add column if not exists pay_percent numeric,
  add column if not exists set_total numeric,
  add column if not exists dj_count integer,
  add column if not exists set_hours numeric;
create index if not exists dj_bookings_booker_person_idx on public.dj_bookings(booker_person_id) where booker_person_id is not null;
alter table public.dj_bookings
  add constraint dj_bookings_venue_room_check check (char_length(venue_room) <= 80),
  add constraint dj_bookings_pay_type_check check (pay_type in ('flat', 'percent_bar', 'percent_door', 'guarantee_plus', 'hourly', 'other')),
  add constraint dj_bookings_pay_percent_check check (pay_percent > 0 and pay_percent <= 100),
  add constraint dj_bookings_set_total_check check (set_total >= 0),
  add constraint dj_bookings_dj_count_check check (dj_count between 1 and 50),
  add constraint dj_bookings_set_hours_check check (set_hours > 0 and set_hours <= 24);
alter table public.dj_bookings drop constraint dj_bookings_engagement_check;
alter table public.dj_bookings add constraint dj_bookings_engagement_check
  check (engagement in ('dj_set', 'radio', 'live', 'hosting', 'production', 'other'));

-- the back end's own venues: same two facts, same codes
alter table public.venues
  add column if not exists venue_type text,
  add column if not exists rooms text[] not null default '{}';
alter table public.venues
  add constraint venues_venue_type_check check (venue_type in ('club', 'bar', 'diy', 'restaurant', 'festival', 'outdoor', 'radio', 'private', 'other'));
-- Only rooms already on file as linked aliases, plus Elsewhere's Loft. Every other venue's type stays blank: not guessed.
update public.venues set venue_type = 'club', rooms = array['The Hall', 'Zone One', 'Loft', 'Rooftop', 'Chatroom']
 where id = public.resolve_venue_name('Elsewhere');
update public.venues set rooms = array['Ruins'] where id = public.resolve_venue_name('Knockdown Center');

-- ---------------------------------------------------------------- 1. a person's org is the artist's own company or venue
create or replace function public.dj_contacts_org_guard()
returns trigger language plpgsql security definer set search_path = public as $$
declare o record;
begin
  if new.kind <> 'person' then
    new.org_id := null; new.contact_function := null;
  elsif tg_op = 'UPDATE' and old.kind <> 'person' and exists (select 1 from public.dj_contacts m where m.org_id = new.id and m.deleted_at is null) then
    raise exception 'Move the people under % first: a person can''t have people working there.', old.display_name;
  end if;
  if new.kind <> 'venue' then new.venue_type := null; new.rooms := '{}'; end if;
  if new.org_id is not null then
    select id, owner_user_id, kind, display_name into o from public.dj_contacts where id = new.org_id;
    if o.id is null or o.owner_user_id <> new.owner_user_id or o.kind = 'person' or o.id = new.id then
      raise exception 'That company or venue is not in your contacts.';
    end if;
    new.company := o.display_name;
  elsif tg_op = 'UPDATE' and old.org_id is not null and new.company is not distinct from old.company then
    new.company := null;   -- unlinked: the snapshot goes with the link
  end if;
  return new;
end $$;
revoke all on function public.dj_contacts_org_guard() from public, anon, authenticated;
-- "z": BEFORE triggers fire by name, and the owner must be stamped (dj_contacts_stamp) first.
create trigger dj_contacts_z_org before insert or update on public.dj_contacts
  for each row execute function public.dj_contacts_org_guard();

-- A booking only ever points at its own owner's contacts (a foreign key ignores RLS).
create or replace function public.dj_bookings_refs_guard()
returns trigger language plpgsql security definer set search_path = public as $$
declare k text; v uuid; ov uuid; n jsonb := to_jsonb(new); o jsonb := case when tg_op = 'UPDATE' then to_jsonb(old) else '{}'::jsonb end;
begin
  foreach k in array array['contact_id', 'venue_contact_id', 'client_contact_id', 'booker_person_id'] loop
    v := (n ->> k)::uuid; ov := (o ->> k)::uuid;
    if v is not null and v is distinct from ov
       and not exists (select 1 from public.dj_contacts c where c.id = v and c.owner_user_id = new.owner_user_id and (k <> 'booker_person_id' or c.kind = 'person')) then
      raise exception 'That contact is not in your contacts.';
    end if;
  end loop;
  return new;
end $$;
revoke all on function public.dj_bookings_refs_guard() from public, anon, authenticated;
create trigger dj_bookings_z_refs before insert or update on public.dj_bookings
  for each row execute function public.dj_bookings_refs_guard();

-- ---------------------------------------------------------------- 2 + 3. snapshots know about rooms and the person there
-- Mirrors venueLabel() in assets/dj-bookings.js - change both.
create or replace function public.dj_venue_label(p_name text, p_room text)
returns text language sql immutable as $$
  select case when btrim(coalesce(p_room, '')) = '' then p_name
              when strpos(lower(btrim(p_room)), lower(btrim(p_name))) = 1 then btrim(p_room)
              else btrim(p_name) || ' ' || btrim(p_room) end
$$;
revoke all on function public.dj_venue_label(text, text) from public, anon;
grant execute on function public.dj_venue_label(text, text) to authenticated;

-- 283's version set dj.cw_sync, which made the history say "Come With" when an artist renamed their own contact.
-- It is not needed here: the owner is unchanged and dj_bookings_fill keeps it.
create or replace function public.dj_contact_snapshots()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  update public.dj_bookings b set (promoter_name, promoter_company, promoter_email, promoter_phone) = (
      select case when c.kind = 'person' then c.display_name else p.display_name end,
             case when c.kind = 'person' then c.company else c.display_name end,
             coalesce(p.email, c.email), coalesce(p.phone, c.phone)
        from public.dj_contacts c left join public.dj_contacts p on p.id = b.booker_person_id
       where c.id = b.contact_id)
   where (b.contact_id = new.id or (b.booker_person_id = new.id and b.contact_id is not null)) and b.owner_user_id = new.owner_user_id;
  update public.dj_bookings b set venue_name = public.dj_venue_label(new.display_name, b.venue_room)
   where b.venue_contact_id = new.id and b.owner_user_id = new.owner_user_id
     and b.venue_name is distinct from public.dj_venue_label(new.display_name, b.venue_room);
  -- a renamed company or venue is renamed on its people (which refreshes their bookings through this same trigger)
  if new.kind <> 'person' and new.display_name is distinct from old.display_name then
    update public.dj_contacts m set company = new.display_name where m.org_id = new.id and m.owner_user_id = new.owner_user_id;
  end if;
  return null;
end $$;
revoke all on function public.dj_contact_snapshots() from public, anon;

-- ---------------------------------------------------------------- the public venue list carries type + rooms
drop function public.dj_public_venues(text, text[]);
create function public.dj_public_venues(p_q text default null, p_names text[] default null)
returns table(asked text, id uuid, display_name text, address text, city text, phone text, website text, instagram text,
              capacity integer, ra_url text, is_closed boolean, venue_type text, rooms text[])
language sql stable security definer set search_path = public as $$
  with hit as (
    select n.asked, public.resolve_venue_name(n.asked) as vid
      from (select distinct x as asked from unnest(p_names[1:500]) x where btrim(coalesce(x, '')) <> '') n
     where p_names is not null
    union all
    (select null::text, v.id from public.venues v
      where p_names is null and length(btrim(coalesce(p_q, ''))) >= 2
        and (strpos(lower(v.name), lower(btrim(p_q))) > 0 or strpos(v.name_norm, public.normalize_venue_name(p_q)) > 0)
        and v.deleted_at is null and v.name !~* '^\s*(tba|secret)\y' and (v.source = 'scene' or v.ra_id is not null or v.public_listing)
      order by strpos(lower(v.name), lower(btrim(p_q))) = 1 desc, v.is_closed, v.name limit 12)
  )
  select h.asked, v.id, v.name, v.address,
         case when v.address ~* 'brooklyn' then 'Brooklyn' when v.address ~* 'queens|ridgewood|maspeth|long island city|astoria' then 'Queens'
              when v.address ~* 'bronx' then 'Bronx' else v.city end,
         v.public_phone, v.website, v.instagram, v.capacity, v.ra_url, v.is_closed, v.venue_type, v.rooms
    from hit h join public.venues v on v.id = h.vid
   where public.dj_is_artist() and v.deleted_at is null and v.name !~* '^\s*(tba|secret)\y'
     and (v.source = 'scene' or v.ra_id is not null or v.public_listing)
$$;
revoke all on function public.dj_public_venues(text, text[]) from public, anon;
grant execute on function public.dj_public_venues(text, text[]) to authenticated, service_role;

-- ---------------------------------------------------------------- 5. a public radio show says so
do $$
declare d text := pg_get_viewdef('public.v_artist_gigs'::regclass);
begin
  if position('''radio''' in d) = 0 then
    d := replace(d, 'WHEN ''live''::text THEN ''live''::text', 'WHEN ''radio''::text THEN ''radio''::text WHEN ''live''::text THEN ''live''::text');
    if position('''radio''' in d) = 0 then raise exception 'v_artist_gigs: role CASE not found, nothing replaced'; end if;
    execute 'create or replace view public.v_artist_gigs as ' || d;
  end if;
end $$;

commit;
