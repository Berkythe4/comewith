-- 308_dj_stages_to_venues.sql
-- Keith, 2026-12-26: "As we add stages to venues, like Elsewhere, those should save in the back end as well."
--
-- An artist's venue contact that is linked to our venue (cw_venue_id) now passes its stages on to venues.rooms, so the
-- dashboard has them and every artist who picks that venue is offered them (dj_public_venues already returns rooms).
-- * Only the stage NAME travels. Contacts, gigs, notes, phones: never.
-- * Add-only on our record, except that an artist who renames or removes a stage THEY added, that nobody else uses,
--   fixes it on ours too (a typo should not live forever). Stages we typed are never touched. venue_room_adds = who.
-- * Only venues on the public list, or any venue for an admin-artist: an outside artist cannot write to a private one.
-- * It never fails the save it rides on.
-- Additive.
begin;

create table public.venue_room_adds (
  id uuid primary key default gen_random_uuid(),
  venue_id uuid not null references public.venues(id) on delete cascade,
  room text not null,
  added_by uuid references public.profiles(id) on delete set null,
  created_at timestamptz not null default now()
);
create index venue_room_adds_venue_idx on public.venue_room_adds(venue_id);
alter table public.venue_room_adds enable row level security;
create policy venue_room_adds_admin on public.venue_room_adds for all using (public.is_admin()) with check (public.is_admin());
revoke all on public.venue_room_adds from anon;

-- Mirrors roomKey() in assets/dj-bookings.js ("Zone 1" = "Zone One", "The Hall" = "Hall") - change both.
create or replace function public.venue_room_key(p text)
returns text language sql stable set search_path = public as $$
  select coalesce(string_agg(case w when 'one' then '1' when 'two' then '2' when 'three' then '3' when 'four' then '4' when 'five' then '5' else w end, ' ' order by n), '')
    from regexp_split_to_table(public.normalize_venue_name(p), '\s+') with ordinality t(w, n) where w <> 'the' and w <> ''
$$;
revoke all on function public.venue_room_key(text) from public, anon;
grant execute on function public.venue_room_key(text) to authenticated;

create or replace function public.dj_rooms_to_venue()
returns trigger language plpgsql security definer set search_path = public as $$
declare v record; r text; list text[]; k text;
begin
  if new.kind <> 'venue' or new.cw_venue_id is null or new.deleted_at is not null then return null; end if;
  select id, rooms into v from public.venues x where x.id = new.cw_venue_id and x.deleted_at is null
     and (x.source = 'scene' or x.ra_id is not null or x.public_listing
          or exists (select 1 from public.profiles p where p.id = new.owner_user_id and p.role in ('master_admin', 'sub_admin') and p.deleted_at is null))
   for update;
  if v.id is null then return null; end if;
  list := v.rooms;
  if tg_op = 'UPDATE' and old.cw_venue_id is not distinct from new.cw_venue_id then
    foreach r in array old.rooms loop
      k := public.venue_room_key(r);
      if exists (select 1 from unnest(new.rooms) x where public.venue_room_key(x) = k) then continue; end if;
      if exists (select 1 from public.venue_room_adds a where a.venue_id = v.id and a.added_by = new.owner_user_id and public.venue_room_key(a.room) = k)
         and not exists (select 1 from public.dj_contacts c, unnest(c.rooms) x where c.cw_venue_id = v.id and c.deleted_at is null and c.id <> new.id and public.venue_room_key(x) = k) then
        list := array(select x from unnest(list) with ordinality t(x, n) where public.venue_room_key(x) <> k order by n);
        delete from public.venue_room_adds a where a.venue_id = v.id and public.venue_room_key(a.room) = k;
      end if;
    end loop;
  end if;
  foreach r in array new.rooms loop
    r := left(btrim(r), 80); k := public.venue_room_key(r);
    if k = '' or cardinality(list) >= 40 or exists (select 1 from unnest(list) x where public.venue_room_key(x) = k) then continue; end if;
    list := list || r;
    insert into public.venue_room_adds (venue_id, room, added_by) values (v.id, r, new.owner_user_id);
  end loop;
  if list is distinct from v.rooms then update public.venues set rooms = list where id = v.id; end if;
  return null;
exception when others then
  raise warning 'dj_rooms_to_venue skipped: %', sqlerrm;
  return null;
end $$;
revoke all on function public.dj_rooms_to_venue() from public, anon, authenticated;
create trigger dj_contacts_rooms_to_venue after insert or update of rooms, cw_venue_id, kind on public.dj_contacts
  for each row execute function public.dj_rooms_to_venue();

commit;
