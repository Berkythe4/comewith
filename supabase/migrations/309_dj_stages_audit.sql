-- 309_dj_stages_audit.sql
-- 308 updated venues inside the artist's own request, so audit_trigger_function() wrote their id into audit_log.actor_id,
-- whose foreign key has no ON DELETE. A DJ who had ever added a stage could then never be deleted. Caught by the e2e,
-- whose throwaway login would not go away. The stage's author is already in venue_room_adds (on delete set null), so the
-- venue's audit row is written with no actor for an artist who is not staff. Nothing else in the function changed.
begin;

create or replace function public.dj_rooms_to_venue()
returns trigger language plpgsql security definer set search_path = public as $$
declare v record; r text; list text[]; k text; claims text := current_setting('request.jwt.claims', true);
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
  if list is distinct from v.rooms then
    -- see the header: the audit row names our staff, never an outside artist (venue_room_adds has who)
    if not public.is_admin() then perform set_config('request.jwt.claims', '', true); end if;
    update public.venues set rooms = list where id = v.id;
    perform set_config('request.jwt.claims', coalesce(claims, ''), true);
  end if;
  return null;
exception when others then
  raise warning 'dj_rooms_to_venue skipped: %', sqlerrm;
  return null;
end $$;
revoke all on function public.dj_rooms_to_venue() from public, anon, authenticated;

commit;
