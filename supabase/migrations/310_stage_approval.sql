-- 310_stage_approval.sql
-- Keith, 2026-12-26: "Set any added stages for approval before adding to backend." (And: no hand-typed venues.)
--
-- 308 wrote an artist's stage straight onto our venue. Now it waits in venue_room_adds as 'pending' and nothing reaches
-- venues.rooms (so no other artist is offered it) until someone on the team approves it with decide_venue_room().
-- * The artist's own contact and gigs use the stage at once; only OUR record waits.
-- * One row per artist per stage; a decision covers everyone who suggested the same stage, and is remembered: a declined
--   stage is never asked about again. An artist renaming / removing a stage still waiting changes / withdraws the suggestion.
-- * An approved stage is ours: nothing an artist does afterwards changes it.
-- * New suggestions bell the master admins (dj_note_bell's audience), one open bell per venue.
-- The trigger no longer writes venues, so 309's audit workaround goes with it: the approval is made, and logged, as the admin.
-- venue_room_adds was empty on prod when this was written. Additive.
begin;

alter table public.venue_room_adds
  add column status text not null default 'pending' check (status in ('pending', 'approved', 'declined')),
  add column decided_by uuid references public.profiles(id) on delete set null,
  add column decided_at timestamptz;

create or replace function public.dj_rooms_to_venue()
returns trigger language plpgsql security definer set search_path = public as $$
declare v record; r text; k text; added text[] := '{}'; waiting text[];
begin
  if new.kind <> 'venue' or new.cw_venue_id is null or new.deleted_at is not null then return null; end if;
  select id, name, rooms into v from public.venues x where x.id = new.cw_venue_id and x.deleted_at is null
     and (x.source = 'scene' or x.ra_id is not null or x.public_listing
          or exists (select 1 from public.profiles p where p.id = new.owner_user_id and p.role in ('master_admin', 'sub_admin') and p.deleted_at is null));
  if v.id is null then return null; end if;
  -- withdrawn or renamed before anyone decided
  delete from public.venue_room_adds a where a.venue_id = v.id and a.added_by = new.owner_user_id and a.status = 'pending'
     and not exists (select 1 from public.dj_contacts c, unnest(c.rooms) x where c.owner_user_id = new.owner_user_id and c.cw_venue_id = v.id
                       and c.deleted_at is null and public.venue_room_key(x) = public.venue_room_key(a.room));
  foreach r in array new.rooms loop
    r := left(btrim(r), 80); k := public.venue_room_key(r);
    if k = '' or exists (select 1 from unnest(v.rooms) x where public.venue_room_key(x) = k)
       or exists (select 1 from public.venue_room_adds a where a.venue_id = v.id and public.venue_room_key(a.room) = k
                    and (a.status <> 'pending' or a.added_by = new.owner_user_id)) then continue; end if;
    if not exists (select 1 from public.venue_room_adds a where a.venue_id = v.id and a.status = 'pending' and public.venue_room_key(a.room) = k) then added := added || r; end if;
    insert into public.venue_room_adds (venue_id, room, added_by) values (v.id, r, new.owner_user_id);
  end loop;
  -- one open bell per venue, always listing everything still waiting there
  select array_agg(distinct a.room) into waiting from public.venue_room_adds a where a.venue_id = v.id and a.status = 'pending';
  if waiting is null then
    update public.notifications set status = 'done', done_at = now() where kind = 'stage_approval' and subject_id = v.id and status <> 'done';
  elsif cardinality(added) > 0 then
    delete from public.notifications where kind = 'stage_approval' and subject_id = v.id and status <> 'done';
    insert into public.notifications (user_id, from_user_id, kind, title, body, subject_type, subject_id)
    select p.id, new.owner_user_id, 'stage_approval', case when cardinality(waiting) = 1 then 'Stage to approve at ' else cardinality(waiting) || ' stages to approve at ' end || v.name,
           left(array_to_string(waiting, ', '), 160), 'venue', v.id
      from public.profiles p where p.role = 'master_admin' and p.deleted_at is null;
  end if;
  return null;
exception when others then
  raise warning 'dj_rooms_to_venue skipped: %', sqlerrm;
  return null;
end $$;
revoke all on function public.dj_rooms_to_venue() from public, anon, authenticated;

-- Approve (optionally with the spelling fixed) or decline one suggested stage. Returns the venue's stages afterwards.
create or replace function public.decide_venue_room(p_venue uuid, p_room text, p_approve boolean, p_name text default null)
returns text[] language plpgsql security definer set search_path = public as $$
declare list text[]; nm text := left(btrim(coalesce(nullif(btrim(p_name), ''), p_room)), 80); k text := public.venue_room_key(p_room);
begin
  if not public.is_admin() then raise exception 'Only the team can approve stages' using errcode = '42501'; end if;
  if p_approve is null then raise exception 'Approve or decline?'; end if;
  select rooms into list from public.venues where id = p_venue and deleted_at is null for update;
  if not found then raise exception 'That venue is gone'; end if;
  if not exists (select 1 from public.venue_room_adds where venue_id = p_venue and status = 'pending' and public.venue_room_key(room) = k) then
    raise exception 'Someone already decided on that stage, or it was withdrawn'; end if;
  if p_approve and not exists (select 1 from unnest(list) x where public.venue_room_key(x) = public.venue_room_key(nm)) then
    if public.venue_room_key(nm) = '' then raise exception 'Give the stage a name'; end if;
    if cardinality(list) >= 40 then raise exception 'That venue already has 40 stages'; end if;
    list := list || nm;
    update public.venues set rooms = list where id = p_venue;
  end if;
  update public.venue_room_adds set status = case when p_approve then 'approved' else 'declined' end, decided_by = auth.uid(), decided_at = now()
   where venue_id = p_venue and status = 'pending' and public.venue_room_key(room) = k;
  if not exists (select 1 from public.venue_room_adds where venue_id = p_venue and status = 'pending') then
    update public.notifications set status = 'done', done_at = now() where kind = 'stage_approval' and subject_id = p_venue and status <> 'done';
  end if;
  return list;
end $$;
revoke all on function public.decide_venue_room(uuid, text, boolean, text) from public, anon;
grant execute on function public.decide_venue_room(uuid, text, boolean, text) to authenticated;

commit;
