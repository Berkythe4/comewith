-- 283_dj_lineup_bookings_and_live_contacts.sql
--
-- Two of the DJ tool's "connected data" gaps (Keith, 2026-12-21):
--
-- 1. BEING ON A COME WITH LINEUP MAKES A BOOKING. When an artist with a login (actors.user_id) is put on an event's
--    lineup (event_participants), they get a booking in their own tool: come_with_event_id set, fee = what Come With
--    pays them (ep.fee - 277's rule), set times, venue and city from the event, status by the event (completed ->
--    played, else confirmed). Same shape as 271's import (source 'import', external_ref 'cw:<event id>'), so the two
--    never double up. Later Come With edits flow through ONLY to fields the artist has not changed themselves (a field
--    is overwritten only while it still holds the value Come With last gave it). Taken off the lineup -> an unplayed
--    booking is cancelled with a note; nothing is deleted.
--    These triggers run inside the dashboard's own writes, so they can NEVER fail them: any error becomes a warning.
--    Guests (role 'guest') are not work and get no booking.
--
-- 2. A CONTACT'S DETAILS STAY CURRENT ON EVERY BOOKING. dj_bookings keeps a snapshot (promoter_* , venue_name)
--    because the ICS feed, public gigs and invoices print it. Editing a contact now rewrites the snapshot on that
--    artist's bookings linked to it, so every reader is live without each one joining contacts.
--
-- dj_bookings_fill re-stamped the owner to auth.uid() on INSERT - right for a client, wrong when an admin's
-- dashboard write creates the booking FOR an artist. It now honours dj.cw_sync like the 277/279 guards.

begin;

create or replace function public.dj_bookings_fill()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  if auth.uid() is not null and coalesce(current_setting('dj.cw_sync', true), '') <> 'on' then
    new.owner_user_id := case when tg_op = 'INSERT' then auth.uid() else old.owner_user_id end;
    new.actor_id := (select a.id from public.actors a
                     where a.user_id = new.owner_user_id and a.deleted_at is null
                     order by a.created_at limit 1);
  elsif new.actor_id is null then
    new.actor_id := (select a.id from public.actors a
                     where a.user_id = new.owner_user_id and a.deleted_at is null
                     order by a.created_at limit 1);
  end if;
  new.updated_at := now();
  return new;
end $$;

-- ---------------------------------------------------------------- 1. lineup -> booking
create or replace function public.dj_engagement_for_role(p_role text)
returns text language sql immutable as $$
  select case p_role when 'dj' then 'dj_set' when 'performer' then 'live' when 'host' then 'hosting'
                     when 'producer' then 'production' else 'other' end
$$;

-- Create the booking for one lineup row, if the artist has a login and no booking for that event yet.
create or replace function public.dj_lineup_create(p_ep uuid)
returns uuid language plpgsql security definer set search_path = public as $$
declare ep record; uid uuid; ev record; vn record; new_id uuid;
begin
  select * into ep from public.event_participants where id = p_ep;
  if ep is null or coalesce(ep.role, '') = 'guest' then return null; end if;
  select a.user_id into uid from public.actors a where a.id = ep.actor_id and a.deleted_at is null;
  if uid is null then return null; end if;
  select * into ev from public.events where id = ep.event_id and deleted_at is null;
  if ev is null or ev.event_date is null then return null; end if;
  if exists (select 1 from public.dj_bookings b where b.owner_user_id = uid
             and (b.come_with_event_id = ev.id or b.external_ref = 'cw:' || ev.id)) then return null; end if;
  select v.name, v.city into vn from public.venues v where v.id = ev.venue_id;
  perform set_config('dj.cw_sync', 'on', true);
  insert into public.dj_bookings (owner_user_id, status, event_date, set_start, set_end, event_name, venue_name, city,
                                  promoter_company, fee, notes, source, external_ref, come_with_event_id, engagement)
  values (uid, case when ev.status = 'completed' then 'played' else 'confirmed' end, ev.event_date,
          (ep.set_start at time zone 'America/New_York')::time, (ep.set_end at time zone 'America/New_York')::time,
          ev.name, vn.name, vn.city, 'Come With', ep.fee, 'Added from Come With''s lineup.', 'import', 'cw:' || ev.id, ev.id,
          public.dj_engagement_for_role(ep.role))
  returning id into new_id;
  perform set_config('dj.cw_sync', '', true);
  return new_id;
end $$;
revoke all on function public.dj_lineup_create(uuid) from public, anon, authenticated;
revoke all on function public.dj_engagement_for_role(text) from public, anon;

create or replace function public.dj_lineup_sync()
returns trigger language plpgsql security definer set search_path = public as $$
declare uid uuid;
begin
  begin
    if tg_op = 'INSERT' then
      perform public.dj_lineup_create(new.id);
    elsif tg_op = 'UPDATE' then
      select a.user_id into uid from public.actors a where a.id = new.actor_id and a.deleted_at is null;
      if uid is not null then
        perform set_config('dj.cw_sync', 'on', true);
        update public.dj_bookings b set
          fee       = case when b.fee is not distinct from old.fee then new.fee else b.fee end,
          set_start = case when b.set_start is not distinct from (old.set_start at time zone 'America/New_York')::time
                           then (new.set_start at time zone 'America/New_York')::time else b.set_start end,
          set_end   = case when b.set_end is not distinct from (old.set_end at time zone 'America/New_York')::time
                           then (new.set_end at time zone 'America/New_York')::time else b.set_end end
        where b.owner_user_id = uid and b.come_with_event_id = new.event_id and b.deleted_at is null;
        perform set_config('dj.cw_sync', '', true);
        if not found then perform public.dj_lineup_create(new.id); end if;
      end if;
    else -- DELETE: taken off the lineup. Cancel an unplayed booking Come With made; never delete anything.
      select a.user_id into uid from public.actors a where a.id = old.actor_id;
      if uid is not null then
        perform set_config('dj.cw_sync', 'on', true);
        update public.dj_bookings b set status = 'cancelled',
          notes = concat_ws(E'\n', nullif(b.notes, ''), 'Taken off Come With''s lineup on ' || to_char(now() at time zone 'America/New_York', 'YYYY-MM-DD') || '.')
        where b.owner_user_id = uid and b.come_with_event_id = old.event_id and b.source = 'import'
          and b.status in ('inquiry', 'hold', 'confirmed') and b.deleted_at is null
          and not exists (select 1 from public.event_participants x join public.actors a on a.id = x.actor_id
                          where x.event_id = old.event_id and a.user_id = uid and x.id <> old.id);
        perform set_config('dj.cw_sync', '', true);
      end if;
    end if;
  exception when others then
    perform set_config('dj.cw_sync', '', true);
    raise warning 'dj_lineup_sync skipped: %', sqlerrm;   -- never fail Come With's own lineup edit
  end;
  return null;
end $$;
revoke all on function public.dj_lineup_sync() from public, anon;

create trigger event_participants_dj_booking
  after insert or update of fee, set_start, set_end, actor_id or delete on public.event_participants
  for each row execute function public.dj_lineup_sync();

-- An event edit flows to its bookings, field by field, only where the artist has not changed it.
create or replace function public.dj_event_sync()
returns trigger language plpgsql security definer set search_path = public as $$
declare ov record; nv record;
begin
  begin
    select name, city into ov from public.venues where id = old.venue_id;
    select name, city into nv from public.venues where id = new.venue_id;
    perform set_config('dj.cw_sync', 'on', true);
    update public.dj_bookings b set
      event_name = case when b.event_name is not distinct from old.name then new.name else b.event_name end,
      event_date = case when b.event_date is not distinct from old.event_date and new.event_date is not null then new.event_date else b.event_date end,
      venue_name = case when b.venue_contact_id is null and b.venue_name is not distinct from ov.name then nv.name else b.venue_name end,
      city       = case when b.city is not distinct from ov.city then coalesce(nv.city, b.city) else b.city end,
      status     = case when new.status = 'completed' and b.status = 'confirmed' then 'played' else b.status end
    where b.come_with_event_id = new.id and b.deleted_at is null;
    perform set_config('dj.cw_sync', '', true);
  exception when others then
    perform set_config('dj.cw_sync', '', true);
    raise warning 'dj_event_sync skipped: %', sqlerrm;
  end;
  return null;
end $$;
revoke all on function public.dj_event_sync() from public, anon;

create trigger events_dj_booking
  after update of name, event_date, venue_id, status on public.events
  for each row execute function public.dj_event_sync();

-- ---------------------------------------------------------------- 2. contact edits reach the snapshots
create or replace function public.dj_contact_snapshots()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  perform set_config('dj.cw_sync', 'on', true);
  update public.dj_bookings b set
    promoter_name    = case when new.kind = 'person' then new.display_name else null end,
    promoter_company = case when new.kind = 'person' then new.company else new.display_name end,
    promoter_email   = new.email,
    promoter_phone   = new.phone
  where b.contact_id = new.id and b.owner_user_id = new.owner_user_id;
  update public.dj_bookings b set venue_name = new.display_name
  where b.venue_contact_id = new.id and b.owner_user_id = new.owner_user_id;
  perform set_config('dj.cw_sync', '', true);
  return null;
end $$;
revoke all on function public.dj_contact_snapshots() from public, anon;

create trigger dj_contacts_snapshots
  after update of display_name, company, email, phone, kind on public.dj_contacts
  for each row when ((old.display_name, old.company, old.email, old.phone, old.kind)
                is distinct from (new.display_name, new.company, new.email, new.phone, new.kind))
  execute function public.dj_contact_snapshots();

-- ---------------------------------------------------------------- backfill: lineups already in place
select public.dj_lineup_create(ep.id)
from public.event_participants ep
join public.actors a on a.id = ep.actor_id and a.user_id is not null and a.deleted_at is null
join public.events e on e.id = ep.event_id and e.deleted_at is null
order by e.event_date, ep.bill_order nulls last;

commit;
