-- 272_artist_gig_visibility_and_lineups.sql
--
-- 1. The artist decides what fans see. Gigs on a profile come from two places: Come With events they are in
--    the lineup of (public/featured events) and their own bookings marked is_public. An artist could
--    already toggle the second; the first was Come With's call only. artist_gig_hidden lets the artist hide
--    a Come With gig from THEIR OWN profile. It never touches the event, its lineup or anyone else's page.
--    Written only through dj_set_gig_hidden() (must be in that event's lineup); read through dj_event_gigs().
-- 2. v_artist_gigs gains booking_id (APPENDED) so the editor can map a public row back to its booking,
--    and honours the hidden list.
-- 3. Keith (Berky) added to the lineups of Christmas Eve Eve (12/23) and Dance Infusion #4 (3/6/2027),
--    his say-so 2026-12-20. Both events are private (is_public/is_featured false): nothing is published.

begin;

create table public.artist_gig_hidden (
  actor_id   uuid not null references public.actors(id) on delete cascade,
  event_id   uuid not null references public.events(id) on delete cascade,
  created_at timestamptz not null default now(),
  primary key (actor_id, event_id)
);
alter table public.artist_gig_hidden enable row level security;
create policy artist_gig_hidden_admin on public.artist_gig_hidden for all to authenticated
  using (public.is_admin()) with check (public.is_admin());
revoke all on public.artist_gig_hidden from anon;

create or replace function public.dj_event_gigs()
returns table (event_id uuid, event_name text, event_date date, venue_name text, role text, hidden boolean)
language sql stable security definer set search_path = public as $$
  select e.id, e.name, e.event_date, v.name, ep.role,
         exists (select 1 from public.artist_gig_hidden h where h.actor_id = a.id and h.event_id = e.id)
  from public.actors a
  join public.event_participants ep on ep.actor_id = a.id
  join public.events e on e.id = ep.event_id and e.deleted_at is null and (e.is_public or e.is_featured)
  left join public.venues v on v.id = e.venue_id
  where a.user_id = auth.uid() and a.deleted_at is null
  order by e.event_date desc;
$$;
revoke all on function public.dj_event_gigs() from public, anon;
grant execute on function public.dj_event_gigs() to authenticated;

create or replace function public.dj_set_gig_hidden(p_event uuid, p_hidden boolean)
returns boolean language plpgsql security definer set search_path = public as $$
declare v_actor uuid;
begin
  select a.id into v_actor from public.actors a
   join public.event_participants ep on ep.actor_id = a.id and ep.event_id = p_event
   where a.user_id = auth.uid() and a.deleted_at is null limit 1;
  if v_actor is null then raise exception 'not in that lineup'; end if;
  if p_hidden then insert into public.artist_gig_hidden (actor_id, event_id) values (v_actor, p_event) on conflict do nothing;
  else delete from public.artist_gig_hidden where actor_id = v_actor and event_id = p_event; end if;
  return p_hidden;
end $$;
revoke all on function public.dj_set_gig_hidden(uuid, boolean) from public, anon;
grant execute on function public.dj_set_gig_hidden(uuid, boolean) to authenticated;

create or replace view public.v_artist_gigs as
  select ep.actor_id, e.id as event_id, e.name as event_name, e.event_date,
         v.name as venue_name, ep.role, null::uuid as booking_id
  from public.event_participants ep
  join public.events e on e.id = ep.event_id and e.deleted_at is null
  left join public.venues v on v.id = e.venue_id
  where (e.is_public = true or e.is_featured = true)
    and not exists (select 1 from public.artist_gig_hidden h where h.actor_id = ep.actor_id and h.event_id = e.id)
  union all
  select b.actor_id, null::uuid, coalesce(b.event_name, b.venue_name), b.event_date,
         b.venue_name,
         case b.engagement when 'dj_set' then 'dj' when 'live' then 'live' when 'hosting' then 'host'
                           when 'production' then 'production' else 'other' end,
         b.id
  from public.dj_bookings b
  join public.actors a on a.id = b.actor_id and a.public_profile = true and a.deleted_at is null
  where b.is_public and b.deleted_at is null
    and b.status in ('confirmed','played') and b.event_date is not null
    and not exists (select 1 from public.event_participants ep2
                    join public.events e2 on e2.id = ep2.event_id and e2.deleted_at is null
                    where ep2.actor_id = b.actor_id and e2.id = b.come_with_event_id
                      and (e2.is_public or e2.is_featured));

-- 3. lineups (private events; idempotent)
insert into public.event_participants (event_id, actor_id, role, roles, bill_order)
select x.e, '09939421-2095-4151-b943-2d943bf83615', 'dj', '{dj}', x.o
from (values ('e6de208a-c382-4d1e-a845-71aee32f9e39'::uuid, 1), ('74d5e95a-6e0e-4c4a-bbc5-7487556a2be2'::uuid, 2)) x(e, o)
where not exists (select 1 from public.event_participants ep where ep.event_id = x.e and ep.actor_id = '09939421-2095-4151-b943-2d943bf83615');

do $$ begin
  if (select count(*) from public.event_participants where actor_id = '09939421-2095-4151-b943-2d943bf83615'
        and event_id in ('e6de208a-c382-4d1e-a845-71aee32f9e39','74d5e95a-6e0e-4c4a-bbc5-7487556a2be2')) <> 2
  then raise exception 'lineup insert did not land'; end if;
  if exists (select 1 from public.events where id in ('e6de208a-c382-4d1e-a845-71aee32f9e39','74d5e95a-6e0e-4c4a-bbc5-7487556a2be2') and (is_public or is_featured))
  then raise exception 'one of the events is public - stop and ask Keith'; end if;
end $$;

notify pgrst, 'reload schema';

commit;
