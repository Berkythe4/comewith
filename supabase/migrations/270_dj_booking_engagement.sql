-- 270_dj_booking_engagement.sql
--
-- What KIND of work a booking is. A DJ's diary holds more than DJ sets (Keith's 2026 also has hosting,
-- production crew and blackjack dealing), and the tool must not present a dealing shift as a DJ gig.
--   dj_set | live (live act / performance) | hosting | production | other
-- Public gigs (v_artist_gigs) now carry the engagement as the role shown, instead of a hardcoded 'dj'.
-- Additive: existing rows default to dj_set, which is what every row so far is.

begin;

alter table public.dj_bookings add column if not exists engagement text not null default 'dj_set'
  check (engagement in ('dj_set','live','hosting','production','other'));

create or replace view public.v_artist_gigs as
  select ep.actor_id, e.id as event_id, e.name as event_name, e.event_date,
         v.name as venue_name, ep.role
  from public.event_participants ep
  join public.events e on e.id = ep.event_id and e.deleted_at is null
  left join public.venues v on v.id = e.venue_id
  where e.is_public = true or e.is_featured = true
  union all
  select b.actor_id, null::uuid, coalesce(b.event_name, b.venue_name), b.event_date,
         b.venue_name,
         case b.engagement when 'dj_set' then 'dj' when 'live' then 'live' when 'hosting' then 'host'
                           when 'production' then 'production' else 'other' end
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
