-- 274_dj_gig_pages_and_cw_contacts.sql
--
-- 1. v_artist_gigs gains has_page: the gig is a Come With event with a public page (event.html reads
--    v_public_recap, which is is_featured only). artist.html and the booking tool link those gigs to it.
--    Appended as the LAST column so create-or-replace keeps every existing column in place.
-- 2. A Come With admin who is also an artist (Keith) can pull a person from Come With's own lists (actors +
--    guests = customers) into their PRIVATE contact list. dj_search_cw_people() is the only door: security
--    definer, returns nothing unless is_admin(), name/email/phone/instagram only, 12 rows max. An outside DJ
--    gets an empty answer - Come With's people are never theirs to browse. The copy carries cw_actor_id /
--    cw_guest_id so it stays traceable to the back-end record; nothing writes back to actors or guests.

begin;

create or replace view public.v_artist_gigs as
 SELECT ep.actor_id,
    e.id AS event_id,
    e.name AS event_name,
    e.event_date,
    v.name AS venue_name,
    ep.role,
    NULL::uuid AS booking_id,
    (e.is_featured = true) AS has_page
   FROM ((event_participants ep
     JOIN events e ON (((e.id = ep.event_id) AND (e.deleted_at IS NULL))))
     LEFT JOIN venues v ON ((v.id = e.venue_id)))
  WHERE (((e.is_public = true) OR (e.is_featured = true)) AND (NOT (EXISTS ( SELECT 1
           FROM artist_gig_hidden h
          WHERE ((h.actor_id = ep.actor_id) AND (h.event_id = e.id))))))
UNION ALL
 SELECT b.actor_id,
    NULL::uuid AS event_id,
    COALESCE(b.event_name, b.venue_name) AS event_name,
    b.event_date,
    b.venue_name,
        CASE b.engagement
            WHEN 'dj_set'::text THEN 'dj'::text
            WHEN 'live'::text THEN 'live'::text
            WHEN 'hosting'::text THEN 'host'::text
            WHEN 'production'::text THEN 'production'::text
            ELSE 'other'::text
        END AS role,
    b.id AS booking_id,
    false AS has_page
   FROM (dj_bookings b
     JOIN actors a ON (((a.id = b.actor_id) AND (a.public_profile = true) AND (a.deleted_at IS NULL))))
  WHERE (b.is_public AND (b.deleted_at IS NULL) AND (b.status = ANY (ARRAY['confirmed'::text, 'played'::text])) AND (b.event_date IS NOT NULL) AND (NOT (EXISTS ( SELECT 1
           FROM (event_participants ep2
             JOIN events e2 ON (((e2.id = ep2.event_id) AND (e2.deleted_at IS NULL))))
          WHERE ((ep2.actor_id = b.actor_id) AND (e2.id = b.come_with_event_id) AND (e2.is_public OR e2.is_featured))))));

alter table public.dj_contacts
  add column if not exists cw_actor_id uuid references public.actors(id) on delete set null,
  add column if not exists cw_guest_id uuid references public.guests(id) on delete set null;

create or replace function public.dj_search_cw_people(p_q text)
returns table (src text, id uuid, display_name text, kind text, email text, phone text, instagram text, detail text)
language sql stable security definer set search_path = public as $$
  with q as (select btrim(coalesce(p_q, '')) s)
  select * from (
    select 'actor'::text, a.id, a.display_name, coalesce(a.kind, 'person'), a.email, a.phone, a.instagram,
           nullif(a.legal_name, a.display_name)
      from public.actors a, q
     where a.deleted_at is null and length(q.s) >= 2
       and (a.display_name ilike '%' || q.s || '%' or a.legal_name ilike '%' || q.s || '%' or a.email ilike '%' || q.s || '%')
    union all
    select 'guest'::text, g.id, g.full_name, 'person', g.email, g.phone, null::text, 'Customer'
      from public.guests g, q
     where g.deleted_at is null and g.actor_id is null and length(q.s) >= 2
       and (g.full_name ilike '%' || q.s || '%' or g.email ilike '%' || q.s || '%')
  ) r
  where public.dj_is_artist() and public.is_admin()
  order by (r.display_name ilike (select s from q) || '%') desc, r.display_name
  limit 12
$$;
revoke all on function public.dj_search_cw_people(text) from public, anon;
grant execute on function public.dj_search_cw_people(text) to authenticated;

notify pgrst, 'reload schema';

commit;
