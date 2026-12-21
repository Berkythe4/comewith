-- 275_dj_booking_venue_and_show_times.sql
--
-- 1. A booking's VENUE is picked like "Who booked you": from the artist's own contacts, or (admin-artists only)
--    from Come With's back end. dj_bookings.venue_contact_id links the contact; venue_name stays the snapshot
--    that v_artist_gigs, the calendar feed and invoices print, so nothing downstream changes.
-- 2. dj_bookings.show_start / show_end: the event's own hours (doors to close), separate from the artist's set.
--    Both optional; the form keeps them behind "+ Show times" so a booking is not a wall of time boxes.
-- 3. dj_search_cw_venues(): the only door from an artist to Come With's venues table (+ org actors, which is
--    where clubs that are also clients live). Security definer, nothing unless dj_is_artist() AND is_admin(),
--    12 rows. An outside DJ gets an empty answer. dj_contacts.cw_venue_id keeps a copy traceable; nothing
--    writes back to venues or actors.

begin;

alter table public.dj_bookings
  add column if not exists venue_contact_id uuid references public.dj_contacts(id) on delete set null,
  add column if not exists show_start time,
  add column if not exists show_end   time;

alter table public.dj_contacts
  add column if not exists cw_venue_id uuid references public.venues(id) on delete set null;

create or replace function public.dj_search_cw_venues(p_q text)
returns table (src text, id uuid, display_name text, city text, address text, email text, phone text,
               instagram text, website text, detail text)
language sql stable security definer set search_path = public as $$
  with q as (select btrim(coalesce(p_q, '')) s)
  select * from (
    select 'venue'::text as src, v.id, v.name as display_name, v.city, v.address, v.contact_email as email,
           v.contact_phone as phone, v.instagram, v.website, nullif(concat_ws(' · ', v.area, v.contact_name), '') as detail
      from public.venues v, q
     where v.deleted_at is null and length(q.s) >= 2
       and (v.name ilike '%' || q.s || '%' or v.address ilike '%' || q.s || '%')
    union all
    select 'actor'::text, a.id, a.display_name, null::text, null::text, a.email, a.phone, a.instagram, null::text,
           'Come With contact'
      from public.actors a, q
     where a.deleted_at is null and a.kind = 'org' and length(q.s) >= 2
       and (a.display_name ilike '%' || q.s || '%' or a.legal_name ilike '%' || q.s || '%')
       and not exists (select 1 from public.venues v2 where v2.actor_id = a.id and v2.deleted_at is null)
  ) r
  where public.dj_is_artist() and public.is_admin()
  order by (r.display_name ilike (select s from q) || '%') desc, r.display_name
  limit 12
$$;
revoke all on function public.dj_search_cw_venues(text) from public, anon;
grant execute on function public.dj_search_cw_venues(text) to authenticated;

notify pgrst, 'reload schema';

commit;
