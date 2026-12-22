-- 296_dj_venue_directory.sql
-- Keith, 2026-12-21: "All publicly available venue information can be made available as auto populate 'add contacts'
-- for DJs." Until now only an admin-artist could pull a venue from Come With's list (dj_search_cw_venues, 275).
--
-- * dj_public_venues() is the door for EVERY artist: name, address, city, public phone, website, Instagram, capacity
--   and RA page. It NEVER returns contact_name / contact_email / contact_phone / notes - those are Come With's own.
-- * Public = it is on the public listings (source 'scene', or it has an RA id) or a person marked it public_listing.
--   A room added by hand for a private client stays out until someone says otherwise. TBA / "Secret location" rows
--   are placeholders, not venues.
-- * public_phone / address / website / capacity are filled from what RA publishes by scripts/enrich_venues_public.py.
-- * The names form matches a whole import at once through resolve_venue_name(): exact or a ruled alias, never fuzzy (208).
begin;

alter table public.venues
  add column public_phone text,
  add column is_closed boolean not null default false,
  add column public_listing boolean not null default false;
alter table public.dj_contacts add column address text check (char_length(address) <= 300);

update public.venues set public_listing = true
 where deleted_at is null and source = 'crm'
   and name in ('Acoustik Garden Lounge', 'Amityville Music Hall', 'Elements Festival', 'Marquee Skydeck at Edge Hudson Yards');

create function public.dj_public_venues(p_q text default null, p_names text[] default null)
returns table (asked text, id uuid, display_name text, address text, city text, phone text, website text, instagram text,
               capacity int, ra_url text, is_closed boolean)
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
         v.public_phone, v.website, v.instagram, v.capacity, v.ra_url, v.is_closed
    from hit h join public.venues v on v.id = h.vid
   where public.dj_is_artist() and v.deleted_at is null and v.name !~* '^\s*(tba|secret)\y'
     and (v.source = 'scene' or v.ra_id is not null or v.public_listing)
$$;
revoke all on function public.dj_public_venues(text, text[]) from public, anon;
grant execute on function public.dj_public_venues(text, text[]) to authenticated;

notify pgrst, 'reload schema';

commit;
