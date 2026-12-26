-- One-off, asked for by Keith 2026-12-26: the people and venues Berky has worked with in Come With's records, copied into
-- Keith's OWN DJ-tool contacts (what importCw / importCwVenue do one at a time in the page). Safe to run again: it skips
-- anyone already there and only fills blanks. "Worked with" = on the lineup or host of an event Berky was on, plus the venue
-- contacts of those venues. Roles come from what they did at those events.
begin;
create temp table me on commit drop as
  select p.id uid, a.id aid from public.profiles p join public.actors a on a.user_id = p.id and a.deleted_at is null where p.is_owner;
create temp table ev on commit drop as
  select distinct e.id, e.venue_id, e.owner_actor_id from public.events e join public.event_participants ep on ep.event_id = e.id
   where ep.actor_id = (select aid from me) and e.deleted_at is null;

-- venues and companies already there: link them to Come With's record, fill blanks
update public.dj_contacts c set cw_venue_id = coalesce(c.cw_venue_id, v.id), address = coalesce(c.address, v.address), city = coalesce(c.city, v.city),
       website = coalesce(c.website, v.website), instagram = coalesce(c.instagram, v.instagram), venue_type = coalesce(c.venue_type, v.venue_type)
  from public.venues v where c.owner_user_id = (select uid from me) and c.deleted_at is null and c.kind = 'venue'
   and v.id in (select venue_id from ev) and v.deleted_at is null and public.normalize_venue_name(v.name) = public.normalize_venue_name(c.display_name);
update public.dj_contacts c set cw_actor_id = a.id, instagram = coalesce(c.instagram, a.instagram), website = coalesce(c.website, a.website), phone = coalesce(c.phone, a.phone)
  from public.actors a where c.owner_user_id = (select uid from me) and c.deleted_at is null and c.cw_actor_id is null and a.kind = 'org' and a.deleted_at is null
   and lower(a.display_name) = lower(c.display_name)
   and a.id in (select actor_id from public.event_participants where event_id in (select id from ev) union select owner_actor_id from ev);

-- people (and the one company) not there yet
insert into public.dj_contacts (owner_user_id, kind, display_name, email, phone, instagram, website, roles, notes, cw_actor_id, org_id, contact_function)
select (select uid from me), case when a.kind = 'org' then 'company' else 'person' end, a.display_name, lower(nullif(btrim(a.email), '')), a.phone, a.instagram, a.website,
       coalesce((select array_agg(distinct r) from (
          select case when a.kind = 'org' then 'vendor' when ep.role in ('dj', 'performer', 'dancer', 'artist') then 'artist' when ep.role = 'photographer' then 'photographer'
                      when ep.role = 'crew' then 'crew' when ep.role = 'host' then 'promoter' when ep.role = 'vendor' then 'crew' end r
            from public.event_participants ep where ep.actor_id = a.id and ep.event_id in (select id from ev)
          union select 'venue_staff' where vc.function is not null and not exists (select 1 from public.event_participants x where x.actor_id = a.id and x.event_id in (select id from ev))) q where r is not null), '{}'),
       'From Come With''s contacts.', a.id,
       case when a.kind = 'person' then coalesce(o.id, case when not exists (select 1 from public.event_participants x where x.actor_id = a.id and x.event_id in (select id from ev)) then vd.id end) end,
       case when a.kind = 'person' and o.id is null and vd.id is not null and not exists (select 1 from public.event_participants x where x.actor_id = a.id and x.event_id in (select id from ev)) then vc.function end
  from public.actors a
  left join public.dj_contacts o on o.owner_user_id = (select uid from me) and o.deleted_at is null and o.kind <> 'person' and lower(o.display_name) = (select lower(g.display_name) from public.actors g where g.id = a.org_id)
  left join lateral (select x.venue_id, x.function from public.venue_contacts x where x.actor_id = a.id and x.venue_id in (select venue_id from ev) order by x.is_primary desc, x.created_at limit 1) vc on true
  left join public.dj_contacts vd on vd.owner_user_id = (select uid from me) and vd.deleted_at is null and vd.kind = 'venue' and vd.cw_venue_id = vc.venue_id
 where a.deleted_at is null and a.id <> (select aid from me)
   and a.id in (select actor_id from public.event_participants where event_id in (select id from ev) union select owner_actor_id from ev union select actor_id from public.venue_contacts where venue_id in (select venue_id from ev))
   and not exists (select 1 from public.dj_contacts c where c.owner_user_id = (select uid from me) and c.deleted_at is null and (c.cw_actor_id = a.id or lower(c.display_name) = lower(a.display_name) or (a.email is not null and lower(c.email) = lower(a.email) and (c.kind = 'person') = (a.kind = 'person'))));

-- venue contacts who do not simply work there: the link
insert into public.dj_venue_contacts (owner_user_id, venue_contact_id, contact_id, contact_function)
select distinct on (v.id, c.id) (select uid from me), v.id, c.id, vc.function from public.venue_contacts vc
  join public.dj_contacts c on c.cw_actor_id = vc.actor_id and c.owner_user_id = (select uid from me) and c.deleted_at is null and c.kind <> 'venue'
  join public.dj_contacts v on v.cw_venue_id = vc.venue_id and v.owner_user_id = (select uid from me) and v.deleted_at is null and v.kind = 'venue'
 where c.org_id is distinct from v.id order by v.id, c.id, vc.is_primary desc
on conflict (venue_contact_id, contact_id) do nothing;

-- Debbie was saved as a "promoter" because the box was ticked by default; Keith: vendor coordinator at Lost Lands
update public.dj_contacts set contact_function = 'vendors', roles = '{venue_staff}'
 where owner_user_id = (select uid from me) and deleted_at is null and display_name = 'Debbie' and company = 'Lost Lands' and roles = '{promoter}';

select c.kind, c.display_name, c.company, c.contact_function fn, c.roles, (c.email is not null) em, c.cw_venue_id is not null cwv, c.cw_actor_id is not null cwa, c.address is not null addr,
       (select string_agg(v.display_name || '/' || coalesce(l.contact_function, ''), ', ') from public.dj_venue_contacts l join public.dj_contacts v on v.id = l.venue_contact_id where l.contact_id = c.id) links
  from public.dj_contacts c where c.owner_user_id = (select uid from me) and c.deleted_at is null order by 1, 2;
commit;
