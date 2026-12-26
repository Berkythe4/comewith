-- 311_event_stages_own_notes.sql
-- Keith, 2026-12-26: "make the back end have the stage options in our backend so everything matches" and "people should be
-- able to see notes they enter and the results."
--
-- 1. events.venue_room: which stage of the venue an event is on. Same idea, spelling rule and label as the DJ tool
--    (venue_room_key / dj_venue_label), so "Elsewhere Chatroom" reads the same on both sides and on the public pages.
--    * The team types a stage we don't have yet -> it is saved on the venue (the team needs no approval; artists do, 310).
--    * Moving an event to another venue clears its stage, unless the new venue has one by that name.
--    * A lineup booking gets the stage; later changes follow while the artist's booking still holds our last value (283's rule).
-- 2. Notes: an artist's Notes tab lists every DJ tool note under their login, whoever logged it, with replies and results.
-- Function and view bodies are the live ones with only these changes. Additive: venue_room is null everywhere today,
-- so every label and page reads exactly as before.
begin;

alter table public.events add column venue_room text check (char_length(venue_room) <= 80);

create or replace function public.event_room_guard()
returns trigger language plpgsql security definer set search_path = public as $$
declare list text[]; hit text;
begin
  new.venue_room := nullif(left(btrim(coalesce(new.venue_room, '')), 80), '');
  if new.venue_room is null then return new; end if;
  if new.venue_id is null or public.venue_room_key(new.venue_room) = '' then new.venue_room := null; return new; end if;
  select rooms into list from public.venues where id = new.venue_id for update;
  select x into hit from unnest(list) x where public.venue_room_key(x) = public.venue_room_key(new.venue_room) limit 1;
  if hit is not null then new.venue_room := hit;
  elsif tg_op = 'UPDATE' and new.venue_id is distinct from old.venue_id and new.venue_room is not distinct from old.venue_room then new.venue_room := null;
  elsif cardinality(list) >= 40 then raise exception 'That venue already has 40 stages';
  else update public.venues set rooms = rooms || new.venue_room where id = new.venue_id; end if;
  return new;
end $$;
revoke all on function public.event_room_guard() from public, anon, authenticated;
create trigger events_room_guard before insert or update of venue_id, venue_room on public.events
  for each row execute function public.event_room_guard();

CREATE OR REPLACE FUNCTION public.dj_lineup_create(p_ep uuid)
 RETURNS uuid
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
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
  insert into public.dj_bookings (owner_user_id, status, event_date, set_start, set_end, event_name, venue_name, venue_room, city,
                                  promoter_company, fee, notes, source, external_ref, come_with_event_id, engagement)
  values (uid, case when ev.status = 'completed' then 'played' else 'confirmed' end, ev.event_date,
          (ep.set_start at time zone 'America/New_York')::time, (ep.set_end at time zone 'America/New_York')::time,
          ev.name, public.dj_venue_label(vn.name, ev.venue_room), ev.venue_room, vn.city, 'Come With', ep.fee, 'Added from Come With''s lineup.', 'import', 'cw:' || ev.id, ev.id,
          public.dj_engagement_for_role(ep.role))
  returning id into new_id;
  perform set_config('dj.cw_sync', '', true);
  return new_id;
end $function$;

CREATE OR REPLACE FUNCTION public.dj_event_sync()
 RETURNS trigger
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
declare ov record; nv record;
begin
  begin
    select name, city into ov from public.venues where id = old.venue_id;
    select name, city into nv from public.venues where id = new.venue_id;
    perform set_config('dj.cw_sync', 'on', true);
    update public.dj_bookings b set
      event_name = case when b.event_name is not distinct from old.name then new.name else b.event_name end,
      event_date = case when b.event_date is not distinct from old.event_date and new.event_date is not null then new.event_date else b.event_date end,
      venue_name = case when b.venue_contact_id is null and b.venue_name is not distinct from public.dj_venue_label(ov.name, old.venue_room) then public.dj_venue_label(nv.name, new.venue_room) else b.venue_name end,
      venue_room = case when b.venue_contact_id is null and b.venue_name is not distinct from public.dj_venue_label(ov.name, old.venue_room) then new.venue_room else b.venue_room end,
      city       = case when b.city is not distinct from ov.city then coalesce(nv.city, b.city) else b.city end,
      status     = case when new.status = 'completed' and b.status = 'confirmed' then 'played' else b.status end
    where b.come_with_event_id = new.id and b.deleted_at is null;
    -- a booking the artist linked to this same venue: its stage follows ours while it still holds our last value
    if new.venue_room is distinct from old.venue_room and new.venue_id is not null then
      update public.dj_contacts c set rooms = c.rooms || new.venue_room
       where new.venue_room is not null and c.cw_venue_id = new.venue_id and c.deleted_at is null and cardinality(c.rooms) < 40
         and not exists (select 1 from unnest(c.rooms) x where public.venue_room_key(x) = public.venue_room_key(new.venue_room))
         and exists (select 1 from public.dj_bookings b where b.venue_contact_id = c.id and b.come_with_event_id = new.id and b.deleted_at is null and b.venue_room is not distinct from old.venue_room);
      update public.dj_bookings b set venue_room = new.venue_room, venue_name = public.dj_venue_label(c.display_name, new.venue_room)
        from public.dj_contacts c
       where c.id = b.venue_contact_id and c.cw_venue_id = new.venue_id and b.come_with_event_id = new.id and b.deleted_at is null
         and b.venue_room is not distinct from old.venue_room;
    end if;
    perform set_config('dj.cw_sync', '', true);
  exception when others then
    perform set_config('dj.cw_sync', '', true);
    raise warning 'dj_event_sync skipped: %', sqlerrm;
  end;
  return null;
end $function$;

CREATE OR REPLACE FUNCTION public.dj_event_gigs()
 RETURNS TABLE(event_id uuid, event_name text, event_date date, venue_name text, role text, hidden boolean)
 LANGUAGE sql
 STABLE SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
  select e.id, e.name, e.event_date, public.dj_venue_label(v.name, e.venue_room), ep.role,
         exists (select 1 from public.artist_gig_hidden h where h.actor_id = a.id and h.event_id = e.id)
  from public.actors a
  join public.event_participants ep on ep.actor_id = a.id
  join public.events e on e.id = ep.event_id and e.deleted_at is null and (e.is_public or e.is_featured)
  left join public.venues v on v.id = e.venue_id
  where a.user_id = auth.uid() and a.deleted_at is null
  order by e.event_date desc;
$function$;

drop trigger events_dj_booking on public.events;
create trigger events_dj_booking after update of name, event_date, venue_id, venue_room, status on public.events
  for each row execute function public.dj_event_sync();

-- the public views call it, and a view runs its functions as the reader. It only joins two strings.
grant execute on function public.dj_venue_label(text, text) to anon;

create or replace view public.v_artist_gigs as
 SELECT ep.actor_id,
    e.id AS event_id,
    e.name AS event_name,
    e.event_date,
    public.dj_venue_label(v.name, e.venue_room) AS venue_name,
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
            WHEN 'radio'::text THEN 'radio'::text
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

create or replace view public.v_public_events as
 SELECT e.name,
    e.event_date,
    public.dj_venue_label(v.name, e.venue_room) AS venue_name,
    e.ticket_url,
    e.ticket_label,
    e.series,
    e.hero_image_path
   FROM (events e
     LEFT JOIN venues v ON ((v.id = e.venue_id)))
  WHERE ((e.is_public = true) AND (e.event_date >= CURRENT_DATE) AND (e.deleted_at IS NULL) AND (e.status <> 'cancelled'::text));

create or replace view public.v_public_recap as
 SELECT e.id,
    e.name,
    e.event_date,
    public.dj_venue_label(v.name, e.venue_room) AS venue_name,
    e.series,
    e.type,
    e.hero_image_path,
        CASE
            WHEN (COALESCE(jsonb_array_length(e.recap_videos), 0) = 0) THEN e.youtube_url
            ELSE ( SELECT (t.v ->> 'url'::text)
               FROM jsonb_array_elements(e.recap_videos) WITH ORDINALITY t(v, ord)
              WHERE (COALESCE(((t.v ->> 'is_public'::text))::boolean, true) AND ((t.v ->> 'url'::text) ~* '(youtube\.com|youtu\.be)'::text))
              ORDER BY t.ord
             LIMIT 1)
        END AS youtube_url,
    e.recap_blurb,
    COALESCE(( SELECT jsonb_agg(t.v ORDER BY t.ord) AS jsonb_agg
           FROM jsonb_array_elements(COALESCE(e.recap_videos, '[]'::jsonb)) WITH ORDINALITY t(v, ord)
          WHERE COALESCE(((t.v ->> 'is_public'::text))::boolean, true)), '[]'::jsonb) AS recap_videos
   FROM (events e
     LEFT JOIN venues v ON ((v.id = e.venue_id)))
  WHERE ((e.is_featured = true) AND (e.deleted_at IS NULL))
  ORDER BY e.event_date DESC;

CREATE OR REPLACE FUNCTION public.dj_my_notes()
 RETURNS jsonb
 LANGUAGE sql
 STABLE SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
  select coalesce(jsonb_agg(jsonb_build_object(
      'id', f.id, 'type', f.type, 'note', f.note, 'page', regexp_replace(coalesce(f.page, ''), '^DJ tool: ', ''), 'status', f.status,
      'created_at', f.created_at, 'first_response_at', f.first_response_at, 'resolved_at', f.resolved_at,
      'unread', coalesce(greatest(f.resolved_at, (select max(r.created_at) from feedback_replies r where r.note_id = f.id and r.by_team)) > f.author_seen_at, false),
      'replies', coalesce((select jsonb_agg(jsonb_build_object('by_team', r.by_team, 'body', r.body, 'at', r.created_at,
          'who', case when r.by_team then coalesce(split_part(p.full_name, ' ', 1), 'Come With') else 'You' end) order by r.created_at)
        from feedback_replies r left join profiles p on p.id = r.author_id where r.note_id = f.id), '[]'::jsonb)
    ) order by f.created_at desc), '[]'::jsonb)
  from feedback_log f where f.created_by = auth.uid() and (f.origin = 'user' or f.page like 'DJ tool: %') and dj_is_artist()
$function$;

CREATE OR REPLACE FUNCTION public.dj_notes_seen(p_id uuid)
 RETURNS void
 LANGUAGE sql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
  update feedback_log set author_seen_at = now() where id = p_id and created_by = auth.uid() and (origin = 'user' or page like 'DJ tool: %')
$function$;

CREATE OR REPLACE FUNCTION public.dj_note_save(p_id uuid, p_type text, p_note text, p_page text)
 RETURNS uuid
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
declare v_id uuid; v_who text;
begin
  if not dj_is_artist() then raise exception 'Artist accounts only'; end if;
  if char_length(btrim(coalesce(p_note, ''))) not between 1 and 4000 then raise exception 'Write a note (up to 4,000 characters)'; end if;
  if p_id is null then
    if (select count(*) from feedback_log where created_by = auth.uid() and origin = 'user' and created_at > now() - interval '1 day') >= 50 then
      raise exception 'That is 50 notes today - try again tomorrow'; end if;
    insert into feedback_log (created_by, type, note, page, origin, author_seen_at)
    values (auth.uid(), p_type, btrim(p_note), left('DJ tool: ' || coalesce(nullif(btrim(p_page), ''), 'General'), 120), 'user', now())
    returning id into v_id;
    select display_name into v_who from actors where user_id = auth.uid() and deleted_at is null limit 1;
    perform dj_note_bell(v_id, 'User note from ' || coalesce(v_who, 'an artist') || ' (' || p_type || ')', btrim(p_note));
  else
    update feedback_log set type = p_type, note = btrim(p_note), page = left('DJ tool: ' || coalesce(nullif(btrim(p_page), ''), 'General'), 120)
     where id = p_id and created_by = auth.uid() and (origin = 'user' or page like 'DJ tool: %') and first_response_at is null and status = 'open' returning id into v_id;
    if v_id is null then raise exception 'Come With has already answered this note - reply to it instead'; end if;
  end if;
  return v_id;
end $function$;

CREATE OR REPLACE FUNCTION public.dj_note_delete(p_id uuid)
 RETURNS void
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
begin
  delete from feedback_log where id = p_id and created_by = auth.uid() and (origin = 'user' or page like 'DJ tool: %') and first_response_at is null and status = 'open';
  if not found then raise exception 'Come With has already answered this note, so it stays on record'; end if;
end $function$;

CREATE OR REPLACE FUNCTION public.dj_note_reply(p_id uuid, p_body text)
 RETURNS void
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
declare v_who text;
begin
  perform 1 from feedback_log where id = p_id and created_by = auth.uid() and (origin = 'user' or page like 'DJ tool: %');
  if not found or not dj_is_artist() then raise exception 'Note not found'; end if;
  insert into feedback_replies (note_id, author_id, by_team, body) values (p_id, auth.uid(), false, btrim(p_body));
  update feedback_log set status = 'open' where id = p_id and status = 'done';
  update feedback_log set author_seen_at = now() where id = p_id;
  select display_name into v_who from actors where user_id = auth.uid() and deleted_at is null limit 1;
  perform dj_note_bell(p_id, coalesce(v_who, 'An artist') || ' replied on their note', btrim(p_body));
end $function$;

commit;
