-- 324_dj_music_accounts.sql
-- Keith, 2026-12-30: the radio search tool, free to the DJs of the collective. "Each person would have their own
-- individual account and their data is their own." "We should not be able to see anything from anyone's accounts."
--   dj_sets / dj_set_tracks / dj_watch   OWNER-only. No admin policy, on purpose. Never add one.
--   dj_listing_adds                      a show or artist a DJ adds. Theirs at once; everyone's once Keith approves.
--                                        This one row IS sent to us, and the form says so.
-- The listings and song scans are shared facts, read through dj_music_* functions (admins and artist logins only).
begin;

create function public.sc_link_key(p text) returns text language sql immutable set search_path = '' as $$
  select nullif(regexp_replace(rtrim(split_part(replace(replace(lower(btrim(p)), 'http://', 'https://'), '://www.', '://'), '?', 1), '/'), '\s', '', 'g'), '')
$$;

create table public.dj_sets (
  id uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references auth.users(id) on delete cascade,
  name text not null check (char_length(btrim(name)) between 1 and 120),
  play_date date,
  notes text check (char_length(notes) <= 4000),
  done boolean not null default false,
  created_at timestamptz not null default now(), updated_at timestamptz not null default now()
);
create index on public.dj_sets (owner_user_id);
create table public.dj_set_tracks (
  id uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references auth.users(id) on delete cascade,
  set_id uuid not null references public.dj_sets(id) on delete cascade,
  sc_track_id text not null, title text, artist_name text, permalink_url text, artwork_url text, duration_ms int,
  show_date date, show_venue text, show_url text,
  note text check (char_length(note) <= 1000),
  passed boolean not null default false,
  sort int not null default 0,
  created_at timestamptz not null default now(), updated_at timestamptz not null default now(),
  unique (set_id, sc_track_id)
);
create index on public.dj_set_tracks (owner_user_id);
create table public.dj_watch (
  id uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references auth.users(id) on delete cascade,
  name text not null check (char_length(btrim(name)) between 1 and 120),
  created_at timestamptz not null default now(), updated_at timestamptz not null default now()
);
create unique index dj_watch_one on public.dj_watch (owner_user_id, lower(btrim(name)));

do $$ declare t text; begin
  foreach t in array array['dj_sets', 'dj_set_tracks', 'dj_watch'] loop
    execute format('alter table public.%I enable row level security', t);
    execute format('revoke all on public.%I from anon', t);
    execute format('create trigger %I before insert or update on public.%I for each row execute function public.dj_owner_stamp()', t || '_stamp', t);
  end loop;
end $$;
create policy dj_sets_owner on public.dj_sets for all to authenticated using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist());
create policy dj_watch_owner on public.dj_watch for all to authenticated using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist());
create policy dj_set_tracks_owner on public.dj_set_tracks for all to authenticated using (owner_user_id = auth.uid())
  with check (owner_user_id = auth.uid() and public.dj_is_artist() and exists (select 1 from public.dj_sets s where s.id = set_id and s.owner_user_id = auth.uid()));

-- ── what a DJ adds ───────────────────────────────────────────────────────────
create table public.dj_listing_adds (
  id uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references auth.users(id) on delete cascade,
  kind text not null check (kind in ('show', 'artist')),
  artists text[] not null check (cardinality(artists) between 1 and 20),
  event_date date, venue_name text, title text, url text, soundcloud text, note text,
  status text not null default 'pending' check (status in ('pending', 'approved', 'declined')),
  decided_by uuid references auth.users(id) on delete set null, decided_at timestamptz, decision_note text,
  listing_id text,
  created_at timestamptz not null default now(),
  check (kind = 'artist' or (event_date is not null and btrim(coalesce(venue_name, '')) <> ''))
);
create index on public.dj_listing_adds (owner_user_id);
create index on public.dj_listing_adds (status) where status = 'pending';
alter table public.dj_listing_adds enable row level security;
revoke all on public.dj_listing_adds from anon, authenticated;
grant select on public.dj_listing_adds to authenticated;
create policy dj_listing_adds_read on public.dj_listing_adds for select to authenticated using (owner_user_id = auth.uid() or public.is_master_admin());

-- One open bell for everything waiting. Never fails the write that called it.
create function public.dj_listing_bell(p_from uuid) returns void language plpgsql security definer set search_path = public as $$
declare n int; t text;
begin
  delete from notifications where kind = 'listing_approval' and status <> 'done';
  select count(*), left(string_agg(array_to_string(artists, ', ') || coalesce(' at ' || venue_name, ''), ' · ' order by created_at desc), 200) into n, t
    from dj_listing_adds where status = 'pending';
  if n = 0 then return; end if;
  insert into notifications (user_id, from_user_id, kind, title, body, subject_type)
  select id, p_from, 'listing_approval', case when n = 1 then 'A DJ added a listing to approve' else n || ' DJ listings to approve' end, t, 'radio'
    from profiles where role = 'master_admin' and deleted_at is null;
exception when others then raise warning 'listing bell failed: %', sqlerrm;
end $$;

-- Add a show or an artist. Returns {id}, or {duplicate: "..."} when it is already listed (p.force = true adds it anyway).
create function public.dj_add_listing(p jsonb) returns jsonb language plpgsql security definer set search_path = public as $$
declare
  k text := p->>'kind'; names text[]; d date; v text := left(nullif(btrim(p->>'venue_name'), ''), 160);
  u text := nullif(btrim(p->>'url'), ''); sc text := sc_link_key(p->>'soundcloud'); today date := (now() at time zone 'America/New_York')::date;
  hit text; v_id uuid;
begin
  if not dj_is_artist() then raise exception 'Artist accounts only'; end if;
  if k is null or k not in ('show', 'artist') then raise exception 'Show or artist?'; end if;
  select array_agg(x order by o) into names from (
    select left(btrim(a), 120) x, min(o) o from jsonb_array_elements_text(coalesce(p->'artists', '[]'::jsonb)) with ordinality z(a, o) where btrim(a) <> '' group by 1) q;
  if names is null then raise exception 'Add at least one artist name'; end if;
  if cardinality(names) > 20 then raise exception 'Up to 20 artists per show'; end if;
  if u is not null and (u !~* '^https?://[^\s"<>]+$' or length(u) > 500) then raise exception 'The ticket link should start with https://'; end if;
  if sc is not null then
    if sc !~ '^https://soundcloud\.com/[a-z0-9_-]+$' then raise exception 'Use the artist''s SoundCloud profile link, like https://soundcloud.com/their-name'; end if;
    if cardinality(names) > 1 then raise exception 'A SoundCloud link goes with one artist. Add each artist on their own'; end if;
  end if;
  if k = 'show' then
    begin d := (p->>'event_date')::date; exception when others then raise exception 'Check the date'; end;
    if d is null or v is null then raise exception 'A show needs a date and a venue'; end if;
    if d < today or d > today + 730 then raise exception 'Pick a date from today on'; end if;
  end if;
  if (select count(*) from dj_listing_adds where owner_user_id = auth.uid() and created_at > now() - interval '1 day') >= 40 then
    raise exception 'That is 40 today. Try again tomorrow'; end if;
  if not coalesce((p->>'force')::boolean, false) then
    if k = 'show' then
      select string_agg(distinct (l->>'name') || ' at ' || coalesce(e.venue_name, 'a venue') || ' on ' || to_char(e.event_date, 'Mon FMDD'), ', ') into hit
        from ra_events e, jsonb_array_elements(case when jsonb_typeof(e.lineup) = 'array' then e.lineup else '[]'::jsonb end) l
       where e.event_date = d and exists (select 1 from unnest(names) n where coalesce(normalize_venue_name(n), lower(n)) = coalesce(normalize_venue_name(l->>'name'), lower(l->>'name')));
    else
      select string_agg(distinct a.name, ', ') into hit from ra_artists a
       where a.soundcloud is not null and exists (select 1 from unnest(names) n where coalesce(normalize_venue_name(n), lower(n)) = coalesce(normalize_venue_name(a.name), lower(a.name)));
    end if;
    if hit is null then
      select string_agg(array_to_string(m.artists, ', '), '; ') into hit from dj_listing_adds m
       where m.owner_user_id = auth.uid() and m.status = 'pending' and m.kind = k and m.event_date is not distinct from d and lower(m.artists::text)::text[] && lower(names::text)::text[];
    end if;
    if hit is not null then return jsonb_build_object('duplicate', hit); end if;
  end if;
  insert into dj_listing_adds (owner_user_id, kind, artists, event_date, venue_name, title, url, soundcloud, note)
  values (auth.uid(), k, names, d, case when k = 'show' then v end, left(nullif(btrim(p->>'title'), ''), 200), u, sc, left(nullif(btrim(p->>'note'), ''), 1000))
  returning id into v_id;
  perform dj_listing_bell(auth.uid());
  return jsonb_build_object('id', v_id);
end $$;

create function public.dj_remove_listing(p_id uuid) returns void language plpgsql security definer set search_path = public as $$
begin
  delete from dj_listing_adds where id = p_id and owner_user_id = auth.uid() and status <> 'approved';
  if not found then raise exception 'That one is already approved, or gone'; end if;
  perform dj_listing_bell(auth.uid());
end $$;

-- Keith's side. Approving a show writes a source = 'manual' listing, which no nightly pull ever deletes.
create function public.decide_listing(p_id uuid, p_approve boolean, p_note text default null) returns void
language plpgsql security definer set search_path = public as $$
declare a dj_listing_adds; n text; v_lid text; today date := (now() at time zone 'America/New_York')::date;
begin
  if not is_master_admin() then raise exception 'Only a master admin can approve listings' using errcode = '42501'; end if;
  if p_approve is null then raise exception 'Approve or decline?'; end if;
  select * into a from dj_listing_adds where id = p_id and status = 'pending' for update;
  if not found then raise exception 'Someone already decided on that one, or it was withdrawn'; end if;
  if p_approve then
    if a.kind = 'show' then
      v_lid := 'man:dj-' || a.id;
      insert into ra_events (ra_id, source, title, event_date, venue_name, is_ticketed, genres, content_url, lineup, fetched_at)
      values (v_lid, 'manual', coalesce(a.title, array_to_string(a.artists, ', ')), a.event_date, a.venue_name, a.url is not null, '{}', a.url,
              (select jsonb_agg(jsonb_build_object('name', x)) from unnest(a.artists) x), now());
    end if;
    foreach n in array a.artists loop
      if a.soundcloud is not null then
        update ra_artists set soundcloud = a.soundcloud where lower(btrim(name)) = lower(n) and soundcloud is null;
      end if;
      if not exists (select 1 from ra_artists where lower(btrim(name)) = lower(n)) then
        insert into ra_artists (ra_id, source, name, soundcloud, next_event_date, next_event_title, next_venue, next_event_url, genres, fetched_at)
        values ('man:dj-' || md5(lower(n)), 'manual', n, a.soundcloud, case when a.event_date >= today then a.event_date end, a.title, a.venue_name, a.url, '{}', now())
        on conflict (ra_id) do nothing;
      end if;
      v_lid := coalesce(v_lid, 'man:dj-' || md5(lower(n)));
    end loop;
  end if;
  update dj_listing_adds set status = case when p_approve then 'approved' else 'declined' end, decided_by = auth.uid(), decided_at = now(),
         decision_note = left(nullif(btrim(p_note), ''), 500), listing_id = v_lid where id = a.id;
  perform dj_listing_bell(auth.uid());
end $$;

-- ── what a DJ sees ───────────────────────────────────────────────────────────
-- Everyone on an upcoming bill in the window, with every show they play in it, their profile and how their music
-- measures. Built from the bills, never from ra_artists.next_event_date (§185). No song lists here: they load on open.
create function public.dj_music_pool(p_from date, p_weeks int) returns jsonb
language plpgsql stable security definer set search_path = public as $$
declare f date := greatest(coalesce(p_from, current_date), (now() at time zone 'America/New_York')::date); t date; me uuid := auth.uid(); out jsonb;
begin
  if not (dj_is_artist() or is_admin()) then raise exception 'Artist accounts only' using errcode = '42501'; end if;
  t := f + 7 * least(greatest(coalesce(p_weeks, 4), 1), 12);
  with bill as (
    select lower(btrim(l->>'name')) k, btrim(l->>'name') nm, e.event_date d, e.venue_name v, e.venue_id vid, e.content_url u, e.genres g, e.attending att, coalesce(e.is_pick, false) pick,
           coalesce(l->>'via', '') = 'title' ttl, false mine
      from ra_events e, jsonb_array_elements(case when jsonb_typeof(e.lineup) = 'array' then e.lineup else '[]'::jsonb end) l
     where e.event_date between f and t and btrim(coalesce(l->>'name', '')) <> ''
    union all
    select lower(x), x, m.event_date, m.venue_name, resolve_venue_name(m.venue_name), m.url, '{}'::text[], null, false, false, true
      from dj_listing_adds m, unnest(m.artists) x
     where m.owner_user_id = me and m.status = 'pending' and m.kind = 'show' and m.event_date between f and t
  ), shows as (
    select k, min(nm) nm, jsonb_agg(distinct jsonb_strip_nulls(jsonb_build_object('d', d, 'v', v, 'vid', vid, 'u', u, 't', nullif(ttl, false), 'm', nullif(mine, false)))) s,
           max(att) att, bool_or(pick) pick, bool_or(mine) mine
      from bill group by k
  ), gen as (
    select k, array_agg(distinct x) g from (select k, unnest(g) x from bill) z where x !~* '^(dj|party)$' group by k
  ), extra as (   -- added by hand with no show yet: the DJ's own at once, everyone's once approved
    select lower(x) k, min(x) nm, bool_or(m.status = 'pending') mine from dj_listing_adds m, unnest(m.artists) x
     where m.kind = 'artist' and (m.status = 'approved' or (m.owner_user_id = me and m.status = 'pending')) group by 1
  ), pool as (
    select k, nm, s, att, pick, mine from shows
    union all select e.k, e.nm, '[]'::jsonb, null, false, e.mine from extra e where not exists (select 1 from shows where shows.k = e.k)
  ), mylink as (
    select lower(m.artists[1]) k, max(m.soundcloud) sc from dj_listing_adds m where m.owner_user_id = me and m.status = 'pending' and m.soundcloud is not null group by 1
  ), prof as (
    select distinct on (lower(btrim(a.name))) lower(btrim(a.name)) k, a.name, a.soundcloud, a.instagram, a.city, a.genres
      from ra_artists a where lower(btrim(a.name)) in (select k from pool)
     order by lower(btrim(a.name)), (a.soundcloud is not null) desc, (a.source = 'ra') desc, a.fetched_at desc
  ), raf as (
    select lower(btrim(name)) k, max(follower_count) n from ra_artists where source = 'ra' and follower_count is not null group by 1
  )
  select coalesce(jsonb_agg(jsonb_strip_nulls(jsonb_build_object(
      'n', coalesce(pr.name, p.nm), 's', p.s, 'mine', nullif(p.mine, false),
      'sc', coalesce(sc_link_key(pr.soundcloud), ml.sc), 'ig', pr.instagram, 'city', coalesce(pr.city, c.city),
      'g', to_jsonb(coalesce(gen.g, (select array_agg(x) from unnest(pr.genres) x where x !~* '^(dj|party)$'))),
      'att', p.att, 'pick', nullif(p.pick, false), 'raf', raf.n,
      'ok', c.ok, 'pro', c.is_producer, 'cnt', c.song_count, 'fol', c.followers, 'top', case when c.top_title is not null then c.top_plays end, 'new', c.latest_song_at::date))), '[]'::jsonb)
    into out
    from pool p left join prof pr on pr.k = p.k left join mylink ml on ml.k = p.k left join gen on gen.k = p.k left join raf on raf.k = p.k
    left join sc_artist_cache c on c.soundcloud = coalesce(sc_link_key(pr.soundcloud), ml.sc);
  return jsonb_build_object('from', f, 'to', t, 'artists', out);
end $$;

-- Song lists for the artists just opened. DJ sets (over 15 minutes) are cut at read time, as everywhere else.
create function public.dj_music_songs(p_keys text[]) returns jsonb
language plpgsql stable security definer set search_path = public as $$
begin
  if not (dj_is_artist() or is_admin()) then raise exception 'Artist accounts only' using errcode = '42501'; end if;
  return (select coalesce(jsonb_object_agg(c.soundcloud, (
      select coalesce(jsonb_agg(jsonb_build_object('id', x->>'sc_track_id', 't', x->>'title', 'u', x->>'permalink_url', 'ms', (x->>'duration_ms')::bigint, 'p', x->'playback_count', 'at', left(x->>'created_at', 10), 'art', x->>'artwork_url')), '[]'::jsonb)
        from jsonb_array_elements(case when jsonb_typeof(c.songs) = 'array' then c.songs else '[]'::jsonb end) x where coalesce((x->>'duration_ms')::bigint, 0) <= 900000)), '{}'::jsonb)
    from sc_artist_cache c where c.soundcloud = any (p_keys[1:30]));
end $$;

revoke all on function public.sc_link_key(text), public.dj_listing_bell(uuid), public.dj_add_listing(jsonb), public.dj_remove_listing(uuid),
  public.decide_listing(uuid, boolean, text), public.dj_music_pool(date, int), public.dj_music_songs(text[]) from public, anon;
revoke all on function public.dj_listing_bell(uuid) from authenticated;
grant execute on function public.sc_link_key(text), public.dj_add_listing(jsonb), public.dj_remove_listing(uuid),
  public.decide_listing(uuid, boolean, text), public.dj_music_pool(date, int), public.dj_music_songs(text[]) to authenticated, service_role;
commit;
