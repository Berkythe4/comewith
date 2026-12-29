-- =============================================================================
-- 317_radio_carry_to_next_episode.sql
-- Passed songs go to the NEXT episode, not the newest one (Keith, 2026-12-29).
--
-- The carry-over ran only when a new 'building' row was created, and that row always
-- takes max(station_no)+1. Once 14-16 were planned ahead, everything passed on shows
-- 11-13 landed in SHOW 17 (108 songs), and shows 14 and 15 carried nothing at all
-- because a building row already existed.
--
-- radio_carry_passed(p_from) moves the songs passed on ONE show, when that show is
-- scheduled or goes live, into the lowest-numbered later show that is still open.
-- A show already scheduled or being finished (testing) is skipped: everything in a
-- station is published at go-live, so adding songs to it would publish them.
-- carried_to is still set once, so a song cut again does not come back forever.
--
-- Data: the 34+ songs Keith added by hand to SHOW 17 move to SHOW 16; the 108 carried
-- songs leave SHOW 17. They stay in sc_song_log as passed, with carried_to set.
-- =============================================================================
begin;

create or replace function public.radio_carry_passed(p_from uuid)
returns jsonb
language plpgsql
security definer
set search_path to 'public'
as $function$
declare v_from int; v_to uuid; v_to_no int; v_pos int; v_n int := 0; v_now timestamptz := now(); c record;
begin
  select station_no into v_from from sc_playlists where id = p_from;
  if v_from is null then return jsonb_build_object('carried', 0); end if;

  select id, station_no into v_to, v_to_no
    from sc_playlists
   where station_no > v_from and status in ('planned', 'building')
     and not coalesce(published, false) and scheduled_go_live is null
   order by station_no limit 1;
  if v_to is null then return jsonb_build_object('carried', 0); end if;

  select coalesce(max(sort), 0) into v_pos from sc_playlist_tracks where playlist_id = v_to;
  for c in
    select sc_track_id, title, artist_name, permalink_url, artwork_url, duration_ms
      from sc_song_log
     where passed_playlist_id = p_from and passed_at is not null
       and played_at is null and carried_to is null
     order by passed_at
  loop
    v_pos := v_pos + 10;
    insert into sc_playlist_tracks (playlist_id, sc_track_id, title, artist_name, permalink_url,
                                    artwork_url, duration_ms, sort, carried_from)
    values (v_to, c.sc_track_id, c.title, c.artist_name, c.permalink_url,
            c.artwork_url, c.duration_ms, v_pos, v_from)
    on conflict (playlist_id, sc_track_id) do nothing;
    if found then v_n := v_n + 1; end if;
    update sc_song_log set carried_to = v_to, updated_at = v_now where sc_track_id = c.sc_track_id;
  end loop;
  return jsonb_build_object('id', v_to, 'station_no', v_to_no, 'carried', v_n);
end;
$function$;
revoke all on function public.radio_carry_passed(uuid) from public, anon, authenticated;
grant execute on function public.radio_carry_passed(uuid) to service_role;

-- Opening a station no longer fills it.
create or replace function public.radio_open_next_station()
returns uuid
language plpgsql
security definer
set search_path to 'public'
as $function$
declare v_id uuid; v_no int;
begin
  select id into v_id from sc_playlists where status = 'building' order by station_no desc limit 1;
  if found then return v_id; end if;
  select coalesce(max(station_no), 0) + 1 into v_no from sc_playlists;
  insert into sc_playlists (name, station_no) values ('Weekly station', v_no) returning id into v_id;
  return v_id;
end;
$function$;

CREATE OR REPLACE FUNCTION public.radio_publish_station(p_id uuid)
 RETURNS text
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
declare v_pl record; v_slug text; v_now timestamptz := now();
begin
  select * into v_pl from sc_playlists where id = p_id;
  if not found then return null; end if;
  if v_pl.status = 'live' or v_pl.published then return v_pl.slug; end if;
  if not exists (select 1 from sc_playlist_tracks where playlist_id = p_id) then return null; end if;

  v_slug := nullif(btrim(v_pl.slug), '');
  if v_slug is null then
    v_slug := left(regexp_replace(regexp_replace(lower(coalesce(v_pl.name,'station')), '[^a-z0-9]+','-','g'),
                                  '(^-+|-+$)','','g'), 50) || '-ep' || coalesce(v_pl.station_no,0);
  end if;
  if exists (select 1 from sc_playlists where slug = v_slug and id <> p_id) then
    v_slug := v_slug || '-' || substr(md5(p_id::text),1,4);
  end if;

  update sc_playlists
     set slug = v_slug, published = true, status = 'live',
         published_at = coalesce(published_at, v_now), scheduled_go_live = null, updated_at = v_now
   where id = p_id;

  insert into sc_song_log (sc_track_id, title, artist_name, permalink_url, artwork_url,
                           duration_ms, played_playlist_id, played_station_no, played_at, updated_at)
  select t.sc_track_id, t.title, t.artist_name, t.permalink_url, t.artwork_url,
         t.duration_ms, p_id, v_pl.station_no, v_now, v_now
    from sc_playlist_tracks t where t.playlist_id = p_id
  on conflict (sc_track_id) do update
     set played_playlist_id = excluded.played_playlist_id, played_station_no = excluded.played_station_no,
         played_at = excluded.played_at, updated_at = excluded.updated_at;

  perform public.radio_open_next_station();   -- no-op if scheduling already opened it
  perform public.radio_carry_passed(p_id);    -- 317: this show's passed songs -> the next open show

  begin
    -- 289: ONE calendar item per episode. The planned IG release item for this
    -- episode becomes the co-owned item (YouTube/SC = Keith, IG = Janelle) and is
    -- told the episode is live; only when none is planned is a card created.
    -- Same function as sc-connect's manual Go live - one copy of the rule.
    perform public.social_release_card(p_id, 'https://comewith.org/radio.html?s=' || v_slug,
                                       left(coalesce(v_pl.desc_sc,''), 1000));
  exception when others then null;
  end;

  return v_slug;
end;
$function$;

CREATE OR REPLACE FUNCTION public.radio_schedule_go_live(p_id uuid, p_when timestamp with time zone, p_slug text DEFAULT NULL::text)
 RETURNS jsonb
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
declare v_pl record; v_slug text; v_next uuid;
begin
  if not public.is_admin() then raise exception 'admin only'; end if;
  select * into v_pl from sc_playlists where id = p_id;
  if not found then raise exception 'station not found'; end if;
  if not exists (select 1 from sc_playlist_tracks where playlist_id = p_id) then
    raise exception 'this station has no tracks';
  end if;

  v_slug := coalesce(nullif(btrim(p_slug), ''), nullif(btrim(v_pl.slug), ''),
    left(regexp_replace(regexp_replace(lower(coalesce(v_pl.name,'station')), '[^a-z0-9]+','-','g'),
                        '(^-+|-+$)','','g'), 50) || '-ep' || coalesce(v_pl.station_no,0));
  if exists (select 1 from sc_playlists where slug = v_slug and id <> p_id) then
    v_slug := v_slug || '-' || substr(md5(p_id::text),1,4);
  end if;

  update sc_playlists
     set slug = v_slug, scheduled_go_live = p_when,
         status = case when status = 'building' then 'testing' else status end,
         updated_at = now()
   where id = p_id;

  v_next := public.radio_open_next_station();     -- start next week now
  perform public.radio_carry_passed(p_id);        -- 317: this show's passed songs -> the next open show
  return jsonb_build_object('slug', v_slug, 'next_station', v_next, 'scheduled_go_live', p_when);
end;
$function$;

do $$
declare v16 uuid; v17 uuid; n_move int; n_del int;
begin
  select id into v16 from sc_playlists where station_no = 16 and status = 'planned';
  select id into v17 from sc_playlists where station_no = 17 and status = 'building';
  if v16 is null or v17 is null then raise exception '317: show 16 or 17 is not in the expected state'; end if;

  update sc_playlist_tracks set playlist_id = v16
   where playlist_id = v17 and carried_from is null and added_by is not null;
  get diagnostics n_move = row_count;
  if n_move < 34 then raise exception '317: expected at least 34 songs to move, got %', n_move; end if;

  delete from sc_playlist_tracks where playlist_id = v17 and carried_from in (11, 12, 13);
  get diagnostics n_del = row_count;
  if n_del <> 108 then raise exception '317: expected 108 carried songs, got %', n_del; end if;
end $$;

commit;
