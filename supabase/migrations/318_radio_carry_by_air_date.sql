-- 318: "next show" means the next one to AIR (Keith, 2026-12-29), so radio_carry_passed
-- picks it by drop_date. Show numbers are given at creation and can drift out of air order;
-- they only decide when a date is missing or tied. Otherwise the same as 317.
begin;

create or replace function public.radio_carry_passed(p_from uuid)
returns jsonb
language plpgsql
security definer
set search_path to 'public'
as $function$
declare v_from int; v_from_d date; v_to uuid; v_to_no int; v_pos int; v_n int := 0; v_now timestamptz := now(); c record;
begin
  select station_no, drop_date into v_from, v_from_d from sc_playlists where id = p_from;
  if v_from is null then return jsonb_build_object('carried', 0); end if;

  select id, station_no into v_to, v_to_no
    from sc_playlists
   where case when drop_date is not null and v_from_d is not null
              then (drop_date, station_no) > (v_from_d, v_from) else station_no > v_from end
     and status in ('planned', 'building')
     and not coalesce(published, false) and scheduled_go_live is null
   order by drop_date nulls last, station_no limit 1;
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

commit;
