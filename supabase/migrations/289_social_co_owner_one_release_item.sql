-- =============================================================================
-- 289_social_co_owner_one_release_item.sql
-- Keith, 2026-12-21: "keep YouTube and IG distinct because I own YT. Minimize
-- entries where possible, but I own all YT Shorts, and for posting an episode
-- there is a YT/SC post and an IG post, so if it's one item on the calendar we
-- are both owners."
--
-- ADDITIVE:
--   * social_posts.co_owner_id - the SECOND owner of a one-item, two-platform post.
--     For platform 'both': owner_id = the YouTube / SoundCloud side (Keith),
--     co_owner_id = the Instagram side (Janelle). Single-platform posts have one
--     owner (co_owner_id null). Backup taken first (backup.social_posts_289).
--   * Backfill:
--       - every 'both' post (the Premiere teasers): owner Keith, co-owner Janelle
--       - every YouTube post: owner Keith (already true for all 33; asserted)
--       - the posted "📻 Come With Radio SHOW n" cards are the YouTube/SC side of
--         past episodes, whose IG side is its own posted item: youtube / video /
--         Keith. History is NOT merged.
--       - the PLANNED "CWR EpN release" items (Ep11-16) become the one episode
--         item: platform both, owner Keith, co-owner Janelle, and are linked to
--         their station where it exists (SHOW 15/16/17 = Ep11/12/13).
--   * social_release_card(station, url, caption): Go live (scheduled SQL path AND
--     sc-connect's manual path) no longer adds a second "📻" card when the
--     episode's release item is planned: it folds into that item (both / Keith +
--     Janelle, link set, a note "live on YouTube / SoundCloud"). Only with no
--     planned item does it create one - as the same co-owned item, stage ready
--     (the YT/SC side is out; the IG side is Janelle's to post).
--   * radio_publish_station() calls it (LIVE definition, only that block changed).
-- =============================================================================
begin;

create table if not exists backup.social_posts_289 as select * from public.social_posts;
revoke all on backup.social_posts_289 from public, anon, authenticated;

alter table public.social_posts add column if not exists co_owner_id uuid
  references public.profiles(id) on delete set null;
alter table public.social_posts drop constraint if exists social_posts_co_owner_distinct;
alter table public.social_posts add constraint social_posts_co_owner_distinct
  check (co_owner_id is null or co_owner_id is distinct from owner_id);

do $$
declare keith uuid; janelle uuid; n int; bad int;
begin
  select id into keith from public.profiles where is_owner and deleted_at is null limit 1;
  select id into janelle from public.profiles where lower(email) = 'janelle@comewith.org' and deleted_at is null limit 1;
  if keith is null or janelle is null then raise exception 'Keith or Janelle profile not found'; end if;

  -- planned episode release items -> the one co-owned item, linked to its station
  update public.social_posts s
     set platform = 'both', owner_id = keith, co_owner_id = janelle,
         station_id = coalesce(s.station_id, (
           select p.id from public.sc_playlists p
            where p.name ~* ('\mEp' || substring(s.title from '(?i)^CWR Ep(\d+) release') || '$')
              and p.status <> 'archived'
            order by p.station_no desc limit 1))
   where s.deleted_at is null and s.stage <> 'posted' and s.title ~* '^CWR Ep\d+ release';
  get diagnostics n = row_count;
  raise notice 'release items made co-owned: %', n;

  update public.social_posts set owner_id = keith, co_owner_id = janelle
   where deleted_at is null and platform = 'both' and title !~* '^CWR Ep\d+ release';

  update public.social_posts set platform = 'youtube', format = 'video', owner_id = keith, co_owner_id = null
   where deleted_at is null and title like '📻 Come With Radio %';
  get diagnostics n = row_count;
  raise notice 'past episode cards -> youtube / Keith: %', n;

  select count(*) into bad from public.social_posts
   where deleted_at is null and platform = 'youtube' and owner_id is distinct from keith;
  if bad > 0 then raise exception '% YouTube posts are not Keith''s', bad; end if;
end $$;

-- One rule for the episode's calendar item, used by both Go live paths.
create or replace function public.social_release_card(p_station uuid, p_url text, p_caption text)
returns uuid language plpgsql security definer set search_path = public as $$
declare v_pl record; v_ep text; v_id uuid; keith uuid; janelle uuid; v_now timestamptz := now();
begin
  select * into v_pl from public.sc_playlists where id = p_station;
  if not found then return null; end if;
  select id into keith from public.profiles where is_owner and deleted_at is null limit 1;
  select id into janelle from public.profiles where lower(email) = 'janelle@comewith.org' and deleted_at is null limit 1;
  v_ep := substring(coalesce(v_pl.name, '') from '(?i)\mEp\s*(\d+)\s*$');

  -- The planned release item: linked to this station, or (not linked to any)
  -- titled "CWR Ep<n> release", within ten days of now. Never a 📻 card.
  select id into v_id from public.social_posts
   where deleted_at is null and title !~ '^📻' and title ~* '\mrelease\M'
     and (station_id = p_station
          or (station_id is null and v_ep is not null and title ~* ('^CWR Ep' || v_ep || ' release\M')))
     and (scheduled_for is null or abs(extract(epoch from scheduled_for - v_now)) < 10 * 86400)
   order by (station_id = p_station) desc nulls last, abs(extract(epoch from coalesce(scheduled_for, v_now) - v_now))
   limit 1;

  if v_id is not null then
    update public.social_posts
       set platform = 'both', station_id = p_station,
           co_owner_id = case when owner_id is distinct from keith then coalesce(co_owner_id, owner_id, janelle)
                              else coalesce(co_owner_id, janelle) end,
           owner_id = keith,
           link_url = coalesce(link_url, p_url)
     where id = v_id;
    insert into public.social_post_notes (post_id, body, author_name, author_id)
    values (v_id, '▶ SHOW ' || coalesce(v_pl.station_no::text, '') || ' is live on YouTube / SoundCloud: ' || p_url
                  || ' - the YouTube side is done; the Instagram side is still this post''s.', 'Come With Radio', null);
    return v_id;
  end if;

  insert into public.social_posts (title, caption, channels, series, content_pillar, stage, scheduled_for,
                                   link_url, phase, account, format, platform, owner_id, co_owner_id, station_id, brief)
  values (btrim('📻 Come With Radio SHOW ' || coalesce(v_pl.station_no::text, '') || ' — ' || coalesce(v_pl.name, '')),
          nullif(p_caption, ''), array['youtube', 'instagram'], 'Come With Radio', 'radio episode', 'ready', v_now,
          p_url, 'radio', 'come_with', 'reel', 'both', keith,
          case when janelle is distinct from keith then janelle end, p_station,
          'Episode is live on YouTube / SoundCloud. Instagram release post still to go.')
  returning id into v_id;
  return v_id;
end $$;
revoke all on function public.social_release_card(uuid, text, text) from public, anon, authenticated;
grant execute on function public.social_release_card(uuid, text, text) to service_role;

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
$function$
;

commit;

-- =============================================================================
-- POST-APPLY VERIFICATION
--   * every youtube post is Keith's; every 'both' post is Keith + Janelle
--   * the Ep11-16 release items are both / K+J; Ep11-13 carry station_id
--   * BEGIN..ROLLBACK: social_release_card(SHOW 15) returns the Ep11 release item
--     and creates no new post
-- ROLLBACK: restore radio_publish_station from 220 (its insert block);
--   drop function public.social_release_card(uuid, text, text);
--   restore owner_id / platform / format / station_id from backup.social_posts_289;
--   alter table public.social_posts drop column co_owner_id;
-- =============================================================================
