-- =============================================================================
-- 288_social_v3_platform_owner_handoff.sql
-- Social Calendar v3: platform, owner badges, the reel -> YouTube Short hand-off,
-- and the connector's update_post_meta (Keith, 2026-12-21 sprint).
--
-- ADDITIVE. Nothing is dropped or renamed:
--   * backup.social_posts_288 is a full copy of social_posts taken first, in a
--     schema PostgREST does not expose (and revoked from anon/authenticated).
--   * social_posts gains platform (instagram | youtube | both, default
--     instagram), asset_path (a file in the private social-assets bucket),
--     asset_attached_at, linked_post_id (IG reel <-> its YouTube Short twin).
--     The existing asset_url stays the link column (Drive / OpusClip).
--   * The format CHECK is WIDENED with short / video / community. Every old
--     value (reel / carousel / story / post) stays legal.
--   * asset_attached_at is stamped by trigger whenever asset_url or asset_path
--     changes, so no client can forget it. When an Instagram (or both) REEL gets
--     an asset, the site owner (Keith, profiles.is_owner) gets a bell:
--     "Reel ready for YouTube Short: <title>". Keith attaching it himself does
--     not bell himself.
--   * social_make_youtube_short(post) creates the linked twin (youtube / short /
--     owner Keith / idea / same asset / reel date + 1 day) and links both ways
--     in ONE transaction. Calling it again returns the existing twin.
--   * Private bucket social-assets, admin-only, downloaded via signed URLs. The
--     project's GLOBAL upload cap is 50 MB (Free plan, config/storage
--     fileSizeLimit = 52428800), so the bucket says 50 MB too; a bigger reel
--     goes in as a Google Drive link in asset_url.
--
-- The platform / format / owner BACKFILL is in this file, below, and was run as
-- a dry run (commit -> rollback) first. Rules match the title, case-insensitive,
-- first match wins:
--   "Premiere teaser"                         -> both,      format kept, Keith
--   "Short" (word)                            -> youtube,   short,       Keith
--   "YouTube poll" / "(YouTube Posts tab)"    -> youtube,   community,   Keith
--   everything else                           -> instagram, format kept, Janelle
-- with one deliberate narrowing: "everything else" assigns Janelle only where
-- the post has NO owner. A post a person already assigned to someone (Keith's
-- "Boost DI2 throwback reel", his artist showcases, SHOW 14) keeps that owner -
-- a backfill must not silently reassign a human decision.
-- =============================================================================
begin;

-- 0. Backup -------------------------------------------------------------------
create schema if not exists backup;
revoke all on schema backup from public, anon, authenticated;
create table if not exists backup.social_posts_288 as select * from public.social_posts;
revoke all on backup.social_posts_288 from public, anon, authenticated;

-- 1. Columns ------------------------------------------------------------------
alter table public.social_posts add column if not exists platform text not null default 'instagram';
alter table public.social_posts add column if not exists asset_path text;
alter table public.social_posts add column if not exists asset_attached_at timestamptz;
alter table public.social_posts add column if not exists linked_post_id uuid
  references public.social_posts(id) on delete set null;
create index if not exists social_posts_linked_post on public.social_posts (linked_post_id) where linked_post_id is not null;

alter table public.social_posts drop constraint if exists social_posts_platform_check;
alter table public.social_posts add constraint social_posts_platform_check
  check (platform in ('instagram', 'youtube', 'both'));
-- Widen, never narrow.
alter table public.social_posts drop constraint if exists social_posts_format_check;
alter table public.social_posts add constraint social_posts_format_check
  check (format is null or format in ('reel', 'carousel', 'story', 'post', 'short', 'video', 'community'));
alter table public.social_posts drop constraint if exists social_posts_not_self_linked;
alter table public.social_posts add constraint social_posts_not_self_linked
  check (linked_post_id is null or linked_post_id <> id);

-- Existing links are already "attached" - stamp them BEFORE the trigger exists,
-- so history does not ring Keith's bell.
update public.social_posts set asset_attached_at = coalesce(updated_at, created_at)
 where asset_url is not null and asset_attached_at is null;

-- 2. Backfill: platform / format / owner ---------------------------------------
do $$
declare keith uuid; janelle uuid; n_both int; n_short int; n_comm int; n_ig int;
begin
  select id into keith from public.profiles where is_owner and deleted_at is null limit 1;
  select id into janelle from public.profiles where lower(email) = 'janelle@comewith.org' and deleted_at is null limit 1;
  if keith is null or janelle is null then raise exception 'backfill: Keith or Janelle profile not found'; end if;

  update public.social_posts set platform = 'both', owner_id = keith
   where deleted_at is null and title ~* 'premiere teaser';
  get diagnostics n_both = row_count;

  update public.social_posts set platform = 'youtube', format = 'short', owner_id = keith
   where deleted_at is null and title !~* 'premiere teaser' and title ~* '\mshorts?\M';
  get diagnostics n_short = row_count;

  update public.social_posts set platform = 'youtube', format = 'community', owner_id = keith
   where deleted_at is null and title !~* 'premiere teaser' and title !~* '\mshorts?\M'
     and (title ~* 'youtube poll' or title ~* '\(youtube posts tab\)');
  get diagnostics n_comm = row_count;

  update public.social_posts set platform = 'instagram', owner_id = coalesce(owner_id, janelle)
   where deleted_at is null and title !~* 'premiere teaser' and title !~* '\mshorts?\M'
     and not (title ~* 'youtube poll' or title ~* '\(youtube posts tab\)');
  get diagnostics n_ig = row_count;

  raise notice 'backfill: both % / short % / community % / instagram %', n_both, n_short, n_comm, n_ig;
end $$;

-- 3. Asset stamp + the hand-off bell -------------------------------------------
create or replace function public.social_posts_asset_stamp()
returns trigger language plpgsql set search_path = public as $$
begin
  if tg_op = 'INSERT' then
    if coalesce(new.asset_url, new.asset_path) is not null then
      new.asset_attached_at := coalesce(new.asset_attached_at, now());
    else
      new.asset_attached_at := null;
    end if;
  elsif new.asset_url is distinct from old.asset_url or new.asset_path is distinct from old.asset_path then
    new.asset_attached_at := case when coalesce(new.asset_url, new.asset_path) is null then null else now() end;
  else
    new.asset_attached_at := old.asset_attached_at;   -- only the trigger moves it
  end if;
  return new;
end $$;
drop trigger if exists social_posts_asset_stamp on public.social_posts;
create trigger social_posts_asset_stamp before insert or update on public.social_posts
  for each row execute function public.social_posts_asset_stamp();

-- Security definer: the bell is for Keith, whoever attached the reel, and a
-- signed-in caller can only insert a notification FROM themselves (policy).
create or replace function public.social_posts_reel_ready_notify()
returns trigger language plpgsql security definer set search_path = public as $$
declare keith uuid;
begin
  if new.asset_attached_at is null or new.deleted_at is not null then return null; end if;
  if tg_op = 'UPDATE' and new.asset_attached_at is not distinct from old.asset_attached_at then return null; end if;
  if new.platform not in ('instagram', 'both') or new.format is distinct from 'reel' then return null; end if;
  select id into keith from public.profiles where is_owner and deleted_at is null limit 1;
  if keith is null or keith = auth.uid() then return null; end if;
  insert into public.notifications (user_id, from_user_id, kind, title, body, subject_type, subject_id)
  values (keith, auth.uid(), 'reel_ready', 'Reel ready for YouTube Short: ' || new.title,
          'Open the post to download the reel, then press "Make YouTube Short".', 'post', new.id);
  return null;
exception when others then
  -- The bell must never fail Janelle's save.
  raise warning 'reel_ready notify failed: %', sqlerrm;
  return null;
end $$;
revoke all on function public.social_posts_reel_ready_notify() from public, anon, authenticated;
drop trigger if exists social_posts_reel_ready on public.social_posts;
create trigger social_posts_reel_ready after insert or update of asset_attached_at, asset_url, asset_path
  on public.social_posts for each row execute function public.social_posts_reel_ready_notify();

-- 4. Make YouTube Short ----------------------------------------------------------
-- Security INVOKER: the caller's own RLS on social_posts applies; this only
-- makes the two writes one transaction.
create or replace function public.social_make_youtube_short(p_post uuid)
returns uuid language plpgsql set search_path = public as $$
declare src public.social_posts; keith uuid; tid uuid;
begin
  if not public.is_admin() then raise exception 'admins only'; end if;
  select * into src from public.social_posts where id = p_post and deleted_at is null for update;
  if not found then raise exception 'no post %', p_post; end if;
  if src.linked_post_id is not null
     and exists (select 1 from public.social_posts where id = src.linked_post_id and deleted_at is null) then
    return src.linked_post_id;
  end if;
  if src.platform = 'youtube' then raise exception '"%" is already a YouTube post', src.title; end if;
  if coalesce(src.asset_url, src.asset_path) is null then raise exception 'attach the reel (file or Drive link) first'; end if;
  select id into keith from public.profiles where is_owner and deleted_at is null limit 1;
  insert into public.social_posts
    (title, platform, format, owner_id, stage, account, phase, asset_url, asset_path,
     scheduled_for, linked_post_id, event_id, series, station_id, artist_ids, channels, brief)
  values
    ('YouTube Short: ' || src.title, 'youtube', 'short', keith, 'idea', src.account, src.phase,
     src.asset_url, src.asset_path, src.scheduled_for + interval '1 day', src.id, src.event_id,
     src.series, src.station_id, coalesce(src.artist_ids, '{}'), array['youtube'],
     'YouTube Short cut from the IG reel "' || src.title || '".')
  returning id into tid;
  update public.social_posts set linked_post_id = tid where id = src.id;
  return tid;
end $$;
revoke all on function public.social_make_youtube_short(uuid) from public, anon;
grant execute on function public.social_make_youtube_short(uuid) to authenticated;

-- 5. Storage: private bucket, admins only, signed URLs ----------------------------
insert into storage.buckets (id, name, public, file_size_limit, allowed_mime_types)
values ('social-assets', 'social-assets', false, 52428800,
        array['video/mp4', 'video/quicktime', 'video/webm', 'video/x-m4v',
              'image/jpeg', 'image/png', 'image/webp', 'image/gif', 'image/heic'])
on conflict (id) do nothing;
drop policy if exists social_assets_admin_select on storage.objects;
create policy social_assets_admin_select on storage.objects for select to authenticated
  using (bucket_id = 'social-assets' and public.is_admin());
drop policy if exists social_assets_admin_insert on storage.objects;
create policy social_assets_admin_insert on storage.objects for insert to authenticated
  with check (bucket_id = 'social-assets' and public.is_admin());
drop policy if exists social_assets_admin_update on storage.objects;
create policy social_assets_admin_update on storage.objects for update to authenticated
  using (bucket_id = 'social-assets' and public.is_admin());
drop policy if exists social_assets_admin_delete on storage.objects;
create policy social_assets_admin_delete on storage.objects for delete to authenticated
  using (bucket_id = 'social-assets' and public.is_admin());

commit;

-- =============================================================================
-- POST-APPLY VERIFICATION
--   * select platform, owner, count(*) ... - Premiere teasers both/Keith, Shorts
--     youtube/short/Keith, polls + Posts-tab recaps youtube/community/Keith.
--   * Janelle (claims) attaches a link to an IG reel -> 1 notification to Keith.
--   * social_make_youtube_short twice -> same id; links both ways.
--   * anon GET social_posts -> []; social-assets is not public.
-- ROLLBACK (data is preserved by the additive shape; this only removes it)
--   drop trigger social_posts_reel_ready on public.social_posts;
--   drop trigger social_posts_asset_stamp on public.social_posts;
--   drop function public.social_posts_reel_ready_notify(), public.social_posts_asset_stamp(),
--     public.social_make_youtube_short(uuid);
--   restore platform-less values from backup.social_posts_288 (owner_id, format).
--   alter table public.social_posts drop column platform, drop column asset_path,
--     drop column asset_attached_at, drop column linked_post_id;
-- =============================================================================
