-- 291: an episode's posts cut to what the team can deliver (Keith, 2026-12-21).
--   * The Monday YouTube poll and the Tuesday-before Premiere teaser are dropped (soft-deleted).
--   * The Premiere IS the release: one item, Thu 3 PM (Ep14-16 had been seeded at 6 PM).
--   * The Tuesday recap is ONE shared item: Instagram carousel (Janelle) + YouTube Posts tab (Keith).
-- Per-id, each must hit exactly one live, not-posted row. Data only; nothing dropped. Ep11's
-- Claude drafts from the removed posts are kept as notes on the items that absorb them.
begin;

create table if not exists backup.social_posts_291 as
  select * from public.social_posts where title ~* '^CWR Ep1[1-6] ' and deleted_at is null;
revoke all on backup.social_posts_291 from public, anon, authenticated;

create or replace function pg_temp.one(p_id uuid, p_sql text) returns void language plpgsql as $$
declare n int;
begin
  execute p_sql using p_id;
  get diagnostics n = row_count;
  if n <> 1 then raise exception '291: % hit % rows', p_id, n; end if;
end $$;

-- Ep11's drafts, kept where the work now lives.
insert into public.social_post_notes (post_id, author_id, author_name, body)
select '9853d629-19a4-4c9e-b13e-ddda52bbd06a', null, 'Claude',
       'The Premiere teaser was folded into this item (Keith, 12-21: the Premiere is the release). Its draft:' || E'\n\n' || claude_caption
  from public.social_posts where id = '217199ce-424f-43c3-9107-4ff39f348219' and claude_caption is not null;
insert into public.social_post_notes (post_id, author_id, author_name, body)
select 'db6d7fd1-2f61-499a-a1ea-748c1535b477', null, 'Claude',
       'The YouTube Posts-tab recap is now part of this item (one shared recap). Its draft for the YouTube side:' || E'\n\n' || claude_caption
  from public.social_posts where id = 'a80213c5-95d6-4293-b275-204a52fa3d68' and claude_caption is not null;

-- Dropped: polls, teasers, and the YouTube half of each recap.
do $$
declare i uuid;
begin
  foreach i in array array[
    '99436c2b-3ecb-4210-8e0c-af6dcc90d4fc','11fd1600-f795-4f98-b703-37109071dd2c','0d8735b7-55de-48a5-aa21-97fbb568f551',
    '324cab4a-3f15-4d02-a571-eb84819ea043','62ac8088-91e9-4184-9677-a96983141958','65e7da2e-a041-46fd-85aa-b7ae77ac38eb',  -- polls
    '217199ce-424f-43c3-9107-4ff39f348219','10fc10a6-9104-4292-8717-c44881e68d2b','62f93694-3587-4fb5-8470-9a33d1130a16',
    'df983ffd-58c9-4f00-abb7-8a240a92d44a','f7eea596-2085-4813-9dd9-1972e7f24c9c','e03036c4-0112-4fda-ba30-b9b4feb45387',  -- teasers
    'a80213c5-95d6-4293-b275-204a52fa3d68','30ada28a-bd4b-411f-8b75-8d8651483ab9','fc4db471-2f8e-4e06-b8a1-05ecfcdfd578',
    '3e714cdc-2fa2-429d-84b0-7ff3c2748036','3a9dc1d5-07d7-4875-aac6-2967857a3ae6','00897db5-c269-45b9-a5a8-9bb6214a568b'   -- YT recaps
  ]::uuid[] loop
    perform pg_temp.one(i, 'update public.social_posts set deleted_at = now() where id = $1 and deleted_at is null and stage <> ''posted''');
  end loop;

  -- The recap: one shared item. YouTube side Keith (owner), Instagram side Janelle (co-owner).
  foreach i in array array[
    'db6d7fd1-2f61-499a-a1ea-748c1535b477','15c5023d-38e8-4ab3-ac2d-1f6f9f8b2a1c','4f80bdc9-0a28-413b-b57f-aa18b830a033',
    'b8fc5595-66d1-4ce0-815b-5718f341526c','7675fb6e-89f8-4132-b842-256cdc624b59','2bc83a88-1f88-487f-9c32-8b809d68cbb8'
  ]::uuid[] loop
    perform pg_temp.one(i, $u$update public.social_posts set platform = 'both', channels = array['instagram','youtube'],
        owner_id = (select id from public.profiles where is_owner),
        co_owner_id = (select id from public.profiles where email = 'janelle@comewith.org'),
        brief = 'Tuesday recap, ONE shared item: Instagram recap carousel (Janelle) + YouTube Posts-tab recap (Keith). The DJ, the best moments, the tracklist link, next episode.'
      where id = $1 and deleted_at is null and stage <> 'posted'$u$);
  end loop;

  -- The release IS the Premiere: Thu 3 PM New York.
  foreach i in array array[
    '9853d629-19a4-4c9e-b13e-ddda52bbd06a','94ecba73-27da-4f19-91d7-adbd36b7702b','5841c74f-36aa-44f6-8e14-f7627d0cc09a',
    'a9714a0f-703d-4777-9af7-fabd52df8d22','b334540a-e97b-4e0a-823a-b49e2a532f07','e71e0c15-15f8-4b26-b6a2-f17ce979cf6b'
  ]::uuid[] loop
    perform pg_temp.one(i, $u$update public.social_posts set
        scheduled_for = ((scheduled_for at time zone 'America/New_York')::date + time '15:00') at time zone 'America/New_York',
        brief = 'The episode drop, ONE item: the 3 PM YouTube Premiere + SoundCloud (Keith) and the Instagram release post (Janelle). The Premiere is the release - no separate teaser.'
      where id = $1 and deleted_at is null and stage <> 'posted'$u$);
  end loop;
end $$;

do $$
declare n int;
begin
  select count(*) into n from public.social_posts where deleted_at is null and title ~* '^CWR Ep1[1-6] (YouTube poll|Premiere teaser|recap \(YouTube)';
  if n <> 0 then raise exception '291: % dropped posts still live', n; end if;
  select count(*) into n from public.social_posts where deleted_at is null and title ~* '^CWR Ep1[1-6] recap' and platform = 'both' and co_owner_id is not null;
  if n <> 6 then raise exception '291: % shared recaps, expected 6', n; end if;
  select count(*) into n from public.social_posts where deleted_at is null and platform = 'youtube'
     and owner_id is distinct from (select id from public.profiles where is_owner);
  if n <> 0 then raise exception '291: % YouTube posts not Keith''s', n; end if;
end $$;

commit;
