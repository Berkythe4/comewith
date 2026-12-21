-- 294: every episode VIDEO on YouTube (the release = Premiere, and each Short) carries the step
-- "pin a comment linking the pinned poll" (Keith, 2026-12-21). A step inside the post, not a new
-- calendar item. Brief only (never caption / claude_caption / results); idempotent; not at posted.
begin;
create table if not exists backup.social_posts_294 as
  select * from public.social_posts where deleted_at is null and title ~* '^CWR Ep1[1-6] (release|Short [123]/3)';
revoke all on backup.social_posts_294 from public, anon, authenticated;

do $$
declare n int;
begin
  update public.social_posts
     set brief = coalesce(brief || E'\n\n', '') || '▶ Pinned comment (YouTube): pin "🗳 Vote in our poll → <link to the pinned poll>" on this video.'
   where deleted_at is null and stage <> 'posted' and title ~* '^CWR Ep1[1-6] (release|Short [123]/3)'
     and coalesce(brief, '') !~* 'pinned comment';
  get diagnostics n = row_count;
  if n <> 24 then raise exception '294: % posts, expected 24 (6 releases + 18 Shorts)', n; end if;
end $$;
commit;
