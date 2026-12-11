-- =============================================================================
-- 267  CWR per-episode run down to FOUR tasks (DATA ONLY) - Keith, 2026-12-11
-- =============================================================================
-- Ep11-16, the rows 265 created and 266 trimmed:
--   * poll, Premiere teaser, 3 Shorts, recap -> dropped as TASKS. Each already
--     has a card on the Social Calendar (265), which is where a public posting
--     is tracked; a task beside it was the same thing twice.
--   * Playlist v1 -> dropped; v2 on Monday (tracklist final) is the one that matters.
-- Left per episode: v2 final (Mon), record + highlights/copy (Tue), render +
-- schedule (Wed), post + Premiere (Thu, the one milestone - the only public
-- posting still a task). Soft-deleted, never hard-deleted. Exact counts or rollback.
-- =============================================================================
begin;

do $$
declare n int;
begin
  update public.tasks set deleted_at = now()
   where deleted_at is null and source = 'manual' and due_date >= date '2026-12-19'
     and description ~ '^\[Ep1[1-6] · per-episode\]'
     and title ~ '^Ep1[1-6]: (Playlist v1 ready|YouTube Posts-tab poll|Premiere teaser|3 Shorts|Recap post)';
  get diagnostics n = row_count; if n <> 30 then raise exception 'soft-delete: expected 30, got %', n; end if;

  select count(*) into n from public.tasks
   where deleted_at is null and description ~ '^\[Ep1[1-6] · per-episode\]';
  if n <> 24 then raise exception 'left: expected 24, got %', n; end if;
  select count(*) into n from public.tasks
   where deleted_at is null and milestone and description ~ '^\[Ep1[1-6] · per-episode\]';
  if n <> 6 then raise exception 'milestones: expected 6 (one post per episode), got %', n; end if;
end $$;

commit;
