-- 321: public site refresh (Keith, 2026-12-30)
-- 1. DI #1 was Saturday 2025-09-06 (RA export, notes, Keith). events said 09-08.
--    The lineup's DJ bookings follow by trigger. Expense dates are payment dates: untouched.
-- 2. DI #1's gallery held 251 photos, every one byte-identical (storage eTag) to a photo in
--    DI #2's gallery. The rows go; the files stay in storage. Its one real photo (the cover) goes in.
-- 3. $10,000 is a milestone, not a goal for #1-#3.
-- 4. Homepage headline + one plain sentence; the readable logo.
-- 5. DI #3: MS Society paid $1,965 on 2026-12-01 (Keith). Email draft uses /danceinfusion.
begin;

update public.events set event_date = '2025-09-06' where slug = 'dance-infusion-1' and event_date = '2025-09-08';

do $$
declare d1 uuid := 'b65d425a-967f-46a2-af57-2ca024f88106'; d2 uuid := 'ff2b1917-9a3f-42f8-8b9f-4a1deec2338e'; n int;
begin
  delete from public.event_photos p
   using storage.objects o1
   where p.event_id = d1 and o1.bucket_id = 'event-photos' and o1.name = p.storage_path
     and exists (select 1 from public.event_photos q join storage.objects o2 on o2.bucket_id = 'event-photos' and o2.name = q.storage_path
                  where q.event_id = d2 and o2.metadata->>'eTag' = o1.metadata->>'eTag' and o2.metadata->>'size' = o1.metadata->>'size');
  get diagnostics n = row_count;
  if n <> 251 then raise exception 'expected 251 duplicates, matched %', n; end if;
  if (select count(*) from public.event_photos where event_id = d2) <> 251 then raise exception 'DI #2 gallery changed'; end if;
  insert into public.event_photos (event_id, storage_path, thumb_path, sort_order, is_public)
  select d1, e.hero_image_path, e.hero_image_path, 10, true from public.events e where e.id = d1 and e.hero_image_path is not null;
end $$;

insert into public.site_content (key, value) values
  ('di.goal_label', 'Milestone: $10,000'),
  ('hero.h1', 'Come dance'),
  ('hero.h2', 'with us'),
  ('hero.lede', 'Come With throws dance parties in Brooklyn, makes a weekly radio show, and raises money for the National MS Society.'),
  ('brand.logo', 'https://comewith.org/assets/come-with-logo.svg'),
  ('brand.logo_tint', 'none')
on conflict (key) do update set value = excluded.value, updated_at = now();

update public.events
   set impact_report = jsonb_set(impact_report, '{config,internal_status}',
     to_jsonb('DRAFT, updated 2026-12-30. MS Society PAID $1,965 on 2026-12-01 (confirmed by Keith 2026-12-30). Share to mission: 1,965 / 6,619.40 raised = 29.7%.'::text))
 where slug = 'dance-infusion-3';

update public.mailing_campaigns
   set body_html = replace(body_html, 'comewith.org/dance-infusion', 'comewith.org/danceinfusion'), updated_at = now()
 where name = 'DI#3 Impact Report' and status = 'draft';

commit;
