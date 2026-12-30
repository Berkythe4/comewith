-- 322: Dance Infusion #1's two sets point at Come With's public SoundCloud uploads
-- (Keith, 2026-12-30). The berkythe4 copies answer 404 to oembed. Artist pages read the same column.
begin;
do $$
declare n int;
begin
  update public.events
     set recap_videos = replace(replace(recap_videos::text,
           'soundcloud.com/berkythe4/dance-infusion-final', 'soundcloud.com/comewithnyc/dance-infusion-final'),
           'soundcloud.com/berkythe4/dance_infusion-1_krney', 'soundcloud.com/comewithnyc/dance_infusion-1_krney')::jsonb
   where slug = 'dance-infusion-1' and recap_videos::text like '%berkythe4/dance%';
  get diagnostics n = row_count;
  if n <> 1 then raise exception 'expected 1 event, got %', n; end if;
end $$;
commit;
