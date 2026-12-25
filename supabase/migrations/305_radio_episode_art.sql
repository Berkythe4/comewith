-- 305: an artwork gallery per radio episode (Keith, 2026-12-25). Upload as many covers as you like, choose
-- which one the site shows. sc_playlists.cover_url STAYS the one public pointer: "On the site" = the row
-- whose url equals it, never a second flag that could disagree. Nothing public reads this table.
-- Also lets a carousel go on a calendar post as one .zip (social-assets refused the type).
begin;
set local lock_timeout = '10s';

create table public.radio_episode_art (
  id uuid primary key default gen_random_uuid(),
  playlist_id uuid not null references public.sc_playlists(id) on delete cascade,
  url text not null check (url ~ '^https://'),
  storage_path text,                      -- in radio-mixes; null = hosted elsewhere (SoundCloud artwork)
  original_path text,                     -- the exact file uploaded, for the Original download
  created_at timestamptz not null default now(),
  created_by uuid default auth.uid() references public.profiles(id) on delete set null,
  unique (playlist_id, url)
);
alter table public.radio_episode_art enable row level security;
create policy "Admins manage radio_episode_art" on public.radio_episode_art for all
  using (public.is_admin()) with check (public.is_admin());
revoke all on public.radio_episode_art from anon;

-- Any cover that reaches the site is kept, whoever set it (dashboard, SoundCloud import, a script).
create function public.radio_keep_cover() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if new.cover_url ~ '^https://' then
    insert into public.radio_episode_art (playlist_id, url, storage_path)
    values (new.id, new.cover_url, substring(new.cover_url from '/public/radio-mixes/([^?]+)'))
    on conflict (playlist_id, url) do nothing;
  end if;
  return null;
exception when others then
  raise warning 'radio_keep_cover failed: %', sqlerrm;   -- never fail the episode save
  return null;
end $$;
revoke all on function public.radio_keep_cover() from public, anon, authenticated;
create trigger radio_keep_cover after insert or update of cover_url on public.sc_playlists
  for each row execute function public.radio_keep_cover();

-- Every cover already uploaded, including the ones a later upload replaced.
insert into public.radio_episode_art (playlist_id, url, storage_path, created_at)
select p.id, 'https://yaytdosxfhcqatmhctzk.supabase.co/storage/v1/object/public/radio-mixes/' || o.name, o.name, o.created_at
from storage.objects o join public.sc_playlists p on o.name like 'covers/' || p.id || '\_%'
where o.bucket_id = 'radio-mixes'
on conflict do nothing;
insert into public.radio_episode_art (playlist_id, url, storage_path, created_at)
select id, cover_url, substring(cover_url from '/public/radio-mixes/([^?]+)'), coalesce(published_at, updated_at, now())
from public.sc_playlists where cover_url ~ '^https://'
on conflict do nothing;

update storage.buckets set allowed_mime_types = allowed_mime_types || array['application/zip', 'application/x-zip-compressed']
where id = 'social-assets' and not ('application/zip' = any(allowed_mime_types));

commit;
