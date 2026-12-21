-- 290_dj_booking_links_and_people.sql
-- Keith, 2026-12-21, two lists on a booking:
-- * dj_booking_links - "Social links including any pictures, video, important handles": the flyer, the recap video,
--   the photographer's album, the promoter's Instagram handle, the event page. A URL and/or a handle, a kind, a label.
-- * dj_booking_people - contacts TAGGED to the gig (promoter, other artists on the bill, crew, photographer, guests /
--   audience, venue staff). Uses the artist's own dj_contacts; a tag is not money and is never a payer.
-- Both OWNER-only like every dj_* table, anon-revoked, guarded so a row can only point at the owner's own booking (and
-- contact), logged in dj_activity, and on the realtime feed (288). Additive.
begin;

create table public.dj_booking_links (
  id            uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  booking_id    uuid not null references public.dj_bookings(id) on delete cascade,
  kind          text not null default 'link' check (kind in ('photo','video','post','flyer','handle','event_page','link')),
  label         text check (char_length(label) <= 120),
  url           text check (url is null or (url ~* '^https?://' and char_length(url) <= 600)),
  handle        text check (char_length(handle) <= 80),
  created_at    timestamptz not null default now(),
  updated_at    timestamptz not null default now(),
  constraint dj_booking_links_has_target check (url is not null or handle is not null)
);
create index dj_booking_links_booking on public.dj_booking_links (booking_id);

create table public.dj_booking_people (
  id            uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  booking_id    uuid not null references public.dj_bookings(id) on delete cascade,
  contact_id    uuid not null references public.dj_contacts(id) on delete cascade,
  role          text not null default 'other' check (role in ('promoter','artist','crew','photographer','venue_staff','guest','other')),
  note          text check (char_length(note) <= 300),
  created_at    timestamptz not null default now(),
  updated_at    timestamptz not null default now(),
  unique (booking_id, contact_id)
);
create index dj_booking_people_contact on public.dj_booking_people (contact_id);

-- The tagged contact must be the owner's own, too (dj_child_guard checks the booking).
create or replace function public.dj_people_guard() returns trigger language plpgsql security definer set search_path = public as $$
begin
  if not exists (select 1 from public.dj_contacts c where c.id = new.contact_id and c.owner_user_id = new.owner_user_id) then
    raise exception 'contact not found';
  end if;
  return new;
end $$;
revoke all on function public.dj_people_guard() from public, anon;

create trigger dj_booking_links_guard before insert or update on public.dj_booking_links for each row execute function public.dj_child_guard();
create trigger dj_booking_links_stamp before update on public.dj_booking_links for each row execute function public.dj_owner_stamp();
create trigger dj_booking_people_guard before insert or update on public.dj_booking_people for each row execute function public.dj_child_guard();
create trigger dj_booking_people_guard2 before insert or update on public.dj_booking_people for each row execute function public.dj_people_guard();
create trigger dj_booking_people_stamp before update on public.dj_booking_people for each row execute function public.dj_owner_stamp();

alter table public.dj_booking_links enable row level security;
alter table public.dj_booking_people enable row level security;
create policy dj_booking_links_owner on public.dj_booking_links for all to authenticated
  using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist());
create policy dj_booking_people_owner on public.dj_booking_people for all to authenticated
  using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist());
revoke all on public.dj_booking_links from anon;
revoke all on public.dj_booking_people from anon;

-- History: two more kinds of row.
alter table public.dj_activity drop constraint if exists dj_activity_entity_check;
alter table public.dj_activity add constraint dj_activity_entity_check
  check (entity in ('booking','payment','invoice','cost','contact','link','person'));
create trigger dj_booking_links_log after insert or update or delete on public.dj_booking_links for each row execute function public.dj_log_activity('link');
create trigger dj_booking_people_log after insert or update or delete on public.dj_booking_people for each row execute function public.dj_log_activity('person');

alter publication supabase_realtime add table public.dj_booking_links, public.dj_booking_people;
notify pgrst, 'reload schema';
commit;
