-- 307_dj_contact_venues_merge.sql
-- Keith, 2026-12-26: "A collective or a promoter can definitely be tied to multiple venues ... on both sides", a merge
-- option for contacts, and the role boxes re-checked (Debbie, a vendor coordinator, had nowhere to go but "promoter").
--
-- 1. dj_venue_contacts = the back end's venue_contacts, for an artist's own list: one row per contact per venue, with
--    what they do there. org_id (306) stays the one place a person WORKS; this is every venue a person or a collective
--    is tied to. The back end already had the table; its Actors page gets the edit (no schema change there).
-- 2. dj_merge_contacts(): two contacts become one in ONE transaction. Everything on the old one moves; a detail that
--    differs goes to the notes, never lost. The old row is soft-deleted and remembers where it went (merged_into).
-- 3. contact_function gains production / vendors / marketing / accounts / owner. Same codes as the dashboard.
-- 4. Linking a person to a company now refreshes the names printed on their gigs. The trigger listed `company`, which a
--    BEFORE trigger writes, and Postgres fires "UPDATE OF" on the columns in the SET list only.
-- Additive.
begin;

alter table public.dj_contacts drop constraint dj_contacts_function_check;
alter table public.dj_contacts add constraint dj_contacts_function_check
  check (contact_function in ('booking', 'production', 'sound', 'day_of', 'vendors', 'marketing', 'accounts', 'gm', 'owner', 'security', 'other'));
alter table public.dj_contacts add column if not exists merged_into uuid references public.dj_contacts(id) on delete set null;

-- ---------------------------------------------------------------- 1. a contact at many venues
create table public.dj_venue_contacts (
  id uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  venue_contact_id uuid not null references public.dj_contacts(id) on delete cascade,
  contact_id uuid not null references public.dj_contacts(id) on delete cascade,
  contact_function text constraint dj_venue_contacts_function_check
    check (contact_function in ('booking', 'production', 'sound', 'day_of', 'vendors', 'marketing', 'accounts', 'gm', 'owner', 'security', 'other')),
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  unique (venue_contact_id, contact_id),
  check (venue_contact_id <> contact_id)
);
create index dj_venue_contacts_contact_idx on public.dj_venue_contacts(contact_id);
create index dj_venue_contacts_owner_idx on public.dj_venue_contacts(owner_user_id);
alter table public.dj_venue_contacts enable row level security;
create policy dj_venue_contacts_owner on public.dj_venue_contacts for all
  using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist());
revoke all on public.dj_venue_contacts from anon;

-- Both ends are the owner's own contacts (a foreign key ignores RLS), and the place is a company or venue.
create or replace function public.dj_venue_contacts_guard()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  if not exists (select 1 from public.dj_contacts c where c.id = new.venue_contact_id and c.owner_user_id = new.owner_user_id and c.kind <> 'person')
     or not exists (select 1 from public.dj_contacts c where c.id = new.contact_id and c.owner_user_id = new.owner_user_id and c.kind <> 'venue') then
    raise exception 'That contact or venue is not in your contacts.';
  end if;
  return new;
end $$;
revoke all on function public.dj_venue_contacts_guard() from public, anon, authenticated;
create trigger dj_venue_contacts_a_stamp before insert or update on public.dj_venue_contacts
  for each row execute function public.dj_owner_stamp();
create trigger dj_venue_contacts_z_guard before insert or update on public.dj_venue_contacts
  for each row execute function public.dj_venue_contacts_guard();

alter table public.dj_activity drop constraint dj_activity_entity_check;
alter table public.dj_activity add constraint dj_activity_entity_check
  check (entity in ('booking', 'payment', 'invoice', 'cost', 'contact', 'link', 'person', 'venue_link'));
create trigger dj_venue_contacts_log after insert or update or delete on public.dj_venue_contacts
  for each row execute function public.dj_log_activity('venue_link');
alter publication supabase_realtime add table public.dj_venue_contacts;

-- ---------------------------------------------------------------- 4. the names printed on gigs follow the link
drop trigger dj_contacts_snapshots on public.dj_contacts;
create trigger dj_contacts_snapshots after update of display_name, company, email, phone, kind, org_id on public.dj_contacts
  for each row when (old.display_name is distinct from new.display_name or old.company is distinct from new.company
    or old.email is distinct from new.email or old.phone is distinct from new.phone or old.kind is distinct from new.kind)
  execute function public.dj_contact_snapshots();

-- ---------------------------------------------------------------- 2. merge
-- p_room: "Elsewhere Loft" merged into "Elsewhere" makes Loft a stage, and its gigs keep saying Elsewhere Loft.
create or replace function public.dj_merge_contacts(p_keep uuid, p_drop uuid, p_room text default null)
returns public.dj_contacts language plpgsql security definer set search_path = public as $$
declare me uuid := auth.uid(); k public.dj_contacts; d public.dj_contacts; v_kind text; v_room text; v_rooms text[]; extra text;
begin
  if me is null then raise exception 'Sign in first.'; end if;
  if p_keep = p_drop then raise exception 'Pick two different contacts.'; end if;
  perform 1 from public.dj_contacts where id in (p_keep, p_drop) order by id for update;
  select * into k from public.dj_contacts where id = p_keep and owner_user_id = me and deleted_at is null;
  select * into d from public.dj_contacts where id = p_drop and owner_user_id = me and deleted_at is null;
  if k.id is null or d.id is null then raise exception 'That contact is not in your contacts.'; end if;
  if (k.kind = 'person') <> (d.kind = 'person') then
    raise exception 'One is a person and the other is a company or venue. Change "This is a" on one of them first.';
  end if;
  v_kind := case when 'venue' in (k.kind, d.kind) then 'venue' else k.kind end;
  v_room := case when v_kind = 'venue' then left(nullif(btrim(coalesce(p_room, '')), ''), 80) end;
  select coalesce(array_agg(r order by n), '{}') into v_rooms from (
    select distinct on (lower(btrim(r))) btrim(r) r, n from unnest(k.rooms || d.rooms || coalesce(array[v_room], '{}')) with ordinality u(r, n)
     where btrim(coalesce(r, '')) <> '' order by lower(btrim(r)), n) x;
  if cardinality(v_rooms) > 40 then raise exception 'Together they have more than 40 stages. Remove some first.'; end if;
  -- what the kept contact already has stays; the other value is written down, not thrown away
  select string_agg(l || ': ' || dv, E'\n') into extra from (values
      ('Other name', case when lower(d.display_name) <> lower(k.display_name) and v_room is null then d.display_name end, null::text),
      ('Other email', d.email, k.email), ('Other phone', d.phone, k.phone), ('Other Instagram', d.instagram, k.instagram),
      ('Other website', d.website, k.website), ('Other address', d.address, k.address),
      ('Also worked at', case when d.org_id is distinct from k.org_id then d.company end, k.company)) t(l, dv, kv)
    where dv is not null and (l = 'Other name' or (kv is not null and lower(btrim(dv)) <> lower(btrim(kv))));

  update public.dj_contacts set deleted_at = now(), merged_into = k.id where id = d.id;
  update public.dj_contacts set
      kind = v_kind, email = coalesce(k.email, d.email), phone = coalesce(k.phone, d.phone), instagram = coalesce(k.instagram, d.instagram),
      website = coalesce(k.website, d.website), address = coalesce(k.address, d.address), city = coalesce(k.city, d.city),
      venue_type = coalesce(k.venue_type, d.venue_type), rooms = v_rooms,
      roles = (select coalesce(array_agg(r order by n), '{}') from (select r, min(n) n from unnest(coalesce(k.roles, '{}') || coalesce(d.roles, '{}')) with ordinality u(r, n) group by r) y),
      org_id = coalesce(k.org_id, case when k.company is null then d.org_id end), company = coalesce(k.company, d.company),
      contact_function = coalesce(k.contact_function, d.contact_function),
      cw_actor_id = coalesce(k.cw_actor_id, d.cw_actor_id), cw_guest_id = coalesce(k.cw_guest_id, d.cw_guest_id), cw_venue_id = coalesce(k.cw_venue_id, d.cw_venue_id),
      notes = nullif(concat_ws(E'\n', k.notes, case when d.notes is distinct from k.notes then d.notes end, extra), '')
    where id = k.id;

  -- people and venue links
  update public.dj_contacts set org_id = k.id, company = k.display_name where org_id = d.id and owner_user_id = me;
  delete from public.dj_venue_contacts l where l.owner_user_id = me and (
       (l.contact_id = d.id and (l.venue_contact_id = k.id or v_kind = 'venue' or exists (select 1 from public.dj_venue_contacts x where x.contact_id = k.id and x.venue_contact_id = l.venue_contact_id)))
    or (l.venue_contact_id = d.id and (l.contact_id = k.id or exists (select 1 from public.dj_venue_contacts x where x.venue_contact_id = k.id and x.contact_id = l.contact_id)))
    or (l.contact_id = k.id and (v_kind = 'venue' or l.venue_contact_id = d.id)));
  update public.dj_venue_contacts set contact_id = k.id where contact_id = d.id and owner_user_id = me;
  update public.dj_venue_contacts set venue_contact_id = k.id where venue_contact_id = d.id and owner_user_id = me;

  -- gigs, tags, invoices
  delete from public.dj_booking_people p where p.contact_id = d.id and p.owner_user_id = me
     and exists (select 1 from public.dj_booking_people x where x.booking_id = p.booking_id and x.contact_id = k.id);
  update public.dj_booking_people set contact_id = k.id where contact_id = d.id and owner_user_id = me;
  update public.dj_bookings set booker_person_id = k.id where booker_person_id = d.id and owner_user_id = me;
  update public.dj_bookings set contact_id = k.id where contact_id = d.id and owner_user_id = me;
  update public.dj_bookings set client_contact_id = k.id where client_contact_id = d.id and owner_user_id = me;
  update public.dj_bookings set venue_contact_id = k.id, venue_room = coalesce(nullif(btrim(venue_room), ''), v_room) where venue_contact_id = d.id and owner_user_id = me;
  update public.dj_invoices set contact_id = k.id where contact_id = d.id and owner_user_id = me;

  -- the names those gigs print (same rule as dj_contact_snapshots; a typed email or phone is kept when the contact has none)
  update public.dj_bookings b set (promoter_name, promoter_company, promoter_email, promoter_phone) = (
      select case when c.kind = 'person' then c.display_name else p.display_name end,
             case when c.kind = 'person' then c.company else c.display_name end,
             coalesce(p.email, c.email, b.promoter_email), coalesce(p.phone, c.phone, b.promoter_phone)
        from public.dj_contacts c left join public.dj_contacts p on p.id = b.booker_person_id where c.id = b.contact_id)
   where (b.contact_id = k.id or b.booker_person_id = k.id) and b.contact_id is not null and b.owner_user_id = me;
  update public.dj_bookings b set venue_name = public.dj_venue_label(k.display_name, b.venue_room)
   where b.venue_contact_id = k.id and b.owner_user_id = me and b.venue_name is distinct from public.dj_venue_label(k.display_name, b.venue_room);

  select * into k from public.dj_contacts where id = p_keep;
  return k;
end $$;
revoke all on function public.dj_merge_contacts(uuid, uuid, text) from public, anon;
grant execute on function public.dj_merge_contacts(uuid, uuid, text) to authenticated;

commit;
