-- 273_dj_contacts_files_invoices.sql
--
-- The booking tool grows into the artist's back office. Everything here is OWNER-only like 269
-- (owner_user_id = auth.uid(), dj_is_artist() to write, anon-revoked) and nothing joins Come With's books.
--
-- 1. dj_contacts - the artist's OWN contact list, shaped like the actor model (one row per person, company
--    or venue; roles as tags) but private to them. Come With's actors table is the team's contact graph and
--    is never exposed to an artist. dj_bookings.contact_id links a booking to one; the promoter_* text on the
--    booking stays as the snapshot the invoice and the calendar print. Seeded from existing bookings.
-- 2. dj_booking_files + private bucket 'dj-files' (path <user id>/...): an artist's own invoices, contracts,
--    receipts - e.g. the invoice they made elsewhere, attached while adding the payment.
-- 3. dj_invoices - invoices from the artist to whoever booked them. Rendered by invoice-doc's template (one
--    renderer for both products), sent by the dj-invoice function. Numbers come from dj_next_invoice_no().
--    Lines are jsonb [{description, qty, unit_price}]; totals are computed by the template, never stored.
-- 4. dj_settings - per-artist invoice details (business name, address, how to pay them, numbering) and the
--    secret token behind their calendar feed (dj-calendar). Read/created through dj_my_settings().

begin;

-- 1. contacts ---------------------------------------------------------------------------
create table public.dj_contacts (
  id            uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  kind          text not null default 'person' check (kind in ('person','company','venue')),
  display_name  text not null check (length(btrim(display_name)) > 0),
  company       text,
  email         text,
  phone         text,
  instagram     text,
  website       text,
  city          text,
  roles         text[] not null default '{}',     -- promoter, venue, agent, manager, artist, other
  notes         text,
  created_at    timestamptz not null default now(),
  updated_at    timestamptz not null default now(),
  deleted_at    timestamptz
);
create index dj_contacts_owner on public.dj_contacts (owner_user_id) where deleted_at is null;

create or replace function public.dj_owner_stamp()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  if auth.uid() is not null then
    new.owner_user_id := case when tg_op = 'INSERT' then auth.uid() else old.owner_user_id end;
  end if;
  new.updated_at := now();   -- every table using this has updated_at
  return new;
end $$;
create trigger dj_contacts_stamp before insert or update on public.dj_contacts
  for each row execute function public.dj_owner_stamp();

alter table public.dj_contacts enable row level security;
create policy dj_contacts_owner on public.dj_contacts for all to authenticated
  using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist());

alter table public.dj_bookings add column if not exists contact_id uuid references public.dj_contacts(id) on delete set null;

-- Seed: one contact per distinct promoter NAME on each artist's bookings. Keyed on the name, not the email:
-- two businesses can share an inbox (Frick Frack BlackJack and JSD Drip do), and merging them would be wrong.
insert into public.dj_contacts (owner_user_id, kind, display_name, company, email, phone, roles)
select distinct on (b.owner_user_id, lower(coalesce(b.promoter_name, b.promoter_company)))
       b.owner_user_id,
       case when b.promoter_name is null and b.promoter_company is not null then 'company' else 'person' end,
       coalesce(b.promoter_name, b.promoter_company), case when b.promoter_name is not null then b.promoter_company end,
       lower(b.promoter_email), b.promoter_phone, '{promoter}'
from public.dj_bookings b
where b.deleted_at is null and coalesce(b.promoter_name, b.promoter_company) is not null
order by b.owner_user_id, lower(coalesce(b.promoter_name, b.promoter_company)), b.created_at;

update public.dj_bookings b set contact_id = c.id
from public.dj_contacts c
where c.owner_user_id = b.owner_user_id and b.contact_id is null and b.deleted_at is null
  and lower(c.display_name) = lower(coalesce(b.promoter_name, b.promoter_company));

-- 2. files ---------------------------------------------------------------------------------
insert into storage.buckets (id, name, public, file_size_limit)
values ('dj-files', 'dj-files', false, 20971520)
on conflict (id) do nothing;

create policy dj_files_owner_select on storage.objects for select to authenticated
  using (bucket_id = 'dj-files' and (storage.foldername(name))[1] = auth.uid()::text);
create policy dj_files_owner_insert on storage.objects for insert to authenticated
  with check (bucket_id = 'dj-files' and (storage.foldername(name))[1] = auth.uid()::text and public.dj_is_artist());
create policy dj_files_owner_delete on storage.objects for delete to authenticated
  using (bucket_id = 'dj-files' and (storage.foldername(name))[1] = auth.uid()::text);

create table public.dj_booking_files (
  id            uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  booking_id    uuid not null references public.dj_bookings(id) on delete cascade,
  payment_id    uuid references public.dj_booking_payments(id) on delete set null,
  kind          text not null default 'other' check (kind in ('invoice','contract','receipt','other')),
  file_path     text not null,
  file_name     text not null,
  size_bytes    integer,
  created_at    timestamptz not null default now()
);
create index dj_booking_files_booking on public.dj_booking_files (booking_id);

create or replace function public.dj_child_guard()
returns trigger language plpgsql security definer set search_path = public as $$
begin
  if auth.uid() is not null then new.owner_user_id := auth.uid(); end if;
  if new.booking_id is not null and not exists (select 1 from public.dj_bookings b where b.id = new.booking_id and b.owner_user_id = new.owner_user_id) then
    raise exception 'booking not found';
  end if;
  return new;
end $$;
create trigger dj_booking_files_guard before insert or update on public.dj_booking_files
  for each row execute function public.dj_child_guard();
alter table public.dj_booking_files enable row level security;
create policy dj_booking_files_owner on public.dj_booking_files for all to authenticated
  using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist()
    and file_path like auth.uid()::text || '/%');

-- 3. settings + invoices --------------------------------------------------------------------
create table public.dj_settings (
  owner_user_id        uuid primary key references public.profiles(id) on delete cascade,
  business_name        text,          -- defaults to the artist name on the invoice
  legal_name           text,
  address              text,
  invoice_email        text,          -- reply-to on invoices; defaults to the login email
  phone                text,
  payment_methods      jsonb not null default '[]',   -- [{label:'Venmo', detail:'@name'}]
  invoice_prefix       text not null default 'INV' check (invoice_prefix ~ '^[A-Za-z0-9-]{1,12}$'),
  next_invoice_seq     integer not null default 1 check (next_invoice_seq > 0),
  default_terms_days   integer not null default 14 check (default_terms_days between 0 and 120),
  invoice_footer       text,
  calendar_token       uuid not null default gen_random_uuid(),
  updated_at           timestamptz not null default now()
);
create unique index dj_settings_calendar_token on public.dj_settings (calendar_token);
create trigger dj_settings_stamp before insert or update on public.dj_settings
  for each row execute function public.dj_owner_stamp();
alter table public.dj_settings enable row level security;
create policy dj_settings_owner on public.dj_settings for all to authenticated
  using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist());

create or replace function public.dj_my_settings()
returns public.dj_settings language plpgsql security definer set search_path = public as $$
declare r public.dj_settings;
begin
  if not public.dj_is_artist() then raise exception 'not an artist account'; end if;
  insert into public.dj_settings (owner_user_id) values (auth.uid()) on conflict do nothing;
  select * into r from public.dj_settings where owner_user_id = auth.uid();
  return r;
end $$;
revoke all on function public.dj_my_settings() from public, anon;
grant execute on function public.dj_my_settings() to authenticated;

-- A new calendar link (the old one stops working at once).
create or replace function public.dj_rotate_calendar_token()
returns uuid language plpgsql security definer set search_path = public as $$
declare t uuid := gen_random_uuid();
begin
  perform public.dj_my_settings();
  update public.dj_settings set calendar_token = t where owner_user_id = auth.uid();
  return t;
end $$;
revoke all on function public.dj_rotate_calendar_token() from public, anon;
grant execute on function public.dj_rotate_calendar_token() to authenticated;

create table public.dj_invoices (
  id             uuid primary key default gen_random_uuid(),
  owner_user_id  uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  booking_id     uuid references public.dj_bookings(id) on delete set null,
  contact_id     uuid references public.dj_contacts(id) on delete set null,
  invoice_no     text not null,
  status         text not null default 'draft' check (status in ('draft','sent','paid','void')),
  issue_date     date not null default current_date,
  due_date       date,
  bill_to_name   text,
  bill_to_email  text,
  bill_to_address text,
  event_name     text,
  event_date     date,
  lines          jsonb not null default '[]' check (jsonb_typeof(lines) = 'array'),
  notes          text,
  public_token   uuid not null default gen_random_uuid(),
  sent_at        timestamptz,
  sent_to        text,
  viewed_at      timestamptz,
  paid_at        timestamptz,
  created_at     timestamptz not null default now(),
  updated_at     timestamptz not null default now(),
  deleted_at     timestamptz
);
create unique index dj_invoices_owner_no on public.dj_invoices (owner_user_id, invoice_no);
create unique index dj_invoices_token on public.dj_invoices (public_token);
create index dj_invoices_booking on public.dj_invoices (booking_id);
create trigger dj_invoices_guard before insert or update on public.dj_invoices
  for each row execute function public.dj_child_guard();
create trigger dj_invoices_stamp before update on public.dj_invoices
  for each row execute function public.dj_owner_stamp();
alter table public.dj_invoices enable row level security;
create policy dj_invoices_owner on public.dj_invoices for all to authenticated
  using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist());

create or replace function public.dj_next_invoice_no()
returns text language plpgsql security definer set search_path = public as $$
declare s public.dj_settings; n text;
begin
  perform public.dj_my_settings();
  loop
    update public.dj_settings set next_invoice_seq = next_invoice_seq + 1
     where owner_user_id = auth.uid() returning * into s;
    n := s.invoice_prefix || '-' || lpad((s.next_invoice_seq - 1)::text, 4, '0');
    exit when not exists (select 1 from public.dj_invoices where owner_user_id = auth.uid() and invoice_no = n);
  end loop;
  return n;
end $$;
revoke all on function public.dj_next_invoice_no() from public, anon;
grant execute on function public.dj_next_invoice_no() to authenticated;

revoke all on public.dj_contacts, public.dj_booking_files, public.dj_settings, public.dj_invoices from anon;

notify pgrst, 'reload schema';

commit;
