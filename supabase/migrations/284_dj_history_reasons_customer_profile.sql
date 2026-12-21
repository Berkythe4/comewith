-- 284_dj_history_reasons_customer_profile.sql
--
-- Keith, 2026-12-21: "All changes should be recorded and time stamped and where it makes sense, there should be a set
-- of defined reason codes to say why" - plus a customer on a booking, and a fuller public profile.
--
-- 1. dj_activity: ONE timestamped row per change to an artist's bookings, payments, invoices, costs and contacts,
--    written by trigger (never by the client), with the changed fields old -> new. `by_cw` marks a change Come With's
--    side made (a lineup edit, a paid bill) rather than the artist. Owner-read only.
-- 2. Reason codes, enforced by CHECK so they stay a defined set (the labels live in assets/dj-bookings.js REASONS):
--    dj_bookings.status_reason/status_note (declined, cancelled), dj_invoices.void_reason/void_note,
--    dj_booking_payments.dispute_reason. The activity row carries the code and note of the change it records.
-- 3. dj_bookings.client_contact_id: the CUSTOMER (who pays) when it isn't who booked you. Null = the same person.
-- 4. actors.socials (jsonb: spotify, youtube, bandcamp, mixcloud, beatport, resident_advisor, apple_music), based_in,
--    genres: shown on artist.html via v_public_artists (columns appended, nothing renamed).

begin;

-- ---------------------------------------------------------------- 2. reason codes
alter table public.dj_bookings
  add column if not exists status_reason text check (status_reason in
    ('date_taken','fee_too_low','not_a_fit','too_far','no_response','event_cancelled','promoter_cancelled',
     'artist_cancelled','rescheduled','emergency','other')),
  add column if not exists status_note text,
  add column if not exists client_contact_id uuid references public.dj_contacts(id) on delete set null;
alter table public.dj_invoices
  add column if not exists void_reason text check (void_reason in ('mistake','replaced','gig_cancelled','paid_another_way','other')),
  add column if not exists void_note text;
alter table public.dj_booking_payments
  add column if not exists dispute_reason text check (dispute_reason in ('nothing_arrived','wrong_amount','other'));

-- ---------------------------------------------------------------- 1. history
create table public.dj_activity (
  id            bigint generated always as identity primary key,
  owner_user_id uuid not null references public.profiles(id) on delete cascade,
  at            timestamptz not null default now(),
  entity        text not null check (entity in ('booking','payment','invoice','cost','contact')),
  entity_id     uuid not null,
  booking_id    uuid,
  action        text not null check (action in ('created','updated','deleted')),
  changes       jsonb not null default '{}'::jsonb,
  reason        text,
  note          text,
  by_cw         boolean not null default false
);
create index dj_activity_booking on public.dj_activity (owner_user_id, booking_id, at desc);
create index dj_activity_entity on public.dj_activity (entity_id, at desc);
alter table public.dj_activity enable row level security;
create policy dj_activity_read on public.dj_activity for select to authenticated using (owner_user_id = auth.uid());
revoke all on public.dj_activity from anon;
revoke insert, update, delete on public.dj_activity from authenticated;

create or replace function public.dj_log_activity()
returns trigger language plpgsql security definer set search_path = public as $$
declare
  o jsonb := case when tg_op = 'INSERT' then '{}'::jsonb else to_jsonb(old) end;
  n jsonb := case when tg_op = 'DELETE' then '{}'::jsonb else to_jsonb(new) end;
  r jsonb := case when tg_op = 'DELETE' then o else n end;
  ch jsonb := '{}'::jsonb; k text; act text; ent text := tg_argv[0]; rsn text; nt text;
  skip text[] := array['updated_at','created_at','owner_user_id','actor_id','public_token','calendar_token','lines_hash'];
begin
  if tg_op = 'UPDATE' then
    for k in select jsonb_object_keys(n) loop
      if k <> all(skip) and (o -> k) is distinct from (n -> k) then
        ch := ch || jsonb_build_object(k, jsonb_build_array(o -> k, n -> k));
      end if;
    end loop;
    if ch = '{}'::jsonb then return null; end if;
    -- a soft delete reads as a delete
    act := case when (o ->> 'deleted_at') is null and (n ->> 'deleted_at') is not null then 'deleted' else 'updated' end;
  else
    act := case when tg_op = 'INSERT' then 'created' else 'deleted' end;
  end if;
  -- the reason travels with the change it explains
  if ent = 'booking' and ch ? 'status' then rsn := r ->> 'status_reason'; nt := r ->> 'status_note'; end if;
  if ent = 'invoice' and (r ->> 'status') = 'void' and ch ? 'status' then rsn := r ->> 'void_reason'; nt := r ->> 'void_note'; end if;
  if ent = 'payment' and ch ? 'disputed_at' and (r ->> 'disputed_at') is not null then rsn := r ->> 'dispute_reason'; nt := r ->> 'dispute_note'; end if;
  insert into public.dj_activity (owner_user_id, entity, entity_id, booking_id, action, changes, reason, note, by_cw)
  values ((r ->> 'owner_user_id')::uuid, ent, (r ->> 'id')::uuid,
          case when ent = 'booking' then (r ->> 'id')::uuid else nullif(r ->> 'booking_id', '')::uuid end,
          act, case when tg_op = 'UPDATE' then ch else '{}'::jsonb end, rsn, nt,
          coalesce(current_setting('dj.cw_sync', true), '') = 'on' or (auth.uid() is not null and auth.uid() <> (r ->> 'owner_user_id')::uuid));
  return null;
exception when others then
  raise warning 'dj_log_activity skipped: %', sqlerrm;  -- the history must never block the change it records
  return null;
end $$;
revoke all on function public.dj_log_activity() from public, anon;

create trigger dj_bookings_log after insert or update or delete on public.dj_bookings for each row execute function public.dj_log_activity('booking');
create trigger dj_payments_log after insert or update or delete on public.dj_booking_payments for each row execute function public.dj_log_activity('payment');
create trigger dj_invoices_log after insert or update or delete on public.dj_invoices for each row execute function public.dj_log_activity('invoice');
create trigger dj_costs_log after insert or update or delete on public.dj_costs for each row execute function public.dj_log_activity('cost');
create trigger dj_contacts_log after insert or update or delete on public.dj_contacts for each row execute function public.dj_log_activity('contact');

-- ---------------------------------------------------------------- 4. profile
alter table public.actors
  add column if not exists socials jsonb not null default '{}'::jsonb,
  add column if not exists based_in text,
  add column if not exists genres text;

create or replace view public.v_public_artists as
 select id, display_name, photo_path, bio, instagram, soundcloud, tiktok, website, collective_rank, booking_requests_open,
        socials, based_in, genres
   from actors a
  where public_profile = true and deleted_at is null
  order by collective_rank, display_name;

notify pgrst, 'reload schema';

commit;
