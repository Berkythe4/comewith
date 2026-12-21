-- 282_dj_invoice_sending.sql
--
-- Sending an artist's invoice the way the back end sends Come With's: a CC, a subject, a saved default message,
-- a logged reminder, files riding along with the PDF, and payments recorded against a particular invoice.
--
-- * dj_settings.send_cc / send_subject / send_message: the artist's defaults. {no} {event} {name} {amount} {due}
--   are filled in by dj-invoice. Null = the built-in wording.
-- * dj_invoice_sends: every email that went out (first send AND each reminder). Written ONLY by dj-invoice
--   (service role); the artist reads their own. A reminder is "a send after the first", not a separate state.
-- * dj_invoice_attachments: row present = that file rides along with the invoice email (same rule as the back
--   end's invoice_attachments, 247). Points at one of the artist's own dj_booking_files.
-- * dj_booking_payments.invoice_id already exists (279). "Record payment" on an invoice sets it, so a booking with a
--   deposit invoice and a balance invoice knows which payment paid which. Partial is DERIVED (paid > 0, balance > 0),
--   never a stored status.

begin;

alter table public.dj_settings
  add column if not exists send_cc text,
  add column if not exists send_subject text,
  add column if not exists send_message text;

create table public.dj_invoice_sends (
  id            uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null references public.profiles(id) on delete cascade,
  invoice_id    uuid not null references public.dj_invoices(id) on delete cascade,
  kind          text not null check (kind in ('sent', 'reminder')),
  sent_to       text not null,
  cc            text,
  subject       text,
  attachments   int not null default 0,
  sent_at       timestamptz not null default now()
);
create index dj_invoice_sends_inv on public.dj_invoice_sends (invoice_id, sent_at);
alter table public.dj_invoice_sends enable row level security;
create policy dj_invoice_sends_read on public.dj_invoice_sends for select to authenticated using (owner_user_id = auth.uid());
revoke all on public.dj_invoice_sends from anon;
revoke insert, update, delete on public.dj_invoice_sends from authenticated;

create table public.dj_invoice_attachments (
  id            uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  invoice_id    uuid not null references public.dj_invoices(id) on delete cascade,
  file_id       uuid not null references public.dj_booking_files(id) on delete cascade,
  created_at    timestamptz not null default now(),
  unique (invoice_id, file_id)
);
alter table public.dj_invoice_attachments enable row level security;
-- Both ends must be the artist's own: their invoice, their file.
create policy dj_invoice_attachments_owner on public.dj_invoice_attachments for all to authenticated
  using (owner_user_id = auth.uid())
  with check (owner_user_id = auth.uid()
    and exists (select 1 from public.dj_invoices i where i.id = invoice_id and i.owner_user_id = auth.uid())
    and exists (select 1 from public.dj_booking_files f where f.id = file_id and f.owner_user_id = auth.uid()));
revoke all on public.dj_invoice_attachments from anon;

create index if not exists dj_booking_payments_invoice on public.dj_booking_payments (invoice_id);

notify pgrst, 'reload schema';

commit;
