-- 319_dj_email_app.sql
-- Keith, 2026-12-30 (asked for with Kristen's export request): email people straight from the booking tool, through the
-- artist's OWN mail. They say once which mail they use; every ✉ then opens a filled-in message there. Nothing is sent by
-- us and no mailbox is connected. Codes = MAIL_APPS in assets/dj-share.js. Null = not asked yet. Additive.
-- 316 is held by the parked branch filming-editing-316.
begin;
alter table public.dj_settings
  add column if not exists email_app text,
  add column if not exists email_from text;
alter table public.dj_settings drop constraint if exists dj_settings_email_app_check;
alter table public.dj_settings add constraint dj_settings_email_app_check
  check (email_app in ('gmail', 'outlook', 'office365', 'yahoo', 'device'));
alter table public.dj_settings drop constraint if exists dj_settings_email_from_check;
alter table public.dj_settings add constraint dj_settings_email_from_check
  check (email_from ~ '^[^\s@]+@[^\s@]+\.[^\s@]+$' and length(email_from) <= 200);
comment on column public.dj_settings.email_app is 'Which mail the ✉ buttons open (MAIL_APPS in assets/dj-share.js). Null = ask first.';
comment on column public.dj_settings.email_from is 'Optional: which Gmail account to open, for people signed in to several.';
commit;
