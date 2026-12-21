-- 287_dj_ext_calendars.sql
-- Keith, 2026-12-21: let an artist bring their own calendars (Google / Apple / Outlook) into the booking tool
-- "since that does not have any red tape". Each is the calendar's private iCal/ICS link, which the artist copies
-- from their calendar's settings. Stored in their OWN dj_settings row (owner-only RLS, anon-revoked since 278)
-- and read only by the dj-ext-calendar function for that same signed-in user. Additive.
begin;
alter table public.dj_settings
  add column if not exists ext_calendars jsonb not null default '[]'::jsonb;
alter table public.dj_settings drop constraint if exists dj_settings_ext_calendars_shape;
alter table public.dj_settings add constraint dj_settings_ext_calendars_shape
  check (jsonb_typeof(ext_calendars) = 'array' and jsonb_array_length(ext_calendars) <= 5);
comment on column public.dj_settings.ext_calendars is
  'Artist''s own calendars shown in the tool: [{label, url}] (private iCal links, max 5). Read only by dj-ext-calendar for the owner.';
commit;
