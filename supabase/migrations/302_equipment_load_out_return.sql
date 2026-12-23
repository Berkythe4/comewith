-- 302: gear at an event is confirmed three times - loaded in, loaded out, returned - with who and when,
-- and anything missing or damaged is reported against the event and follows the item into the inventory.
begin;
set local lock_timeout = '10s';
alter table public.equipment_usage
  add column if not exists loaded_by uuid references public.profiles(id) on delete set null,
  add column if not exists loaded_out_at timestamptz,
  add column if not exists loaded_out_by uuid references public.profiles(id) on delete set null,
  add column if not exists returned_at timestamptz,
  add column if not exists returned_by uuid references public.profiles(id) on delete set null,
  add column if not exists issue text check (issue in ('missing', 'damaged')),
  add column if not exists issue_note text;
-- One row per item per event (0 duplicates on 2026-12-23), so assigning twice cannot double-count.
alter table public.equipment_usage add constraint equipment_usage_event_item_key unique (event_id, equipment_id);

alter table public.equipment_inventory drop constraint equipment_inventory_status_check;
alter table public.equipment_inventory add constraint equipment_inventory_status_check
  check (status in ('available', 'rented', 'maintenance', 'missing', 'retired', 'wishlist'));

-- Who ticked it is stamped here, never sent by the browser.
create or replace function public.equipment_usage_stamp() returns trigger
language plpgsql security invoker set search_path = public as $$
begin
  if tg_op = 'INSERT' or new.loaded_at is distinct from old.loaded_at then
    new.loaded_by := case when new.loaded_at is not null then auth.uid() end; end if;
  if tg_op = 'INSERT' or new.loaded_out_at is distinct from old.loaded_out_at then
    new.loaded_out_by := case when new.loaded_out_at is not null then auth.uid() end; end if;
  if tg_op = 'INSERT' or new.returned_at is distinct from old.returned_at then
    new.returned_by := case when new.returned_at is not null then auth.uid() end; end if;
  return new;
end $$;
drop trigger if exists equipment_usage_stamp on public.equipment_usage;
create trigger equipment_usage_stamp before insert or update on public.equipment_usage
  for each row execute function public.equipment_usage_stamp();

-- p_issue: 'missing', 'damaged', or null to clear a report. Runs as the caller, so RLS decides who may.
create or replace function public.equipment_report_issue(p_usage uuid, p_issue text, p_note text default null) returns void
language plpgsql security invoker set search_path = public as $$
declare u record; v_was text;
begin
  select eu.id, eu.equipment_id, eu.issue, e.name, e.event_date into u
    from public.equipment_usage eu left join public.events e on e.id = eu.event_id where eu.id = p_usage;
  if u.id is null then raise exception 'That item is not on this event'; end if;
  v_was := case u.issue when 'missing' then 'missing' when 'damaged' then 'maintenance' end;
  update public.equipment_usage
     set issue = p_issue, issue_note = case when p_issue is null then null else nullif(btrim(p_note), '') end,
         returned_at = case when p_issue = 'missing' then null when p_issue = 'damaged' then coalesce(returned_at, now()) else returned_at end
   where id = p_usage;
  update public.equipment_inventory i
     set status = case when p_issue = 'missing' then 'missing' when p_issue = 'damaged' then 'maintenance'
                       when i.status = v_was then 'available' else i.status end,
         notes = case when p_issue is null then i.notes
                      else upper(p_issue) || ' at ' || coalesce(u.name, 'an event') || coalesce(' ' || u.event_date, '') || coalesce(': ' || nullif(btrim(p_note), ''), '') || '. ' || coalesce(i.notes, '') end
   where i.id = u.equipment_id and i.status not in ('retired', 'wishlist');
end $$;
revoke all on function public.equipment_report_issue(uuid, text, text) from public, anon;
grant execute on function public.equipment_report_issue(uuid, text, text) to authenticated;
revoke all on function public.equipment_usage_stamp() from public, anon;
commit;
