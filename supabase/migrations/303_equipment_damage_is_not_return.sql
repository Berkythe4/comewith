-- 303: reporting damage must not mark the item returned (302 did): gear that breaks mid-show still has to come back.
begin;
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
         returned_at = case when p_issue = 'missing' then null else returned_at end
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
commit;
