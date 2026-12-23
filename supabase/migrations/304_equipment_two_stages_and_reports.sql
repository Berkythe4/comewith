-- 304: two stages, not three (Keith, 2026-12-23). LOAD OUT = leaving for the show (loaded_out_at),
-- LOAD IN = back home (returned_at). The old loaded_at ticks meant "loaded for the show", so they become
-- load-outs. loaded_at / loaded_by stay as history and nothing writes them any more.
-- Damage / missing reports become rows of their own, tagged to the event, and survive being resolved.
begin;
set local lock_timeout = '10s';
alter table public.equipment_usage disable trigger equipment_usage_stamp;
update public.equipment_usage set loaded_out_at = loaded_at, loaded_out_by = loaded_by
 where loaded_at is not null and loaded_out_at is null;
alter table public.equipment_usage enable trigger equipment_usage_stamp;
comment on column public.equipment_usage.loaded_at is 'DEPRECATED (304): copied to loaded_out_at. Do not read or write.';
comment on column public.equipment_usage.loaded_out_at is 'LOAD OUT: left for the show.';
comment on column public.equipment_usage.returned_at is 'LOAD IN: back from the show.';

create table public.equipment_reports (
  id uuid primary key default gen_random_uuid(),
  equipment_id uuid not null references public.equipment_inventory(id) on delete cascade,
  event_id uuid references public.events(id) on delete set null,
  usage_id uuid references public.equipment_usage(id) on delete set null,
  kind text not null check (kind in ('damaged', 'missing')),
  note text,
  out_of_service boolean not null default true,
  repair_cost numeric check (repair_cost >= 0),
  status_before text,
  reported_at timestamptz not null default now(),
  reported_by uuid default auth.uid() references public.profiles(id) on delete set null,
  resolved_at timestamptz,
  resolved_by uuid references public.profiles(id) on delete set null,
  resolution text
);
create index equipment_reports_event_idx on public.equipment_reports(event_id);
create index equipment_reports_equipment_idx on public.equipment_reports(equipment_id);
create unique index equipment_reports_one_open on public.equipment_reports(usage_id) where resolved_at is null;
alter table public.equipment_reports enable row level security;
create policy "Equipment reports module access" on public.equipment_reports for all
  using (public.user_can_access_module('equipment') or public.can_use_events_module())
  with check (public.user_can_access_module('equipment') or public.can_use_events_module());
revoke all on public.equipment_reports from anon;

-- Closes a report and puts the item back to the status it had, unless someone has since changed it
-- or another open report still holds it.
create or replace function public.equipment_resolve_report(p_report uuid, p_note text default null) returns void
language plpgsql security invoker set search_path = public as $$
declare r public.equipment_reports;
begin
  update public.equipment_reports set resolved_at = now(), resolved_by = auth.uid(), resolution = nullif(btrim(p_note), '')
   where id = p_report and resolved_at is null returning * into r;
  if r.id is null then raise exception 'That report is not open'; end if;
  update public.equipment_usage set issue = null, issue_note = null where id = r.usage_id;
  update public.equipment_inventory i set status = coalesce(r.status_before, 'available')
   where i.id = r.equipment_id
     and i.status = case when r.kind = 'missing' then 'missing' when r.out_of_service then 'maintenance' end
     and not exists (select 1 from public.equipment_reports o where o.equipment_id = i.id and o.resolved_at is null
                      and (o.kind = 'missing' or o.out_of_service));
end $$;

drop function public.equipment_report_issue(uuid, text, text);
-- p_issue null = resolve. Reporting again on the same assignment edits its open report.
create function public.equipment_report_issue(p_usage uuid, p_issue text, p_note text default null,
  p_cost numeric default null, p_out_of_service boolean default true) returns void
language plpgsql security invoker set search_path = public as $$
declare u public.equipment_usage; r public.equipment_reports; v_status text;
begin
  select * into u from public.equipment_usage where id = p_usage;
  if u.id is null then raise exception 'That item is not on this event'; end if;
  select * into r from public.equipment_reports where usage_id = p_usage and resolved_at is null;
  if p_issue is null then
    if r.id is not null then perform public.equipment_resolve_report(r.id, p_note); end if;
    return;
  end if;
  select status into v_status from public.equipment_inventory where id = u.equipment_id;
  if r.id is null then
    insert into public.equipment_reports (equipment_id, event_id, usage_id, kind, note, out_of_service, repair_cost, status_before, reported_by)
    values (u.equipment_id, u.event_id, u.id, p_issue, nullif(btrim(p_note), ''), p_issue = 'missing' or p_out_of_service, p_cost,
            case when v_status in ('missing', 'maintenance') and exists (select 1 from public.equipment_reports o where o.equipment_id = u.equipment_id and o.resolved_at is null) then 'available' else v_status end,
            auth.uid());
  else
    update public.equipment_reports set kind = p_issue, note = nullif(btrim(p_note), ''), repair_cost = p_cost,
           out_of_service = p_issue = 'missing' or p_out_of_service where id = r.id;
    v_status := coalesce(r.status_before, v_status);
  end if;
  update public.equipment_usage set issue = p_issue, issue_note = nullif(btrim(p_note), ''),
         returned_at = case when p_issue = 'missing' then null else returned_at end where id = p_usage;
  update public.equipment_inventory
     set status = case when p_issue = 'missing' then 'missing' when p_out_of_service then 'maintenance' else v_status end
   where id = u.equipment_id and status not in ('retired', 'wishlist');
end $$;
revoke all on function public.equipment_report_issue(uuid, text, text, numeric, boolean) from public, anon;
revoke all on function public.equipment_resolve_report(uuid, text) from public, anon;
grant execute on function public.equipment_report_issue(uuid, text, text, numeric, boolean) to authenticated;
grant execute on function public.equipment_resolve_report(uuid, text) to authenticated;
commit;
