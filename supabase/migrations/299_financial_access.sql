-- 299: who sees money is a per-person setting, enforced here and not in the menus.
--   profiles.financial_access: 'all' (every report, company rows included), 'released' (the old
--   staff rule: only events whose financials are released), 'none' (no money at all).
--   master_admin is always 'all'. A person cannot change their own, nor their own staff_role
--   (which picks their modules) - both were self-editable or would have been.
-- Not covered, because the number lives on an operational row: event_participants.fee,
-- equipment prices, agreement totals, events.quote / expected_revenue, ticket tier prices.
begin;
set local lock_timeout = '10s';

alter table public.profiles add column if not exists financial_access text not null default 'released'
  check (financial_access in ('all', 'released', 'none'));

create or replace function public.financial_access() returns text
language sql stable security definer set search_path = public as $$
  select coalesce((select case when role = 'master_admin' then 'all'
                               when role = 'sub_admin' then financial_access
                               else 'none' end
                     from public.profiles where id = auth.uid() and deleted_at is null), 'none')
$$;
create or replace function public.can_see_financials() returns boolean
language sql stable security definer set search_path = public as $$
  select public.financial_access() = 'all'
$$;
create or replace function public.finance_reader() returns boolean
language sql stable security invoker set search_path = public as $$
  select current_user not in ('anon', 'authenticated') or public.can_see_financials()
$$;
revoke all on function public.financial_access(), public.can_see_financials(), public.finance_reader() from public, anon;
grant execute on function public.financial_access(), public.can_see_financials(), public.finance_reader() to authenticated, service_role;

create or replace function public.can_see_event_financials(p_event_id uuid) returns boolean
language sql stable security definer set search_path = public as $$
  select case public.financial_access()
    when 'all' then true
    when 'released' then p_event_id is not null and exists (
      select 1 from public.events e where e.id = p_event_id and e.financials_released)
    else false end
$$;

-- 'all' opens the money modules (read; the write policies stay master-only); 'none' shuts them.
create or replace function public.user_can_access_module(p_key text) returns boolean
language sql stable security definer set search_path = public as $$
  select case
    when public.is_master_admin() then true
    when not public.is_admin() then false   -- 098: deactivated staff get nothing
    when p_key in ('income', 'expenses', 'pl', 'planning', 'strategy', 'invoices', 'sponsorships', 'data-health')
         and public.financial_access() = 'all' then true
    when p_key in ('income', 'expenses', 'pl', 'planning', 'strategy', 'invoices', 'sponsorships', 'data-health')
         and public.financial_access() = 'none' then false
    else coalesce((
      select m.signed_off
         and m.built
         and not m.master_only
         and coalesce(
               (select uma.access from public.user_module_access uma
                 where uma.user_id = auth.uid() and uma.module_key = p_key),
               case when (select p.staff_role from public.profiles p where p.id = auth.uid()) = any(m.default_roles)
                    then 'grant' else 'revoke' end
             ) = 'grant'
      from public.module_registry m
      where m.key = p_key
    ), false)
  end
$$;

-- Money reports: from "any admin" to "people who see financials".
do $$
declare v text; d text; r record; n int;
begin
  foreach v in array array[
    'v_capital','v_cash_position','v_contractor_1099','v_tax_year','v_owner_funded','v_payables','v_receivables',
    'v_pl_monthly','v_pl_monthly_vs_budget','v_pl_summary','v_plan_monthly','v_plan_offering_unit','v_plan_vs_actual',
    'v_budget_variance','v_event_money','v_event_contribution','v_event_forecast','v_expense_health','v_income_invoiced',
    'v_invoice_line_calc','v_invoice_totals','v_invoices_list','v_ingest_queue','v_pipeline','v_equipment_roi',
    'v_data_health','v_data_health_raw','v_data_health_summary','v_kpi_changed','v_kpi_computed','v_kpi_content_recent',
    'v_kpi_dashboard','v_kpi_event_series','v_kpi_prior','v_kpi_targets_current','v_metric_latest','v_metric_prior']
  loop
    d := rtrim(rtrim(pg_get_viewdef(('public.' || v)::regclass)), ';');
    if d !~ 'internal_reader\(\)\s*(AS internal_reader)?\s*$' then raise exception '% is not gated the way 298 left it', v; end if;
    execute format('create or replace view public.%I as select q.* from (%s) q where public.finance_reader()', v, d);
  end loop;

  -- Money tables whose only policy was "any admin".
  foreach v in array array['budget_lines','capital_contributions','invoices','invoice_lines','invoice_payments',
    'invoice_events','invoice_attachments','invoice_counters','invoice_counters_ledger','plan_offerings','plan_offering_lines',
    'plan_overrides','plan_versions','plan_volumes','kpi_targets','ingest_queue','ingest_runs','data_health_runs','data_health_waivers']
  loop
    n := 0;
    for r in select policyname from pg_policies where schemaname = 'public' and tablename = v loop
      execute format('drop policy %I on public.%I', r.policyname, v); n := n + 1;
    end loop;
    if n <> 1 then raise exception '% had % policies, expected 1', v, n; end if;
    execute format('create policy "People who see financials" on public.%I for all using (public.can_see_financials()) with check (public.can_see_financials())', v);
  end loop;
end $$;

-- Daily snapshots mix follower counts with computed revenue (source = computed).
drop policy "Admins can manage metric_snapshots" on public.metric_snapshots;
create policy "Admins manage metric_snapshots, money needs financial access" on public.metric_snapshots for all
  using (public.is_admin() and (source is distinct from 'computed' or public.can_see_financials()))
  with check (public.is_admin() and (source is distinct from 'computed' or public.can_see_financials()));

create policy "Financial viewers read owner advances" on public.owner_advances for select using (public.can_see_financials());
create policy "Financial viewers read mileage" on public.mileage for select using (public.can_see_financials());

drop policy "Admins can manage receipts" on storage.objects;
create policy "Financial viewers manage receipts" on storage.objects for all
  using (bucket_id = 'receipts' and public.can_see_financials()) with check (bucket_id = 'receipts' and public.can_see_financials());
drop policy "Admins can read invoices" on storage.objects;
create policy "Financial viewers read invoices" on storage.objects for select
  using (bucket_id = 'invoices' and public.can_see_financials());

drop policy "Users can update own profile" on public.profiles;
create policy "Users can update own profile" on public.profiles for update
  using (auth.uid() = id)
  with check (
    auth.uid() = id and exists (
      select 1 from public.profiles p where p.id = auth.uid()
         and p.role = profiles.role
         and p.deleted_at is not distinct from profiles.deleted_at
         and p.is_owner is not distinct from profiles.is_owner
         and p.staff_role is not distinct from profiles.staff_role
         and p.financial_access = profiles.financial_access));

commit;
