-- 261: the nightly autolink knows the Consulting ledger.
--
-- autolink_data() (181, run nightly at 07:00 UTC by cron `data-health-nightly`)
-- re-files every event-linked expense and income row onto the ledger its event's
-- series implies. Its rule predates 244 and knew two ledgers: Dance Infusion, else
-- Come With. So at 07:00 on 2026-11-17, the first night after 244-248, it moved all
-- of Hulaween's costs (21 rows, $1,309.99) and income (8 rows, $2,301.24) from
-- `consulting` back to `come_with`, and has held them there every night since.
-- Consulting's P&L has been empty; Come With's has carried a sole proprietorship's
-- books.
--
-- The rule now mirrors ledgerForSeries() in dashboard.html exactly
-- (/dance infusion/i -> dance_infusion, /consulting/i -> consulting, else come_with).
-- CLAUDE.md: "Add a ledger = audit every select that writes one" - this was the
-- writer that audit missed. CREATE OR REPLACE keeps the existing grants.

begin;

CREATE OR REPLACE FUNCTION public.autolink_data(p_apply boolean DEFAULT false, p_source text DEFAULT 'manual'::text)
 RETURNS jsonb
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
declare
  r_roles int := 0; r_donor int := 0; r_guest int := 0;
  r_vend  int := 0; r_alias int := 0; r_ledger_x int := 0; r_ledger_i int := 0;
  v_sum jsonb; v_id uuid;
begin
  -- 183: SECURITY DEFINER functions are executable by PUBLIC unless somebody
  -- says otherwise, and `authenticated` on this project includes every radio
  -- listener account. Without this, any signed-in listener could rewrite the
  -- actor graph. auth.uid() is null for pg_cron and the service role, which is
  -- how the nightly job still runs - the same exemption 140 makes for
  -- break-glass repair.
  if auth.uid() is not null and not public.is_master_admin() then
    raise exception 'autolink_data is master_admin only' using errcode = '42501';
  end if;

  -- `on commit drop` only fires at COMMIT, so calling this twice inside one
  -- transaction - dry run then apply, which is exactly how the dashboard button
  -- works - collided on the second call. Drop first.
  drop table if exists _roles;
  drop table if exists _donor;
  drop table if exists _guest;
  drop table if exists _vend;
  drop table if exists _alias;

  -- ---- a. roles implied by relationships that already exist ----------------
  create temp table _roles on commit drop as
  select distinct a.id as actor_id, v.role
    from public.actors a
    cross join lateral (values
      ('vendor',        exists (select 1 from public.expenses x where x.vendor_actor_id = a.id and x.deleted_at is null)),
      ('customer',      exists (select 1 from public.income i where i.actor_id = a.id and i.deleted_at is null)),
      ('artist',        exists (select 1 from public.event_participants p where p.actor_id = a.id)),
      ('sponsor',       exists (select 1 from public.sponsorships s where s.actor_id = a.id)),
      ('venue_contact', exists (select 1 from public.venues n where n.actor_id = a.id and n.deleted_at is null)),
      ('donor',         exists (select 1 from public.third_party_donations d where d.actor_id = a.id))
    ) as v(role, hit)
   where a.deleted_at is null and v.hit
     and not exists (select 1 from public.actor_roles r
                      where r.actor_id = a.id and r.active);
  select count(*) into r_roles from _roles;

  -- ---- b. donations -> actor, exact display name ---------------------------
  create temp table _donor on commit drop as
  select d.id, a.id as actor_id
    from public.third_party_donations d
    join public.actors a on a.deleted_at is null
     and lower(btrim(a.display_name)) = lower(btrim(d.donor_name))
   where d.actor_id is null and coalesce(d.donor_name, '') <> '';
  select count(*) into r_donor from _donor;

  -- ---- c. guests -> actor, exact email -------------------------------------
  create temp table _guest on commit drop as
  select g.id, (select a.id from public.actors a
                 where a.deleted_at is null and lower(a.email) = lower(g.email)
                 order by a.created_at limit 1) as actor_id
    from public.guests g
   where g.deleted_at is null and g.actor_id is null and coalesce(g.email, '') <> ''
     and exists (select 1 from public.actors a
                  where a.deleted_at is null and lower(a.email) = lower(g.email));
  select count(*) into r_guest from _guest;

  -- ---- d. expense vendor string -> actor, exact name then hand-written alias
  create temp table _vend on commit drop as
  select x.id, a.id as actor_id, 'exact'::text as how
    from public.expenses x
    join public.actors a on a.deleted_at is null
     and lower(btrim(a.display_name)) = lower(btrim(x.vendor))
   where x.deleted_at is null and x.vendor_actor_id is null and not x.payee_na
     and coalesce(x.vendor, '') <> '';
  select count(*) into r_vend from _vend;

  create temp table _alias on commit drop as
  select x.id, va.actor_id, 'alias'::text as how
    from public.expenses x
    join public.vendor_aliases va
      on lower(btrim(x.vendor)) like lower(va.pattern) || '%'
   where x.deleted_at is null and x.vendor_actor_id is null and not x.payee_na
     and coalesce(x.vendor, '') <> ''
     and not exists (select 1 from _vend v where v.id = x.id);
  select count(*) into r_alias from _alias;

  -- ---- e. ledger follows the event it is filed against ---------------------
  select count(*) into r_ledger_x
    from public.expenses x join public.events e on e.id = x.event_id
   where x.deleted_at is null and e.deleted_at is null
     and x.ledger is distinct from (case when e.series ilike '%dance infusion%' then 'dance_infusion' when e.series ilike '%consulting%' then 'consulting' else 'come_with' end);
  select count(*) into r_ledger_i
    from public.income i join public.events e on e.id = i.event_id
   where i.deleted_at is null and e.deleted_at is null
     and i.ledger is distinct from (case when e.series ilike '%dance infusion%' then 'dance_infusion' when e.series ilike '%consulting%' then 'consulting' else 'come_with' end);

  if p_apply then
    insert into public.actor_roles (actor_id, role, active)
    select actor_id, role, true from _roles
    on conflict do nothing;

    update public.third_party_donations d set actor_id = s.actor_id
      from _donor s where d.id = s.id;

    update public.guests g set actor_id = s.actor_id
      from _guest s where g.id = s.id and s.actor_id is not null;

    update public.expenses x set vendor_actor_id = s.actor_id
      from _vend s where x.id = s.id;
    update public.expenses x set vendor_actor_id = s.actor_id
      from _alias s where x.id = s.id;

    update public.expenses x
       set ledger = case when e.series ilike '%dance infusion%' then 'dance_infusion' when e.series ilike '%consulting%' then 'consulting' else 'come_with' end
      from public.events e
     where e.id = x.event_id and x.deleted_at is null and e.deleted_at is null
       and x.ledger is distinct from (case when e.series ilike '%dance infusion%' then 'dance_infusion' when e.series ilike '%consulting%' then 'consulting' else 'come_with' end);
    update public.income i
       set ledger = case when e.series ilike '%dance infusion%' then 'dance_infusion' when e.series ilike '%consulting%' then 'consulting' else 'come_with' end
      from public.events e
     where e.id = i.event_id and i.deleted_at is null and e.deleted_at is null
       and i.ledger is distinct from (case when e.series ilike '%dance infusion%' then 'dance_infusion' when e.series ilike '%consulting%' then 'consulting' else 'come_with' end);
  end if;

  v_sum := jsonb_build_object(
    'actor_roles_inferred', r_roles,
    'donations_linked',     r_donor,
    'guests_linked',        r_guest,
    'payees_linked_exact',  r_vend,
    'payees_linked_alias',  r_alias,
    'expense_ledger_fixed', r_ledger_x,
    'income_ledger_fixed',  r_ledger_i,
    'total',                r_roles + r_donor + r_guest + r_vend + r_alias + r_ledger_x + r_ledger_i);

  insert into public.data_health_runs (kind, source, total, summary, note)
  values (case when p_apply then 'autolink' else 'autolink_dry' end, p_source,
          (v_sum->>'total')::int, v_sum,
          case when p_apply then 'applied' else 'dry run - nothing was changed' end)
  returning id into v_id;

  return v_sum || jsonb_build_object('run_id', v_id, 'applied', p_apply);
end $function$;

-- Put Consulting's rows back now rather than waiting for tonight's run.
do $$
declare n int;
begin
  update public.expenses x set ledger = 'consulting'
    from public.events e
   where e.id = x.event_id and x.deleted_at is null and e.deleted_at is null
     and e.series ilike '%consulting%' and x.ledger is distinct from 'consulting';
  get diagnostics n = row_count;
  if n <> 21 then raise exception 'expected 21 Consulting expense rows, got %', n; end if;

  update public.income i set ledger = 'consulting'
    from public.events e
   where e.id = i.event_id and i.deleted_at is null and e.deleted_at is null
     and e.series ilike '%consulting%' and i.ledger is distinct from 'consulting';
  get diagnostics n = row_count;
  if n <> 8 then raise exception 'expected 8 Consulting income rows, got %', n; end if;

  -- the function, run as a report, must now find nothing to move
  if (public.autolink_data(false, 'migration-261')->>'expense_ledger_fixed')::int <> 0
  or (public.autolink_data(false, 'migration-261')->>'income_ledger_fixed')::int <> 0
    then raise exception 'autolink still disagrees with the ledgers'; end if;
end $$;

commit;
