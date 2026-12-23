-- 298: close every read/write hole a non-admin login (or no login) had.
--   1. Reporting views run as their owner and were granted to `authenticated`, so ANY signed-in
--      account (a radio listener, a DJ) could read the P&L, cash, capital, 1099s, invoices.
--      Each is wrapped in internal_reader(). Same columns, same rows for admins, cron, service role.
--   2. Writes through views are revoked: an updatable owner-run view bypasses RLS, and anon held
--      insert/update/delete on v_public_artists, v_public_link_pages and v_public_survey.
--   3. equipment_inventory public read dropped (prices, notes). No public page reads it.
--   4. mv_cross_event_kpis (event revenue / net) revoked: a matview cannot have RLS.
--   5. agreement_links "anyone can read" dropped: it lists every signing token.
--      A client still reads the links on their own agreements.
--   6. A user editing their own profile cannot clear their own deactivation or set is_owner.
begin;
set local lock_timeout = '10s';

-- current_user is the caller's role inside a view, and the owner inside a definer function or cron.
create or replace function public.internal_reader() returns boolean
language sql stable security invoker set search_path = public as $$
  select current_user not in ('anon', 'authenticated') or public.is_admin()
$$;
revoke all on function public.internal_reader() from public, anon;
grant execute on function public.internal_reader() to authenticated, service_role;

do $$
declare r record; d text; n int := 0;
begin
  for r in
    select c.oid, c.relname from pg_class c
     where c.relnamespace = 'public'::regnamespace and c.relkind = 'v'
       and coalesce(c.reloptions::text, '') not like '%security_invoker=true%'
       and c.relname not like 'v_public_%'
       and c.relname not in ('v_artist_gigs', 'v_artist_content')
       and pg_get_viewdef(c.oid) not like '%internal_reader()%'
     order by c.relname
  loop
    d := rtrim(rtrim(pg_get_viewdef(r.oid)), ';');
    execute format('create or replace view public.%I as select q.* from (%s) q where public.internal_reader()', r.relname, d);
    n := n + 1;
  end loop;
  raise notice 'gated % views', n;
  if n < 45 then raise exception 'expected 45+ views, gated %', n; end if;

  for r in select c.relname from pg_class c
            where c.relnamespace = 'public'::regnamespace and c.relkind in ('v', 'm')
  loop
    execute format('revoke insert, update, delete, truncate, references, trigger on public.%I from public, anon, authenticated', r.relname);
  end loop;
end $$;

revoke all on public.mv_cross_event_kpis from public, anon, authenticated;

drop policy if exists "Public can read available equipment" on public.equipment_inventory;
drop policy if exists "Anyone can read agreement link by token" on public.agreement_links;
-- customer_portal.html embeds a client's own links; agreements' RLS decides whose those are.
create policy "Clients read links to their own agreements" on public.agreement_links for select to authenticated
  using (exists (select 1 from public.agreements a where a.id = agreement_links.agreement_id));

drop policy if exists "Users can update own profile" on public.profiles;
create policy "Users can update own profile" on public.profiles for update
  using (auth.uid() = id)
  with check (
    auth.uid() = id
    and role = (select p.role from public.profiles p where p.id = auth.uid())
    and deleted_at is not distinct from (select p.deleted_at from public.profiles p where p.id = auth.uid())
    and is_owner is not distinct from (select p.is_owner from public.profiles p where p.id = auth.uid())
  );

commit;
