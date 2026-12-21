-- 285_dj_dispute_reason.sql
-- "Not received" takes a reason code (284's dispute_reason), and a payment the ARTIST confirms or disputes is logged as
-- the artist's change, not Come With's: dj_confirm_payment raises dj.cw_sync to get past the guard's freeze, so it now
-- also sets dj.by_artist, which dj_log_activity reads. The 3-argument form is replaced by a 4-argument one whose new
-- p_reason defaults to null, so a call with named p_payment/p_received/p_note keeps working.
begin;
drop function if exists public.dj_confirm_payment(uuid, boolean, text);
create or replace function public.dj_confirm_payment(p_payment uuid, p_received boolean, p_note text default null, p_reason text default null)
returns text language plpgsql security definer set search_path = public as $$
declare p public.dj_booking_payments%rowtype; v_total numeric; v_conf numeric; v_name text;
begin
  select * into p from public.dj_booking_payments where id = p_payment and owner_user_id = auth.uid();
  if p.id is null then raise exception 'payment not found'; end if;
  perform set_config('dj.cw_sync', 'on', true);   -- the guard would otherwise freeze these columns too
  perform set_config('dj.by_artist', 'on', true); -- ...but the history must show the ARTIST did this, not Come With
  if p_received then
    update public.dj_booking_payments set confirmed_at = now(), disputed_at = null, dispute_note = null, dispute_reason = null where id = p.id;
    if p.invoice_id is not null then
      select coalesce(sum(round(coalesce((l->>'qty')::numeric, 0) * coalesce((l->>'unit_price')::numeric, 0), 2)), 0) into v_total
        from public.dj_invoices i, jsonb_array_elements(i.lines) l where i.id = p.invoice_id;
      select coalesce(sum(amount), 0) into v_conf from public.dj_booking_payments where invoice_id = p.invoice_id and confirmed_at is not null;
      if v_total > 0 and v_conf >= v_total then
        update public.dj_invoices set status = 'paid', paid_at = now() where id = p.invoice_id and status in ('draft', 'sent');
      end if;
    end if;
    perform set_config('dj.cw_sync', '', true); perform set_config('dj.by_artist', '', true);
    return 'confirmed';
  end if;
  update public.dj_booking_payments set confirmed_at = null, disputed_at = now(), dispute_note = nullif(btrim(p_note), ''),
         dispute_reason = case when p_reason in ('nothing_arrived', 'wrong_amount', 'other') then p_reason end where id = p.id;
  if p.cw_expense_id is not null then
    select a.display_name into v_name from public.actors a where a.user_id = auth.uid() and a.deleted_at is null order by a.created_at limit 1;
    update public.expenses
       set verified_at = null,
           description = concat_ws(E'\n', description, format('[%s] %s says this payment was NOT received (%s)%s', to_char(now(), 'YYYY-MM-DD'),
                                   coalesce(v_name, 'The artist'), case p_reason when 'wrong_amount' then 'wrong amount' when 'nothing_arrived' then 'nothing arrived' else 'other' end,
                                   coalesce(': ' || nullif(btrim(p_note), ''), '.')))
     where id = p.cw_expense_id;
  end if;
  perform set_config('dj.cw_sync', '', true); perform set_config('dj.by_artist', '', true);
  return 'disputed';
end $$;
revoke all on function public.dj_confirm_payment(uuid, boolean, text, text) from public, anon;
grant execute on function public.dj_confirm_payment(uuid, boolean, text, text) to authenticated;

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
          (coalesce(current_setting('dj.cw_sync', true), '') = 'on' and coalesce(current_setting('dj.by_artist', true), '') <> 'on')
          or (auth.uid() is not null and auth.uid() <> (r ->> 'owner_user_id')::uuid));
  return null;
exception when others then
  raise warning 'dj_log_activity skipped: %', sqlerrm;  -- the history must never block the change it records
  return null;
end $$;

notify pgrst, 'reload schema';
commit;
