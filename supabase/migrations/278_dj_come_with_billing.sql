-- 278_dj_come_with_billing.sql
--
-- "This is a bill to Come With" fills the invoice's Bill to with Come With's own billing details. invoice_settings
-- is master-only (bank details live there), so an artist gets ONLY the three bill-to fields through
-- dj_come_with_billing(): name (legal name if set), email, address. Nothing else from that row, and nothing at all
-- unless the caller is an artist.
--
-- Also corrects KB-0001 (Berky -> Come With, Refuge Halloween): it was filed with Come With correctly on
-- 2026-12-21 but kept Frick Frack BlackJack's name and email on its face, because the switch did not touch the
-- bill-to fields. Nothing was emailed (sent_to = 'Come With (filed in its books)').

begin;

create or replace function public.dj_come_with_billing()
returns table (bill_to_name text, bill_to_email text, bill_to_address text)
language sql stable security definer set search_path = public as $$
  select coalesce(nullif(btrim(s.biz_legal_name), ''), s.biz_name, 'Come With'), s.biz_email, s.biz_address
    from public.invoice_settings s
   where public.dj_is_artist()
   order by s.updated_at desc nulls last
   limit 1
$$;
revoke all on function public.dj_come_with_billing() from public, anon;
grant execute on function public.dj_come_with_billing() to authenticated;

do $$
declare n int;
begin
  update public.dj_invoices i
     set bill_to_name = b.bill_to_name, bill_to_email = b.bill_to_email, bill_to_address = b.bill_to_address,
         contact_id = (select c.id from public.dj_contacts c where c.owner_user_id = i.owner_user_id and c.deleted_at is null
                         and lower(btrim(c.display_name)) = 'come with' order by c.created_at limit 1)
    from (select coalesce(nullif(btrim(s.biz_legal_name), ''), s.biz_name, 'Come With') bill_to_name, s.biz_email bill_to_email, s.biz_address bill_to_address
            from public.invoice_settings s order by s.updated_at desc nulls last limit 1) b
   where i.id = 'd9ca466f-b330-4e06-9d4b-4734c2e99547' and i.invoice_no = 'KB-0001' and i.to_come_with
     and i.bill_to_name = 'Frick Frack BlackJack';
  get diagnostics n = row_count;
  if n <> 1 then raise exception 'expected to correct 1 invoice, got %', n; end if;
end $$;

notify pgrst, 'reload schema';

commit;
