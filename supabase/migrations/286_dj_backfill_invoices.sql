-- 286_dj_backfill_invoices.sql
-- Keith, 2026-12-21: "create invoices associated with the previous 3 payments". His three confirmed payments that
-- pre-date invoicing in the tool get a PAID invoice each, numbered in his own series, linked both ways
-- (dj_booking_payments.invoice_id). Frick Frack and Lost Lands were paid by Come With, so they are bills TO Come With
-- tied to the Come With expense that paid them (cw_expense_id); Hulaween was paid in kind by JSD Drip.
-- Nothing in Come With's books changes. Idempotent: a payment that already has an invoice is skipped.
begin;
do $$
declare uid uuid := (select owner_user_id from public.dj_bookings where id = (select booking_id from public.dj_booking_payments where id = '0e16003b-bd3b-4b62-adf8-839bea79e878'));
        p record; inv uuid; no text; cw record; to_cw boolean;
begin
  perform set_config('request.jwt.claims', json_build_object('sub', uid, 'role', 'authenticated')::text, true);
  select * into cw from public.dj_come_with_billing();
  for p in
    select pay.*, b.event_name, b.event_date, b.venue_name, b.engagement, b.contact_id,
           c.display_name c_name, c.email c_email
      from public.dj_booking_payments pay join public.dj_bookings b on b.id = pay.booking_id
      left join public.dj_contacts c on c.id = b.contact_id
     where pay.id in ('0e16003b-bd3b-4b62-adf8-839bea79e878', 'aaf279da-ffbe-4205-8f09-ce03a853ad32', '7e9eb6fb-df07-4999-99e5-8d8e65a3f3ba')
       and pay.invoice_id is null
     order by pay.paid_on
  loop
    to_cw := p.cw_expense_id is not null;
    no := public.dj_next_invoice_no();
    insert into public.dj_invoices (owner_user_id, booking_id, contact_id, invoice_no, status, issue_date, due_date,
        bill_to_name, bill_to_email, bill_to_address, event_name, event_date, lines, notes, sent_at, sent_to, paid_at,
        to_come_with, cw_expense_id)
    values (uid, p.booking_id, case when to_cw then null else p.contact_id end, no, 'paid', p.event_date, p.paid_on,
        case when to_cw then cw.bill_to_name else p.c_name end, case when to_cw then cw.bill_to_email else p.c_email end,
        case when to_cw then cw.bill_to_address end,
        p.event_name, p.event_date,
        jsonb_build_array(jsonb_build_object(
          'description', case p.engagement when 'dj_set' then 'DJ set' when 'hosting' then 'Hosting' when 'production' then 'Production'
                         when 'live' then 'Live set' else 'Performance' end || ' — ' || concat_ws(' @ ', p.event_name, nullif(p.venue_name, p.event_name)),
          'detail', null, 'qty', 1, 'unit_price', p.amount)),
        'Recorded after the fact: paid ' || to_char(p.paid_on, 'Mon DD, YYYY') || ' (' || coalesce(p.method, 'payment') || ').',
        p.paid_on::timestamptz, case when to_cw then 'Come With (paid in its books)' else 'Recorded, not emailed' end, p.paid_on::timestamptz,
        to_cw, p.cw_expense_id)
    returning id into inv;
    perform set_config('dj.cw_sync', 'on', true);
    update public.dj_booking_payments set invoice_id = inv where id = p.id;
    perform set_config('dj.cw_sync', '', true);
  end loop;
end $$;
commit;
