-- 262: Come With's cash reserve ties to its bank again (Keith, 2026-12-07).
--
-- 1. v_cash_position counts a Dance Infusion cost that Come With's OWN bank paid.
--    The DI #3 Meta ad ($150, 10/16, FACEBK *AMBJF7ERA4) came out of Come With's
--    Bluevine (252), but autolink files every DI #3 cost on the DI ledger, and the
--    view only counted come_with (+ consulting since 248) rows - so $150 of real
--    outflow never left the reserve. DI's own bank rows are also cash_source='bank'
--    (Signal $3,000, Emmy $800), so 'bank' alone cannot tell the two accounts apart.
--    The 64-hex external_ref can: it is the ingest-finance key, and that feed only
--    ever carries Come With's accounts (the planner holds no DI account).
-- 2. The $900 ACH to Keith on 9/30 is Come With paying Berky's Junxion fee
--    (c19b91c8, accrued 9/21) - settled, not a new cost (Keith: "done from Come With").
-- 3. The $100 ACH to Henry Zaradich on 10/08 is a new Come With cost paid from its bank.
--    Neither queued candidate was Henry's (a 7/11 door person; Berky's already-settled 8/16).
-- 4. Every queued copy of 2 and 3 is resolved (the push re-queued them on every run).
-- Expected: cash_reserve 2,303.74 - 900 - 100 - 150 = 1,153.74 = Bluevine 12/3 ($1,553.74)
-- less Janelle's $400 PayPal payment of 12/7.

begin;

create or replace view public.v_cash_position as
WITH cap AS (
         SELECT COALESCE(sum(capital_contributions.amount), 0::numeric) AS amt
           FROM capital_contributions
          WHERE capital_contributions.deleted_at IS NULL AND capital_contributions.kind = 'cash'::text
        ), inflow AS (
         SELECT COALESCE(sum(income.amount), 0::numeric) AS amt
           FROM income
          WHERE income.deleted_at IS NULL AND income.ledger = 'come_with'::text AND income.status = 'received'::text AND (income.cash_source = ANY (ARRAY['paypal'::text, 'bank'::text]))
        ), outflow AS (
         SELECT COALESCE(sum(expenses.amount), 0::numeric) AS amt
           FROM expenses
          WHERE expenses.deleted_at IS NULL AND expenses.status = 'paid'::text AND (expenses.ledger = 'come_with'::text AND (expenses.cash_source = ANY (ARRAY['paypal'::text, 'bank'::text])) OR expenses.ledger = 'consulting'::text AND expenses.cash_source = 'bank'::text
                 OR expenses.ledger = 'dance_infusion'::text AND expenses.cash_source = 'bank'::text
                    AND expenses.external_ref ~ '^[0-9a-f]{64}$'::text)
        ), unknown_src AS (
         SELECT count(*) AS n,
            COALESCE(sum(expenses.amount), 0::numeric) AS amt
           FROM expenses
          WHERE expenses.deleted_at IS NULL AND expenses.ledger = 'come_with'::text AND expenses.status = 'paid'::text AND expenses.cash_source IS NULL
        ), owed AS (
         SELECT COALESCE(sum(v_receivables.amount), 0::numeric) AS amt,
            count(*) AS n
           FROM v_receivables
          WHERE v_receivables.ledger = 'come_with'::text
        ), owing AS (
         SELECT COALESCE(sum(v_payables.amount), 0::numeric) AS amt,
            count(*) AS n
           FROM v_payables
          WHERE v_payables.ledger = 'come_with'::text
        )
 SELECT cap.amt AS capital_in,
    inflow.amt AS revenue_in,
    outflow.amt AS spent_from_float,
    cap.amt + inflow.amt - outflow.amt AS cash_reserve,
    unknown_src.n AS unknown_source_rows,
    unknown_src.amt AS unknown_source_amount,
    owed.amt AS owed_to_us,
    owed.n AS owed_count,
    owing.amt AS owed_by_us,
    owing.n AS owing_count,
    cap.amt + inflow.amt - outflow.amt - owing.amt + owed.amt AS cash_after_commitments
   FROM cap,
    inflow,
    outflow,
    unknown_src,
    owed,
    owing;

do $$
declare n int; q int; r numeric;
begin
  update public.expenses
     set external_ref = '74dc65d86934b8016525cb033d12953094450ef1bf10b6bb6c012402a6c1ca46',
         status = 'paid', settled_at = '2026-09-30', cash_source = 'bank', funded_by = 'business'
   where id = 'c19b91c8-4718-4c23-ab76-a9fc9737d291' and status = 'accrued' and amount = 900
     and external_ref is null and deleted_at is null;
  get diagnostics n = row_count; if n <> 1 then raise exception 'Berky $900 not settled (%)', n; end if;

  insert into public.expenses (external_ref, date, amount, vendor, category, description, status,
                               cash_source, funded_by, ledger, event_na)
  values ('0fd61668266985129b02f0ac762d48ca5cf9e8abf348403c93d0f3449478acd8', '2026-10-08', 100,
          'Henry Zaradich', 'Operations',
          'ACH from Come With''s Bluevine 10/08 (Keith 2026-12-07: paid by Come With).',
          'paid', 'bank', 'business', 'come_with', true);

  select count(*) into q from public.ingest_queue where resolved_at is null and external_ref in
         ('74dc65d86934b8016525cb033d12953094450ef1bf10b6bb6c012402a6c1ca46',
          '0fd61668266985129b02f0ac762d48ca5cf9e8abf348403c93d0f3449478acd8');
  update public.ingest_queue
     set status = 'resolved', resolved_at = now(),
         resolution = case amount
           when 900 then 'Settled Berky''s Junxion fee c19b91c8 (paid from Come With''s bank 9/30). Keith 2026-12-07, migration 262.'
           else 'New Come With cost, paid from its bank 10/08. Keith 2026-12-07, migration 262.' end
   where resolved_at is null and external_ref in
         ('74dc65d86934b8016525cb033d12953094450ef1bf10b6bb6c012402a6c1ca46',
          '0fd61668266985129b02f0ac762d48ca5cf9e8abf348403c93d0f3449478acd8');
  get diagnostics n = row_count; if n <> q or q < 2 then raise exception 'queue copies: resolved % of %', n, q; end if;

  select cash_reserve into r from public.v_cash_position;
  if r <> 1153.74 then raise exception 'cash reserve % does not tie to the bank (1153.74)', r; end if;
end $$;

select cash_reserve, unknown_source_rows, owed_by_us from public.v_cash_position;
commit;
