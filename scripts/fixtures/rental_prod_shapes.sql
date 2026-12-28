-- Generated from prod 2026-12-28 (schema only, no data): the money tables and views the rental flow writes to and is checked against.
-- Read by scripts/test_rental_flow.mjs and test_rental_money.mjs. Views are created in dependency order.
CREATE OR REPLACE FUNCTION public.can_see_event_financials(p_event_id uuid)
 RETURNS boolean
 LANGUAGE sql
 STABLE SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
  select case public.financial_access()
    when 'all' then true
    when 'released' then p_event_id is not null and exists (
      select 1 from public.events e where e.id = p_event_id and e.financials_released)
    else false end
$function$
;
CREATE OR REPLACE FUNCTION public.can_see_financials()
 RETURNS boolean
 LANGUAGE sql
 STABLE SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
  select public.financial_access() = 'all'
$function$
;
CREATE OR REPLACE FUNCTION public.finance_reader()
 RETURNS boolean
 LANGUAGE sql
 STABLE
 SET search_path TO 'public'
AS $function$
  select current_user not in ('anon', 'authenticated') or public.can_see_financials()
$function$
;
CREATE OR REPLACE FUNCTION public.internal_reader()
 RETURNS boolean
 LANGUAGE sql
 STABLE
 SET search_path TO 'public'
AS $function$
  select current_user not in ('anon', 'authenticated') or public.is_admin()
$function$
;
create table actor_roles (
  id uuid not null default gen_random_uuid(),
  actor_id uuid not null,
  role text not null,
  context text,
  active boolean not null default true,
  created_at timestamp with time zone not null default now(),
  updated_at timestamp with time zone not null default now(),
  PRIMARY KEY (id),
  CHECK ((role = ANY (ARRAY['artist'::text, 'dj'::text, 'contractor'::text, 'customer'::text, 'sponsor'::text, 'team'::text, 'staff'::text, 'performer'::text, 'painter'::text, 'dancer'::text, 'vendor'::text, 'venue_contact'::text, 'host'::text, 'crew'::text, 'donor'::text, 'photographer'::text, 'videographer'::text, 'producer'::text, 'organizer'::text, 'volunteer'::text, 'partner'::text, 'designer'::text]))));
create table actors (
  id uuid not null default gen_random_uuid(),
  kind text not null default 'person'::text,
  display_name text not null,
  legal_name text,
  email text,
  phone text,
  instagram text,
  website text,
  notes text,
  user_id uuid,
  created_at timestamp with time zone not null default now(),
  updated_at timestamp with time zone not null default now(),
  deleted_at timestamp with time zone,
  status text not null default 'active'::text,
  org_id uuid,
  bio text,
  photo_path text,
  soundcloud text,
  tiktok text,
  public_profile boolean not null default false,
  collective_rank integer not null default 100,
  edit_token uuid not null default gen_random_uuid(),
  tax_1099_status text,
  tax_1099_note text,
  booking_requests_open boolean not null default false,
  socials jsonb not null default '{}'::jsonb,
  based_in text,
  genres text,
  merged_into uuid,
  CHECK ((kind = ANY (ARRAY['person'::text, 'org'::text]))),
  PRIMARY KEY (id),
  CHECK ((status = ANY (ARRAY['active'::text, 'on_hold'::text]))),
  CHECK ((tax_1099_status = ANY (ARRAY['due'::text, 'exempt'::text]))));
create table budget_lines (
  id uuid not null default gen_random_uuid(),
  event_id uuid,
  scope text not null default 'event'::text,
  event_type text,
  category text not null,
  planned_amount numeric(10,2) not null default 0,
  direction text not null default 'expense'::text,
  contract_id uuid,
  notes text,
  created_at timestamp with time zone not null default now(),
  updated_at timestamp with time zone not null default now(),
  period text,
  label text,
  confidence smallint,
  deleted_at timestamp with time zone,
  created_by uuid,
  realized_at timestamp with time zone,
  realized_income_id uuid,
  realized_expense_id uuid,
  version_id uuid,
  ledger text not null default 'come_with'::text,
  amount_tbd boolean not null default false,
  CHECK (((confidence IS NULL) OR ((confidence >= 0) AND (confidence <= 100)))),
  CHECK ((direction = ANY (ARRAY['expense'::text, 'income'::text]))),
  CHECK ((event_type = ANY (ARRAY['party'::text, 'dance_infusion'::text, 'production'::text, 'showcase'::text]))),
  CHECK ((ledger = ANY (ARRAY['come_with'::text, 'dance_infusion'::text, 'consulting'::text]))),
  CHECK (((period IS NULL) OR (period ~ '^[0-9]{4}-(0[1-9]|1[0-2])$'::text))),
  PRIMARY KEY (id),
  CHECK (((realized_income_id IS NULL) OR (realized_expense_id IS NULL))),
  CHECK ((scope = ANY (ARRAY['event'::text, 'event_type'::text, 'overall'::text, 'period'::text]))));
create table capital_contributions (
  id uuid not null default gen_random_uuid(),
  date date not null,
  amount numeric(10,2) not null,
  kind text not null default 'cash'::text,
  note text,
  external_ref text,
  created_by uuid,
  created_at timestamp with time zone not null default now(),
  updated_at timestamp with time zone not null default now(),
  deleted_at timestamp with time zone,
  CHECK ((amount <> (0)::numeric)),
  CHECK ((kind = ANY (ARRAY['cash'::text, 'equipment'::text, 'other'::text]))),
  PRIMARY KEY (id));
create table events (
  id uuid not null default gen_random_uuid(),
  slug text not null,
  name text not null,
  series text,
  event_date date not null,
  doors_time time without time zone,
  end_time time without time zone,
  venue_id uuid,
  status text not null default 'planning'::text,
  bar_minimum numeric(10,2),
  ticket_url text,
  description text,
  hero_image_path text,
  total_attendance integer,
  notes text,
  created_at timestamp with time zone not null default now(),
  updated_at timestamp with time zone not null default now(),
  deleted_at timestamp with time zone,
  capacity integer,
  type text,
  is_content_event boolean not null default false,
  stage text,
  owner_actor_id uuid,
  is_public boolean not null default false,
  ticket_label text,
  cw_providing_gear boolean not null default false,
  audited boolean not null default false,
  audited_at timestamp with time zone,
  audited_by uuid,
  financials_released boolean not null default false,
  financials_released_at timestamp with time zone,
  financials_released_by uuid,
  is_featured boolean not null default false,
  youtube_url text,
  recap_blurb text,
  recap_videos jsonb not null default '[]'::jsonb,
  impact_report jsonb not null default '{}'::jsonb,
  impact_report_public boolean not null default false,
  quote jsonb,
  recurrence_parent_id uuid,
  content_confirmed jsonb not null default '{}'::jsonb,
  end_date date,
  revenue_confirmed_at timestamp with time zone,
  revenue_confirmed_by uuid,
  expected_revenue numeric(12,2),
  confidence smallint,
  task_template_set_id uuid,
  venue_room text,
  CHECK (((confidence IS NULL) OR ((confidence >= 0) AND (confidence <= 100)))),
  PRIMARY KEY (id),
  UNIQUE (slug),
  CHECK ((stage = ANY (ARRAY['idea'::text, 'planning'::text, 'confirmed'::text, 'live'::text, 'wrapped'::text, 'reported'::text]))),
  CHECK ((status = ANY (ARRAY['planning'::text, 'announced'::text, 'on_sale'::text, 'sold_out'::text, 'completed'::text, 'cancelled'::text]))),
  CHECK ((type = ANY (ARRAY['party'::text, 'dance_infusion'::text, 'production'::text, 'showcase'::text, 'gig'::text, 'growth'::text]))),
  CHECK ((char_length(venue_room) <= 80)));
create table expenses (
  id uuid not null default gen_random_uuid(),
  date date not null,
  event_id uuid,
  amount numeric(10,2) not null,
  category text,
  vendor text,
  payment_method text,
  description text,
  receipt_path text,
  deductible boolean not null default true,
  created_by uuid,
  created_at timestamp with time zone not null default now(),
  updated_at timestamp with time zone not null default now(),
  deleted_at timestamp with time zone,
  event_na boolean not null default false,
  vendor_actor_id uuid,
  external_ref text,
  funded_by text not null default 'business'::text,
  verified_at timestamp with time zone,
  verified_by uuid,
  reimbursed_at timestamp with time zone,
  ledger text not null default 'come_with'::text,
  cash_source text,
  status text not null default 'paid'::text,
  expected_amount numeric(10,2),
  settled_at timestamp with time zone,
  due_date date,
  payee_na boolean not null default false,
  CHECK (((cash_source IS NULL) OR (cash_source = ANY (ARRAY['paypal'::text, 'bank'::text, 'personal'::text, 'other'::text])))),
  CHECK ((funded_by = ANY (ARRAY['business'::text, 'owner'::text]))),
  CHECK ((ledger = ANY (ARRAY['come_with'::text, 'dance_infusion'::text, 'consulting'::text]))),
  PRIMARY KEY (id),
  CHECK ((status = ANY (ARRAY['accrued'::text, 'invoiced'::text, 'paid'::text]))));
create table income (
  id uuid not null default gen_random_uuid(),
  date date not null,
  agreement_id uuid,
  event_id uuid,
  amount numeric(10,2) not null,
  category text,
  payment_method text,
  description text,
  receipt_path text,
  created_by uuid,
  created_at timestamp with time zone not null default now(),
  updated_at timestamp with time zone not null default now(),
  deleted_at timestamp with time zone,
  actor_id uuid,
  external_ref text,
  ledger text not null default 'come_with'::text,
  cash_source text,
  verified_at timestamp with time zone,
  verified_by uuid,
  status text not null default 'received'::text,
  expected_amount numeric(10,2),
  settled_at timestamp with time zone,
  event_na boolean not null default false,
  CHECK (((cash_source IS NULL) OR (cash_source = ANY (ARRAY['paypal'::text, 'bank'::text, 'personal'::text, 'other'::text])))),
  CHECK ((ledger = ANY (ARRAY['come_with'::text, 'dance_infusion'::text, 'consulting'::text]))),
  PRIMARY KEY (id),
  CHECK ((status = ANY (ARRAY['accrued'::text, 'invoiced'::text, 'received'::text]))));
create table invoice_attachments (
  id uuid not null default gen_random_uuid(),
  invoice_id uuid not null,
  path text not null,
  filename text not null,
  expense_id uuid,
  created_at timestamp with time zone not null default now(),
  created_by uuid,
  UNIQUE (invoice_id, path),
  PRIMARY KEY (id));
create table invoice_counters (
  year integer not null,
  seq integer not null default 0,
  PRIMARY KEY (year));
create table invoice_events (
  id uuid not null default gen_random_uuid(),
  invoice_id uuid not null,
  kind text not null,
  at timestamp with time zone not null default now(),
  by_profile uuid,
  detail jsonb not null default '{}'::jsonb,
  resend_id text,
  delivery_status text,
  created_at timestamp with time zone not null default now(),
  CHECK ((kind = ANY (ARRAY['created'::text, 'sent'::text, 'viewed'::text, 'payment'::text, 'payment_removed'::text, 'paid'::text, 'reopened'::text, 'voided'::text, 'note'::text]))),
  PRIMARY KEY (id));
create table invoice_issuers (
  ledger text not null,
  biz_name text not null,
  biz_legal_name text,
  biz_address text,
  biz_email text,
  biz_phone text,
  biz_website text,
  tax_id text,
  paypal_enabled boolean not null default false,
  paypal_handle text,
  paypal_note text,
  wire_enabled boolean not null default false,
  wire_bank_name text,
  wire_beneficiary text,
  wire_routing text,
  wire_account text,
  wire_swift text,
  wire_bank_address text,
  wire_note text,
  extra_methods jsonb not null default '[]'::jsonb,
  default_notes text,
  footer_note text,
  number_prefix text not null,
  updated_at timestamp with time zone not null default now(),
  updated_by uuid,
  CHECK ((jsonb_typeof(extra_methods) = 'array'::text)),
  CHECK ((ledger = ANY (ARRAY['dance_infusion'::text, 'consulting'::text]))),
  PRIMARY KEY (ledger));
create table invoice_lines (
  id uuid not null default gen_random_uuid(),
  invoice_id uuid not null,
  "position" integer not null default 0,
  description text not null,
  detail text,
  qty numeric(12,3) not null default 1,
  unit_price numeric(12,2) not null default 0,
  discount_kind text,
  discount_value numeric(12,2) not null default 0,
  taxable boolean not null default true,
  income_id uuid,
  created_at timestamp with time zone not null default now(),
  CHECK ((discount_kind = ANY (ARRAY['amount'::text, 'percent'::text]))),
  CHECK ((discount_value >= (0)::numeric)),
  PRIMARY KEY (id));
create table invoice_payments (
  id uuid not null default gen_random_uuid(),
  invoice_id uuid not null,
  paid_on date not null default CURRENT_DATE,
  amount numeric(12,2) not null,
  method text,
  reference text,
  income_id uuid,
  note text,
  auto_matched boolean not null default false,
  created_by uuid,
  created_at timestamp with time zone not null default now(),
  CHECK ((amount <> (0)::numeric)),
  CHECK ((method = ANY (ARRAY['paypal'::text, 'wire'::text, 'cash'::text, 'check'::text, 'other'::text]))),
  PRIMARY KEY (id));
create table invoice_settings (
  id boolean not null default true,
  biz_name text not null default 'Come With'::text,
  biz_legal_name text,
  biz_address text,
  biz_email text,
  biz_phone text,
  biz_website text default 'comewith.org'::text,
  tax_id text,
  paypal_enabled boolean not null default false,
  paypal_handle text,
  paypal_note text,
  wire_enabled boolean not null default false,
  wire_bank_name text,
  wire_beneficiary text,
  wire_routing text,
  wire_account text,
  wire_swift text,
  wire_bank_address text,
  wire_note text,
  default_terms_days integer not null default 14,
  default_notes text,
  footer_note text,
  number_prefix text not null default 'CW'::text,
  updated_at timestamp with time zone not null default now(),
  updated_by uuid,
  extra_methods jsonb not null default '[]'::jsonb,
  default_cc text,
  default_subject text,
  default_message text,
  CHECK ((jsonb_typeof(extra_methods) = 'array'::text)),
  CHECK (id),
  PRIMARY KEY (id));
create table invoices (
  id uuid not null default gen_random_uuid(),
  invoice_no text not null,
  status text not null default 'draft'::text,
  bill_to_actor_id uuid,
  bill_to_name text,
  bill_to_email text,
  bill_to_address text,
  event_id uuid,
  issue_date date not null default CURRENT_DATE,
  due_date date,
  terms_days integer,
  currency text not null default 'USD'::text,
  discount_kind text,
  discount_value numeric(12,2) not null default 0,
  tax_enabled boolean not null default false,
  tax_rate numeric(6,3) not null default 0,
  tax_label text not null default 'Tax'::text,
  notes text,
  terms_text text,
  pay_paypal boolean not null default true,
  pay_wire boolean not null default true,
  public_token uuid not null default gen_random_uuid(),
  sent_at timestamp with time zone,
  viewed_at timestamp with time zone,
  paid_at timestamp with time zone,
  voided_at timestamp with time zone,
  pdf_path text,
  ledger text not null default 'come_with'::text,
  created_by uuid,
  created_at timestamp with time zone not null default now(),
  updated_at timestamp with time zone not null default now(),
  deleted_at timestamp with time zone,
  pay_extra boolean not null default true,
  send_cc text,
  send_subject text,
  send_note text,
  CHECK ((discount_kind = ANY (ARRAY['amount'::text, 'percent'::text]))),
  CHECK ((discount_value >= (0)::numeric)),
  UNIQUE (invoice_no),
  CHECK ((ledger = ANY (ARRAY['come_with'::text, 'dance_infusion'::text, 'consulting'::text]))),
  PRIMARY KEY (id),
  CHECK ((status = ANY (ARRAY['draft'::text, 'sent'::text, 'paid'::text, 'void'::text]))),
  CHECK ((tax_rate >= (0)::numeric)));
create table sponsorships (
  id uuid not null default gen_random_uuid(),
  event_id uuid not null,
  tier text,
  cash_amount numeric(10,2) not null default 0,
  drink_tickets integer not null default 0,
  entry_tickets integer not null default 0,
  in_kind_value numeric(10,2) not null default 0,
  status text not null default 'pending'::text,
  notes text,
  created_at timestamp with time zone not null default now(),
  updated_at timestamp with time zone not null default now(),
  actor_id uuid,
  drink_tickets_tbd boolean not null default false,
  payment_refs text[] not null default '{}'::text[],
  PRIMARY KEY (id),
  CHECK ((status = ANY (ARRAY['pending'::text, 'confirmed'::text, 'paid'::text, 'cancelled'::text]))));
create table third_party_donations (
  id uuid not null default gen_random_uuid(),
  event_id uuid,
  donor_name text,
  amount numeric(10,2) not null,
  payment_processor text,
  date date,
  notes text,
  created_at timestamp with time zone not null default now(),
  actor_id uuid,
  created_by uuid,
  external_ref text,
  PRIMARY KEY (id));
create table ticketing (
  id uuid not null default gen_random_uuid(),
  event_id uuid not null,
  guest_id uuid,
  ticket_type text not null,
  amount_paid numeric(10,2) not null default 0,
  source text,
  external_id text,
  purchased_at timestamp with time zone,
  attended boolean,
  notes text,
  created_at timestamp with time zone not null default now(),
  quantity integer not null default 1,
  tier_id uuid,
  PRIMARY KEY (id),
  CHECK ((quantity > 0)));
create unique index income_ext on income (external_ref) where external_ref is not null;
create unique index expenses_ext on expenses (external_ref) where external_ref is not null;
create view v_pl_monthly as  SELECT period,
    category,
    bucket,
    funded_by,
    revenue,
    cost,
    net,
    line_count,
    section,
    ledger
   FROM ( SELECT q_1.period,
            q_1.category,
            q_1.bucket,
            q_1.funded_by,
            q_1.revenue,
            q_1.cost,
            q_1.net,
            q_1.line_count,
            q_1.section,
            q_1.ledger
           FROM ( WITH rev AS (
                         SELECT to_char((COALESCE((t.purchased_at)::date, e.event_date, (t.created_at)::date))::timestamp with time zone, 'YYYY-MM'::text) AS period,
                            'Ticket sales'::text AS category,
                            sum(t.amount_paid) AS revenue,
                            (0)::numeric AS cost,
                            count(*) AS n,
                                CASE
                                    WHEN (e.series ~~* '%dance infusion%'::text) THEN 'dance_infusion'::text
                                    ELSE 'come_with'::text
                                END AS ledger
                           FROM (ticketing t
                             JOIN events e ON (((e.id = t.event_id) AND (e.deleted_at IS NULL))))
                          WHERE (t.amount_paid IS NOT NULL)
                          GROUP BY (to_char((COALESCE((t.purchased_at)::date, e.event_date, (t.created_at)::date))::timestamp with time zone, 'YYYY-MM'::text)),
                                CASE
                                    WHEN (e.series ~~* '%dance infusion%'::text) THEN 'dance_infusion'::text
                                    ELSE 'come_with'::text
                                END
                        UNION ALL
                         SELECT to_char((COALESCE(e.event_date, (s.created_at)::date))::timestamp with time zone, 'YYYY-MM'::text) AS to_char,
                            'Sponsorship'::text AS text,
                            sum(s.cash_amount) AS sum,
                            0,
                            count(*) AS count,
                                CASE
                                    WHEN (e.series ~~* '%dance infusion%'::text) THEN 'dance_infusion'::text
                                    ELSE 'come_with'::text
                                END AS "case"
                           FROM (sponsorships s
                             JOIN events e ON (((e.id = s.event_id) AND (e.deleted_at IS NULL))))
                          WHERE ((s.status <> 'cancelled'::text) AND (s.cash_amount IS NOT NULL))
                          GROUP BY (to_char((COALESCE(e.event_date, (s.created_at)::date))::timestamp with time zone, 'YYYY-MM'::text)),
                                CASE
                                    WHEN (e.series ~~* '%dance infusion%'::text) THEN 'dance_infusion'::text
                                    ELSE 'come_with'::text
                                END
                        UNION ALL
                         SELECT to_char((COALESCE(d.date, e.event_date, (d.created_at)::date))::timestamp with time zone, 'YYYY-MM'::text) AS to_char,
                            'Donations'::text AS text,
                            sum(d.amount) AS sum,
                            0,
                            count(*) AS count,
                                CASE
                                    WHEN (e.series ~~* '%dance infusion%'::text) THEN 'dance_infusion'::text
                                    ELSE 'come_with'::text
                                END AS "case"
                           FROM (third_party_donations d
                             JOIN events e ON (((e.id = d.event_id) AND (e.deleted_at IS NULL))))
                          WHERE (d.amount IS NOT NULL)
                          GROUP BY (to_char((COALESCE(d.date, e.event_date, (d.created_at)::date))::timestamp with time zone, 'YYYY-MM'::text)),
                                CASE
                                    WHEN (e.series ~~* '%dance infusion%'::text) THEN 'dance_infusion'::text
                                    ELSE 'come_with'::text
                                END
                        UNION ALL
                         SELECT to_char((i.date)::timestamp with time zone, 'YYYY-MM'::text) AS to_char,
                            COALESCE(NULLIF(i.category, ''::text), 'Other income'::text) AS "coalesce",
                            sum(i.amount) AS sum,
                            0,
                            count(*) AS count,
                            i.ledger
                           FROM (income i
                             LEFT JOIN events e ON ((e.id = i.event_id)))
                          WHERE ((i.deleted_at IS NULL) AND ((i.event_id IS NULL) OR (e.deleted_at IS NULL)))
                          GROUP BY (to_char((i.date)::timestamp with time zone, 'YYYY-MM'::text)), COALESCE(NULLIF(i.category, ''::text), 'Other income'::text), i.ledger
                        ), cost AS (
                         SELECT to_char((x.date)::timestamp with time zone, 'YYYY-MM'::text) AS period,
                            COALESCE(NULLIF(x.category, ''::text), 'Uncategorised'::text) AS category,
                            (0)::numeric AS revenue,
                            sum(x.amount) AS cost,
                            count(*) AS n,
                            (x.event_id IS NOT NULL) AS is_direct,
                            x.ledger
                           FROM (expenses x
                             LEFT JOIN events e ON ((e.id = x.event_id)))
                          WHERE ((x.deleted_at IS NULL) AND ((x.event_id IS NULL) OR (e.deleted_at IS NULL)))
                          GROUP BY (to_char((x.date)::timestamp with time zone, 'YYYY-MM'::text)), COALESCE(NULLIF(x.category, ''::text), 'Uncategorised'::text), (x.event_id IS NOT NULL), x.ledger
                        )
                 SELECT rev.period,
                    rev.category,
                    'revenue'::text AS bucket,
                    'business'::text AS funded_by,
                    sum(rev.revenue) AS revenue,
                    sum(rev.cost) AS cost,
                    (sum(rev.revenue) - sum(rev.cost)) AS net,
                    sum(rev.n) AS line_count,
                    'revenue'::text AS section,
                    rev.ledger
                   FROM rev
                  GROUP BY rev.period, rev.category, rev.ledger
                UNION ALL
                 SELECT cost.period,
                    cost.category,
                        CASE
                            WHEN cost.is_direct THEN 'event'::text
                            ELSE 'overhead'::text
                        END AS bucket,
                    'business'::text AS funded_by,
                    sum(cost.revenue) AS revenue,
                    sum(cost.cost) AS cost,
                    (sum(cost.revenue) - sum(cost.cost)) AS net,
                    sum(cost.n) AS line_count,
                        CASE
                            WHEN cost.is_direct THEN 'direct'::text
                            ELSE 'indirect'::text
                        END AS section,
                    cost.ledger
                   FROM cost
                  GROUP BY cost.period, cost.category, cost.is_direct, cost.ledger) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_pl_monthly_vs_budget as  SELECT period,
    category,
    revenue,
    cost,
    planned_revenue,
    planned_cost,
    cost_variance,
    revenue_variance
   FROM ( SELECT q_1.period,
            q_1.category,
            q_1.revenue,
            q_1.cost,
            q_1.planned_revenue,
            q_1.planned_cost,
            q_1.cost_variance,
            q_1.revenue_variance
           FROM ( WITH actual AS (
                         SELECT v_pl_monthly.period,
                            v_pl_monthly.category,
                            sum(v_pl_monthly.cost) AS cost,
                            sum(v_pl_monthly.revenue) AS revenue
                           FROM v_pl_monthly
                          GROUP BY v_pl_monthly.period, v_pl_monthly.category
                        ), planned AS (
                         SELECT budget_lines.period,
                            budget_lines.category,
                            sum(
                                CASE
                                    WHEN (budget_lines.direction = 'expense'::text) THEN budget_lines.planned_amount
                                    ELSE (0)::numeric
                                END) AS planned_cost,
                            sum(
                                CASE
                                    WHEN (budget_lines.direction = 'income'::text) THEN budget_lines.planned_amount
                                    ELSE (0)::numeric
                                END) AS planned_revenue
                           FROM budget_lines
                          WHERE ((budget_lines.scope = 'period'::text) AND (budget_lines.period IS NOT NULL))
                          GROUP BY budget_lines.period, budget_lines.category
                        ), keys AS (
                         SELECT actual.period,
                            actual.category
                           FROM actual
                        UNION
                         SELECT planned.period,
                            planned.category
                           FROM planned
                        )
                 SELECT k.period,
                    k.category,
                    COALESCE(a.revenue, (0)::numeric) AS revenue,
                    COALESCE(a.cost, (0)::numeric) AS cost,
                    COALESCE(p.planned_revenue, (0)::numeric) AS planned_revenue,
                    COALESCE(p.planned_cost, (0)::numeric) AS planned_cost,
                    (COALESCE(a.cost, (0)::numeric) - COALESCE(p.planned_cost, (0)::numeric)) AS cost_variance,
                    (COALESCE(a.revenue, (0)::numeric) - COALESCE(p.planned_revenue, (0)::numeric)) AS revenue_variance
                   FROM ((keys k
                     LEFT JOIN actual a USING (period, category))
                     LEFT JOIN planned p USING (period, category))) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_tax_year as  SELECT tax_year,
    category,
    line_count,
    total,
    deductible_total,
    non_deductible_total,
    paid_personally,
    missing_receipts,
    committed_unpaid
   FROM ( SELECT q_1.tax_year,
            q_1.category,
            q_1.line_count,
            q_1.total,
            q_1.deductible_total,
            q_1.non_deductible_total,
            q_1.paid_personally,
            q_1.missing_receipts,
            q_1.committed_unpaid
           FROM ( SELECT (EXTRACT(year FROM COALESCE((expenses.settled_at)::date, expenses.date)))::integer AS tax_year,
                    expenses.category,
                    count(*) FILTER (WHERE (expenses.status = 'paid'::text)) AS line_count,
                    round(sum(expenses.amount) FILTER (WHERE (expenses.status = 'paid'::text)), 2) AS total,
                    round(sum(expenses.amount) FILTER (WHERE ((expenses.status = 'paid'::text) AND expenses.deductible)), 2) AS deductible_total,
                    round(sum(expenses.amount) FILTER (WHERE ((expenses.status = 'paid'::text) AND (NOT expenses.deductible))), 2) AS non_deductible_total,
                    round(sum(expenses.amount) FILTER (WHERE ((expenses.status = 'paid'::text) AND (expenses.funded_by = 'owner'::text))), 2) AS paid_personally,
                    count(*) FILTER (WHERE ((expenses.status = 'paid'::text) AND (expenses.receipt_path IS NULL))) AS missing_receipts,
                    round(COALESCE(sum(expenses.amount) FILTER (WHERE (expenses.status <> 'paid'::text)), (0)::numeric), 2) AS committed_unpaid
                   FROM expenses
                  WHERE (expenses.deleted_at IS NULL)
                  GROUP BY ((EXTRACT(year FROM COALESCE((expenses.settled_at)::date, expenses.date)))::integer), expenses.category) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_pl_summary as  SELECT period,
    revenue,
    direct_cost,
    indirect_cost,
    gross_profit,
    net_profit,
    ledger
   FROM ( SELECT q_1.period,
            q_1.revenue,
            q_1.direct_cost,
            q_1.indirect_cost,
            q_1.gross_profit,
            q_1.net_profit,
            q_1.ledger
           FROM ( SELECT v_pl_monthly.period,
                    round(COALESCE(sum(v_pl_monthly.revenue) FILTER (WHERE (v_pl_monthly.section = 'revenue'::text)), (0)::numeric), 2) AS revenue,
                    round(COALESCE(sum(v_pl_monthly.cost) FILTER (WHERE (v_pl_monthly.section = 'direct'::text)), (0)::numeric), 2) AS direct_cost,
                    round(COALESCE(sum(v_pl_monthly.cost) FILTER (WHERE (v_pl_monthly.section = 'indirect'::text)), (0)::numeric), 2) AS indirect_cost,
                    round((COALESCE(sum(v_pl_monthly.revenue) FILTER (WHERE (v_pl_monthly.section = 'revenue'::text)), (0)::numeric) - COALESCE(sum(v_pl_monthly.cost) FILTER (WHERE (v_pl_monthly.section = 'direct'::text)), (0)::numeric)), 2) AS gross_profit,
                    round((COALESCE(sum(v_pl_monthly.revenue) FILTER (WHERE (v_pl_monthly.section = 'revenue'::text)), (0)::numeric) - COALESCE(sum(v_pl_monthly.cost) FILTER (WHERE (v_pl_monthly.section = ANY (ARRAY['direct'::text, 'indirect'::text]))), (0)::numeric)), 2) AS net_profit,
                    v_pl_monthly.ledger
                   FROM v_pl_monthly
                  GROUP BY v_pl_monthly.period, v_pl_monthly.ledger) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_receivables as  SELECT id,
    date,
    amount,
    expected_amount,
    status,
    category,
    ledger,
    description,
    event_name,
    event_date,
    days_outstanding
   FROM ( SELECT q_1.id,
            q_1.date,
            q_1.amount,
            q_1.expected_amount,
            q_1.status,
            q_1.category,
            q_1.ledger,
            q_1.description,
            q_1.event_name,
            q_1.event_date,
            q_1.days_outstanding
           FROM ( SELECT i.id,
                    i.date,
                    i.amount,
                    i.expected_amount,
                    i.status,
                    i.category,
                    i.ledger,
                    i.description,
                    e.name AS event_name,
                    e.event_date,
                    (CURRENT_DATE - i.date) AS days_outstanding
                   FROM (income i
                     LEFT JOIN events e ON ((e.id = i.event_id)))
                  WHERE ((i.deleted_at IS NULL) AND (i.status = ANY (ARRAY['accrued'::text, 'invoiced'::text])))) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_payables as  SELECT id,
    date,
    due_date,
    amount,
    expected_amount,
    status,
    category,
    vendor,
    ledger,
    description,
    payee,
    vendor_actor_id,
    event_name,
    event_date,
    event_id,
    days_since_incurred,
    days_overdue,
    overdue
   FROM ( SELECT q_1.id,
            q_1.date,
            q_1.due_date,
            q_1.amount,
            q_1.expected_amount,
            q_1.status,
            q_1.category,
            q_1.vendor,
            q_1.ledger,
            q_1.description,
            q_1.payee,
            q_1.vendor_actor_id,
            q_1.event_name,
            q_1.event_date,
            q_1.event_id,
            q_1.days_since_incurred,
            q_1.days_overdue,
            q_1.overdue
           FROM ( SELECT x.id,
                    x.date,
                    x.due_date,
                    x.amount,
                    x.expected_amount,
                    x.status,
                    x.category,
                    x.vendor,
                    x.ledger,
                    x.description,
                    COALESCE(a.display_name, x.vendor) AS payee,
                    x.vendor_actor_id,
                    e.name AS event_name,
                    e.event_date,
                    x.event_id,
                    (CURRENT_DATE - x.date) AS days_since_incurred,
                        CASE
                            WHEN (x.due_date IS NULL) THEN NULL::integer
                            ELSE (CURRENT_DATE - x.due_date)
                        END AS days_overdue,
                    ((x.due_date IS NOT NULL) AND (x.due_date < CURRENT_DATE)) AS overdue
                   FROM ((expenses x
                     LEFT JOIN actors a ON ((a.id = x.vendor_actor_id)))
                     LEFT JOIN events e ON (((e.id = x.event_id) AND (e.deleted_at IS NULL))))
                  WHERE ((x.deleted_at IS NULL) AND (x.status = ANY (ARRAY['accrued'::text, 'invoiced'::text])))) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_cash_position as  SELECT capital_in,
    revenue_in,
    spent_from_float,
    cash_reserve,
    unknown_source_rows,
    unknown_source_amount,
    owed_to_us,
    owed_count,
    owed_by_us,
    owing_count,
    cash_after_commitments
   FROM ( SELECT q_1.capital_in,
            q_1.revenue_in,
            q_1.spent_from_float,
            q_1.cash_reserve,
            q_1.unknown_source_rows,
            q_1.unknown_source_amount,
            q_1.owed_to_us,
            q_1.owed_count,
            q_1.owed_by_us,
            q_1.owing_count,
            q_1.cash_after_commitments
           FROM ( WITH cap AS (
                         SELECT COALESCE(sum(capital_contributions.amount), (0)::numeric) AS amt
                           FROM capital_contributions
                          WHERE ((capital_contributions.deleted_at IS NULL) AND (capital_contributions.kind = 'cash'::text))
                        ), inflow AS (
                         SELECT COALESCE(sum(income.amount), (0)::numeric) AS amt
                           FROM income
                          WHERE ((income.deleted_at IS NULL) AND (income.ledger = 'come_with'::text) AND (income.status = 'received'::text) AND (income.cash_source = ANY (ARRAY['paypal'::text, 'bank'::text])))
                        ), outflow AS (
                         SELECT COALESCE(sum(expenses.amount), (0)::numeric) AS amt
                           FROM expenses
                          WHERE ((expenses.deleted_at IS NULL) AND (expenses.status = 'paid'::text) AND (((expenses.ledger = 'come_with'::text) AND (expenses.cash_source = ANY (ARRAY['paypal'::text, 'bank'::text]))) OR ((expenses.ledger = 'consulting'::text) AND (expenses.cash_source = 'bank'::text)) OR ((expenses.ledger = 'dance_infusion'::text) AND (expenses.cash_source = 'bank'::text) AND (expenses.external_ref ~ '^[0-9a-f]{64}$'::text))))
                        ), unknown_src AS (
                         SELECT count(*) AS n,
                            COALESCE(sum(expenses.amount), (0)::numeric) AS amt
                           FROM expenses
                          WHERE ((expenses.deleted_at IS NULL) AND (expenses.ledger = 'come_with'::text) AND (expenses.status = 'paid'::text) AND (expenses.cash_source IS NULL))
                        ), owed AS (
                         SELECT COALESCE(sum(v_receivables.amount), (0)::numeric) AS amt,
                            count(*) AS n
                           FROM v_receivables
                          WHERE (v_receivables.ledger = 'come_with'::text)
                        ), owing AS (
                         SELECT COALESCE(sum(v_payables.amount), (0)::numeric) AS amt,
                            count(*) AS n
                           FROM v_payables
                          WHERE (v_payables.ledger = 'come_with'::text)
                        )
                 SELECT cap.amt AS capital_in,
                    inflow.amt AS revenue_in,
                    outflow.amt AS spent_from_float,
                    ((cap.amt + inflow.amt) - outflow.amt) AS cash_reserve,
                    unknown_src.n AS unknown_source_rows,
                    unknown_src.amt AS unknown_source_amount,
                    owed.amt AS owed_to_us,
                    owed.n AS owed_count,
                    owing.amt AS owed_by_us,
                    owing.n AS owing_count,
                    ((((cap.amt + inflow.amt) - outflow.amt) - owing.amt) + owed.amt) AS cash_after_commitments
                   FROM cap,
                    inflow,
                    outflow,
                    unknown_src,
                    owed,
                    owing) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_contractor_1099 as  SELECT payee,
    actor_id,
    tax_year,
    payments,
    total_paid,
    first_payment,
    last_payment,
    categories,
    over_threshold,
    headroom,
    status,
    note,
    needs_review
   FROM ( SELECT q_1.payee,
            q_1.actor_id,
            q_1.tax_year,
            q_1.payments,
            q_1.total_paid,
            q_1.first_payment,
            q_1.last_payment,
            q_1.categories,
            q_1.over_threshold,
            q_1.headroom,
            q_1.status,
            q_1.note,
            q_1.needs_review
           FROM ( SELECT COALESCE(a.display_name, x.vendor) AS payee,
                    x.vendor_actor_id AS actor_id,
                    (EXTRACT(year FROM COALESCE((x.settled_at)::date, x.date)))::integer AS tax_year,
                    count(*) AS payments,
                    round(sum(x.amount), 2) AS total_paid,
                    min(COALESCE((x.settled_at)::date, x.date)) AS first_payment,
                    max(COALESCE((x.settled_at)::date, x.date)) AS last_payment,
                    string_agg(DISTINCT x.category, ', '::text ORDER BY x.category) AS categories,
                    (sum(x.amount) >= (600)::numeric) AS over_threshold,
                    round(GREATEST(((600)::numeric - sum(x.amount)), (0)::numeric), 2) AS headroom,
                        CASE
                            WHEN (x.vendor_actor_id IS NULL) THEN 'no vendor'::text
                            ELSE COALESCE(a.tax_1099_status, 'undecided'::text)
                        END AS status,
                    a.tax_1099_note AS note,
                    ((sum(x.amount) >= (600)::numeric) AND ((x.vendor_actor_id IS NULL) OR (a.tax_1099_status IS NULL))) AS needs_review
                   FROM (expenses x
                     LEFT JOIN actors a ON ((a.id = x.vendor_actor_id)))
                  WHERE ((x.deleted_at IS NULL) AND (x.ledger = 'come_with'::text) AND (x.status = 'paid'::text))
                  GROUP BY COALESCE(a.display_name, x.vendor), x.vendor_actor_id, ((EXTRACT(year FROM COALESCE((x.settled_at)::date, x.date)))::integer), a.tax_1099_status, a.tax_1099_note) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_invoice_line_calc as  SELECT id,
    invoice_id,
    "position",
    description,
    detail,
    qty,
    unit_price,
    discount_kind,
    discount_value,
    taxable,
    income_id,
    gross,
    line_discount,
    amount
   FROM ( SELECT q_1.id,
            q_1.invoice_id,
            q_1."position",
            q_1.description,
            q_1.detail,
            q_1.qty,
            q_1.unit_price,
            q_1.discount_kind,
            q_1.discount_value,
            q_1.taxable,
            q_1.income_id,
            q_1.gross,
            q_1.line_discount,
            q_1.amount
           FROM ( SELECT l.id,
                    l.invoice_id,
                    l."position",
                    l.description,
                    l.detail,
                    l.qty,
                    l.unit_price,
                    l.discount_kind,
                    l.discount_value,
                    l.taxable,
                    l.income_id,
                    round((l.qty * l.unit_price), 2) AS gross,
                    round(
                        CASE
                            WHEN (l.discount_kind = 'percent'::text) THEN (((l.qty * l.unit_price) * LEAST(l.discount_value, (100)::numeric)) / 100.0)
                            WHEN (l.discount_kind = 'amount'::text) THEN LEAST(l.discount_value, (l.qty * l.unit_price))
                            ELSE (0)::numeric
                        END, 2) AS line_discount,
                    (round((l.qty * l.unit_price), 2) - round(
                        CASE
                            WHEN (l.discount_kind = 'percent'::text) THEN (((l.qty * l.unit_price) * LEAST(l.discount_value, (100)::numeric)) / 100.0)
                            WHEN (l.discount_kind = 'amount'::text) THEN LEAST(l.discount_value, (l.qty * l.unit_price))
                            ELSE (0)::numeric
                        END, 2)) AS amount
                   FROM invoice_lines l) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_invoice_totals as  SELECT invoice_id,
    n_lines,
    gross,
    line_discount,
    subtotal,
    invoice_discount,
    taxable_base,
    tax,
    total,
    paid,
    last_paid_on,
    balance,
    state
   FROM ( SELECT q_1.invoice_id,
            q_1.n_lines,
            q_1.gross,
            q_1.line_discount,
            q_1.subtotal,
            q_1.invoice_discount,
            q_1.taxable_base,
            q_1.tax,
            q_1.total,
            q_1.paid,
            q_1.last_paid_on,
            q_1.balance,
            q_1.state
           FROM ( WITH li AS (
                         SELECT v_invoice_line_calc.invoice_id,
                            count(*) AS n_lines,
                            COALESCE(sum(v_invoice_line_calc.gross), (0)::numeric) AS gross,
                            COALESCE(sum(v_invoice_line_calc.line_discount), (0)::numeric) AS line_discount,
                            COALESCE(sum(v_invoice_line_calc.amount), (0)::numeric) AS subtotal,
                            COALESCE(sum(v_invoice_line_calc.amount) FILTER (WHERE v_invoice_line_calc.taxable), (0)::numeric) AS taxable_subtotal
                           FROM v_invoice_line_calc
                          GROUP BY v_invoice_line_calc.invoice_id
                        ), pay AS (
                         SELECT invoice_payments.invoice_id,
                            COALESCE(sum(invoice_payments.amount), (0)::numeric) AS paid,
                            max(invoice_payments.paid_on) AS last_paid_on
                           FROM invoice_payments
                          GROUP BY invoice_payments.invoice_id
                        ), d AS (
                         SELECT i.id AS invoice_id,
                            COALESCE(li.n_lines, (0)::bigint) AS n_lines,
                            COALESCE(li.gross, (0)::numeric) AS gross,
                            COALESCE(li.line_discount, (0)::numeric) AS line_discount,
                            COALESCE(li.subtotal, (0)::numeric) AS subtotal,
                            COALESCE(li.taxable_subtotal, (0)::numeric) AS taxable_subtotal,
                            round(
                                CASE
                                    WHEN (i.discount_kind = 'percent'::text) THEN ((COALESCE(li.subtotal, (0)::numeric) * LEAST(i.discount_value, (100)::numeric)) / 100.0)
                                    WHEN (i.discount_kind = 'amount'::text) THEN LEAST(i.discount_value, COALESCE(li.subtotal, (0)::numeric))
                                    ELSE (0)::numeric
                                END, 2) AS invoice_discount,
                            COALESCE(pay.paid, (0)::numeric) AS paid,
                            pay.last_paid_on,
                            i.tax_enabled,
                            i.tax_rate,
                            i.status,
                            i.due_date,
                            i.sent_at
                           FROM ((invoices i
                             LEFT JOIN li ON ((li.invoice_id = i.id)))
                             LEFT JOIN pay ON ((pay.invoice_id = i.id)))
                        )
                 SELECT d.invoice_id,
                    d.n_lines,
                    d.gross,
                    d.line_discount,
                    d.subtotal,
                    d.invoice_discount,
                    round(GREATEST((d.taxable_subtotal -
                        CASE
                            WHEN (d.subtotal > (0)::numeric) THEN (d.invoice_discount * (d.taxable_subtotal / d.subtotal))
                            ELSE (0)::numeric
                        END), (0)::numeric), 2) AS taxable_base,
                        CASE
                            WHEN d.tax_enabled THEN round(((GREATEST((d.taxable_subtotal -
                            CASE
                                WHEN (d.subtotal > (0)::numeric) THEN (d.invoice_discount * (d.taxable_subtotal / d.subtotal))
                                ELSE (0)::numeric
                            END), (0)::numeric) * d.tax_rate) / 100.0), 2)
                            ELSE (0)::numeric
                        END AS tax,
                    ((d.subtotal - d.invoice_discount) +
                        CASE
                            WHEN d.tax_enabled THEN round(((GREATEST((d.taxable_subtotal -
                            CASE
                                WHEN (d.subtotal > (0)::numeric) THEN (d.invoice_discount * (d.taxable_subtotal / d.subtotal))
                                ELSE (0)::numeric
                            END), (0)::numeric) * d.tax_rate) / 100.0), 2)
                            ELSE (0)::numeric
                        END) AS total,
                    d.paid,
                    d.last_paid_on,
                    (((d.subtotal - d.invoice_discount) +
                        CASE
                            WHEN d.tax_enabled THEN round(((GREATEST((d.taxable_subtotal -
                            CASE
                                WHEN (d.subtotal > (0)::numeric) THEN (d.invoice_discount * (d.taxable_subtotal / d.subtotal))
                                ELSE (0)::numeric
                            END), (0)::numeric) * d.tax_rate) / 100.0), 2)
                            ELSE (0)::numeric
                        END) - d.paid) AS balance,
                        CASE
                            WHEN (d.status = 'void'::text) THEN 'void'::text
                            WHEN (d.status = 'draft'::text) THEN 'draft'::text
                            WHEN ((d.paid > (0)::numeric) AND (d.paid >= ((d.subtotal - d.invoice_discount) +
                            CASE
                                WHEN d.tax_enabled THEN round(((GREATEST((d.taxable_subtotal -
                                CASE
                                    WHEN (d.subtotal > (0)::numeric) THEN (d.invoice_discount * (d.taxable_subtotal / d.subtotal))
                                    ELSE (0)::numeric
                                END), (0)::numeric) * d.tax_rate) / 100.0), 2)
                                ELSE (0)::numeric
                            END))) THEN 'paid'::text
                            WHEN (d.paid > (0)::numeric) THEN 'partial'::text
                            WHEN ((d.due_date IS NOT NULL) AND (d.due_date < CURRENT_DATE)) THEN 'overdue'::text
                            ELSE 'sent'::text
                        END AS state
                   FROM d) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_invoices_list as  SELECT id,
    invoice_no,
    status,
    issue_date,
    due_date,
    currency,
    ledger,
    bill_to_actor_id,
    event_id,
    sent_at,
    viewed_at,
    paid_at,
    pdf_path,
    created_at,
    public_token,
    bill_to,
    bill_to_email,
    event_name,
    event_date,
    n_lines,
    subtotal,
    line_discount,
    invoice_discount,
    tax,
    total,
    paid,
    balance,
    state,
    last_paid_on
   FROM ( SELECT q_1.id,
            q_1.invoice_no,
            q_1.status,
            q_1.issue_date,
            q_1.due_date,
            q_1.currency,
            q_1.ledger,
            q_1.bill_to_actor_id,
            q_1.event_id,
            q_1.sent_at,
            q_1.viewed_at,
            q_1.paid_at,
            q_1.pdf_path,
            q_1.created_at,
            q_1.public_token,
            q_1.bill_to,
            q_1.bill_to_email,
            q_1.event_name,
            q_1.event_date,
            q_1.n_lines,
            q_1.subtotal,
            q_1.line_discount,
            q_1.invoice_discount,
            q_1.tax,
            q_1.total,
            q_1.paid,
            q_1.balance,
            q_1.state,
            q_1.last_paid_on
           FROM ( SELECT i.id,
                    i.invoice_no,
                    i.status,
                    i.issue_date,
                    i.due_date,
                    i.currency,
                    i.ledger,
                    i.bill_to_actor_id,
                    i.event_id,
                    i.sent_at,
                    i.viewed_at,
                    i.paid_at,
                    i.pdf_path,
                    i.created_at,
                    i.public_token,
                    COALESCE(i.bill_to_name, a.display_name) AS bill_to,
                    COALESCE(i.bill_to_email, a.email) AS bill_to_email,
                    e.name AS event_name,
                    e.event_date,
                    t.n_lines,
                    t.subtotal,
                    t.line_discount,
                    t.invoice_discount,
                    t.tax,
                    t.total,
                    t.paid,
                    t.balance,
                    t.state,
                    t.last_paid_on
                   FROM (((invoices i
                     LEFT JOIN actors a ON ((a.id = i.bill_to_actor_id)))
                     LEFT JOIN events e ON ((e.id = i.event_id)))
                     LEFT JOIN v_invoice_totals t ON ((t.invoice_id = i.id)))
                  WHERE (i.deleted_at IS NULL)) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
create view v_income_invoiced as  SELECT income_id,
    invoice_id,
    invoice_no,
    status,
    state,
    balance
   FROM ( SELECT q_1.income_id,
            q_1.invoice_id,
            q_1.invoice_no,
            q_1.status,
            q_1.state,
            q_1.balance
           FROM ( SELECT l.income_id,
                    i.id AS invoice_id,
                    i.invoice_no,
                    i.status,
                    t.state,
                    t.balance
                   FROM ((invoice_lines l
                     JOIN invoices i ON (((i.id = l.invoice_id) AND (i.deleted_at IS NULL))))
                     LEFT JOIN v_invoice_totals t ON ((t.invoice_id = i.id)))
                  WHERE (l.income_id IS NOT NULL)) q_1
          WHERE internal_reader()) q
  WHERE finance_reader();
