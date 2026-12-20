-- 271_berky_booking_history.sql
--
-- Keith's own booking history (as the artist Berky) loaded into the DJ booking tool, as if he had used it
-- all year. DATA ONLY. Keith's rulings (2026-12-20):
--   * ALL engagements go in, labelled by engagement: DJ sets, hosting (Lost Lands), production crew
--     (Hulaween, Come With Consulting), blackjack dealing (Vampire Ball, Refuge Halloween).
--   * Come With's OWN events he DJ'd unpaid: fee $0, noted "Own event". Production gigs with no fee on
--     record (Maxwell House, Christmas Eve Eve) stay NULL = not set. Never invent a fee.
--   * Upcoming: Christmas Eve Eve (12/23) and Dance Infusion #4 (3/6/2027), both confirmed.
-- Money is from prod: the fee = what was earned; reimbursed expenses are NOT fee (Hulaween's $951.24);
-- in-kind pay counts (Hulaween $1,350 rev-share, §118). paid_on = the invoice's paid_at (when money came).
-- Public: only DJ sets on events that are already public/featured. Non-DJ work is never public.
-- Each row is keyed external_ref 'cw:<event id>', so a re-run inserts nothing. Asserts 17 events resolve.
-- Rows are owned by the site owner's login and his actor (Berky).

begin;

create temp table t_hist (d date, name_like text, engagement text, status text, fee numeric, paid numeric,
  paid_on date, method text, promoter text, own boolean, notes text) on commit drop;
insert into t_hist values
 ('2025-09-08','Dance Infusion #1%','dj_set','played',0,null,null,null,null,true,null),
 ('2026-01-17','Crossroads Caf%Showcase%','dj_set','played',0,null,null,null,null,true,null),
 ('2026-04-16','Maxwell House%','dj_set','played',null,null,null,null,null,false,'Come With Production gig, b2b with KRNeY. No fee on record.'),
 ('2026-04-18','DI Artist Showcase%','dj_set','played',0,null,null,null,null,true,null),
 ('2026-05-09','Dance Infusion #2%','dj_set','played',0,null,null,null,null,true,null),
 ('2026-05-17','Henry Artist Showcase%','dj_set','played',0,null,null,null,null,true,null),
 ('2026-06-13','Knicks G5%','dj_set','played',0,null,null,null,null,true,null),
 ('2026-07-04','July 4th Weekend%','dj_set','played',0,null,null,null,null,true,null),
 ('2026-07-11','Come With 7-11%','dj_set','played',0,null,null,null,null,true,null),
 ('2026-08-16','Frick Frack','dj_set','played',361,361,'2026-09-28','Invoice CW-2026-0001','Frick Frack BlackJack',false,'Come With Production: DJ set + production. Invoiced CW-2026-0001.'),
 ('2026-09-14','Lost Lands','hosting','played',1200,1200,'2026-11-09','Invoice CW-2026-0002','JSD Drip',false,'Hosting with Juice / Frick Frack BlackJack / JSD Drip. Invoiced CW-2026-0002.'),
 ('2026-10-12','Hulaween','production','played',1350,1350,'2026-10-21','In kind (joggers rev-share buy-in)','JSD Drip',false,'Come With Consulting crew for JSD Drip. Paid in kind (rev-share buy-in). $951.24 of travel expenses reimbursed separately, not part of the fee. Invoices CWC-2026-0001 / 0002.'),
 ('2026-10-30','Vampire Ball','other','played',125,125,'2026-12-17','Invoice CW-2026-0003','Frick Frack BlackJack',false,'Blackjack dealer. Invoiced CW-2026-0003.'),
 ('2026-10-31','Refuge Halloween','other','played',225,225,'2026-12-17','Invoice CW-2026-0004','Frick Frack BlackJack',false,'Blackjack dealer: $125 + $100 overtime. Invoiced CW-2026-0004.'),
 ('2026-11-14','Dance Infusion #3%','dj_set','played',0,null,null,null,null,true,null),
 ('2026-12-23','Christmas Eve Eve%','dj_set','confirmed',null,null,null,null,null,false,'Come With Production. Fee not set yet.'),
 ('2027-03-06','Dance Infusion #4%','dj_set','confirmed',0,null,null,null,null,true,null);

create temp table t_res on commit drop as
select h.*, e.id event_id, e.name event_name, v.name venue_name, v.city, (e.is_public or e.is_featured) ev_public,
       pa.display_name p_name, pa.email p_email
from t_hist h
join public.events e on e.event_date = h.d and e.name ilike h.name_like and e.deleted_at is null
left join public.venues v on v.id = e.venue_id
left join public.actors pa on pa.display_name = h.promoter and pa.deleted_at is null;

do $$ declare n int; m int; begin
  select count(*), count(distinct event_id) into n, m from t_res;
  if n <> 17 or m <> 17 then raise exception 'expected 17 events to resolve, got % rows / % distinct', n, m; end if;
end $$;

insert into public.dj_bookings (owner_user_id, actor_id, status, engagement, event_date, event_name, venue_name, city,
  promoter_name, promoter_company, promoter_email, fee, notes, is_public, source, external_ref, come_with_event_id, created_at)
select (select id from public.profiles where is_owner), '09939421-2095-4151-b943-2d943bf83615',
       r.status, r.engagement, r.d, r.event_name, r.venue_name, r.city,
       null, case when r.own then 'Come With' else r.p_name end, case when r.own then null else r.p_email end,
       r.fee, coalesce(r.notes, case when r.own then 'Own event (Come With). Unpaid.' end),
       (r.engagement = 'dj_set' and r.ev_public), 'import', 'cw:' || r.event_id, r.event_id,
       least(r.d - 21, now()::date)::timestamptz
from t_res r
on conflict (owner_user_id, external_ref) where external_ref is not null do nothing;

insert into public.dj_booking_payments (booking_id, owner_user_id, amount, paid_on, kind, method)
select b.id, b.owner_user_id, r.paid, r.paid_on, 'balance', r.method
from t_res r join public.dj_bookings b on b.external_ref = 'cw:' || r.event_id
 and b.owner_user_id = (select id from public.profiles where is_owner)
where r.paid is not null
  and not exists (select 1 from public.dj_booking_payments p where p.booking_id = b.id);

do $$ declare n int; s numeric; begin
  select count(*) into n from public.dj_bookings where owner_user_id = (select id from public.profiles where is_owner) and external_ref like 'cw:%';
  select coalesce(sum(p.amount),0) into s from public.dj_booking_payments p join public.dj_bookings b on b.id = p.booking_id
   where b.owner_user_id = (select id from public.profiles where is_owner);
  if n <> 17 then raise exception 'expected 17 bookings, have %', n; end if;
  if s <> 3261 then raise exception 'expected $3,261 received, have %', s; end if;
end $$;

commit;
