-- 280_dj_costs.sql
--
-- An artist's COSTS, so the tool can say what a gig and a year actually made (received - costs), the way the back
-- end's event money panel and P&L do. OWNER-only like every dj_* table, anon-revoked, never joined into Come With's
-- books.
--
-- * dj_costs: one row per cost. booking_id optional - travel for a gig hangs off the gig; a controller or a
--   Rekordbox subscription is a cost of the business with no gig. Categories use the back end's expense names where
--   they fit (Travel, Equipment, Software, Marketing, Contractors, Meals / Event Supplies, Platform fees,
--   Professional Development) plus Music and Other, enforced by CHECK so a typo can't make a new category.
-- * A receipt is a dj_booking_files row with cost_id (same private bucket, same <uid>/ path rule).

begin;

create table public.dj_costs (
  id            uuid primary key default gen_random_uuid(),
  owner_user_id uuid not null default auth.uid() references public.profiles(id) on delete cascade,
  booking_id    uuid references public.dj_bookings(id) on delete set null,
  cost_date     date not null default current_date,
  amount        numeric(10,2) not null check (amount > 0),
  category      text not null check (category in ('Travel','Equipment','Software','Music','Marketing','Contractors',
                  'Meals / Event Supplies','Platform fees','Professional Development','Other')),
  description   text,
  created_at    timestamptz not null default now(),
  updated_at    timestamptz not null default now(),
  deleted_at    timestamptz
);
create index dj_costs_owner_date on public.dj_costs (owner_user_id, cost_date) where deleted_at is null;
create index dj_costs_booking on public.dj_costs (booking_id);
create trigger dj_costs_guard before insert or update on public.dj_costs
  for each row execute function public.dj_child_guard();
create trigger dj_costs_stamp before update on public.dj_costs
  for each row execute function public.dj_owner_stamp();
alter table public.dj_costs enable row level security;
create policy dj_costs_owner on public.dj_costs for all to authenticated
  using (owner_user_id = auth.uid()) with check (owner_user_id = auth.uid() and public.dj_is_artist());
revoke all on public.dj_costs from anon;

alter table public.dj_booking_files add column if not exists cost_id uuid references public.dj_costs(id) on delete set null;

notify pgrst, 'reload schema';

commit;
