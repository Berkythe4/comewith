-- 297: a piece of gear links to its purchase document (receipt / quote).
-- Path in the PRIVATE `receipts` bucket; the same file sits on the matching expenses.
-- Additive. No new object, so no new grants.
begin;
alter table public.equipment_inventory add column if not exists receipt_path text;
comment on column public.equipment_inventory.receipt_path is
  'Purchase document, path in the private receipts bucket. One file may serve many items.';
commit;
