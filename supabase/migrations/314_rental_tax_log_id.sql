-- COME WITH - 314 rental_tax_log gets an id
-- audit_log.row_id is NOT NULL and the audit trigger reads it from `id` (or `key`). 313 keyed this table by agreement_id
-- only, so Mark paid failed on prod (cleanly: income, tax row and stamp are one transaction). The table is still empty.
begin;
alter table public.rental_tax_log add column id uuid not null default gen_random_uuid() unique;
commit;
