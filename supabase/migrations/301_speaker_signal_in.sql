-- 301: what cable a speaker takes. ts = 1/4 inch (the KRK booth monitor), xlr = one XLR,
-- xlr_stereo = a pair takes one each, but a single one takes both left and right (Wave 8).
begin;
alter table public.equipment_inventory add column if not exists signal_in text check (signal_in in ('xlr', 'xlr_stereo', 'ts'));
do $$ declare n int; begin
  update equipment_inventory set signal_in = case serial_number when 'S005' then 'ts' when 'S003' then 'xlr' else 'xlr_stereo' end
   where serial_number in ('S003', 'S005', 'S007', 'S008') and part = 'device' and deleted_at is null;
  get diagnostics n = row_count; if n <> 4 then raise exception 'speakers %', n; end if;
  update equipment_inventory set used_with = '{speaker,mixer,interface}' where serial_number = 'W008' and part = 'ts' and deleted_at is null;
  get diagnostics n = row_count; if n <> 1 then raise exception 'ts %', n; end if;
end $$;
commit;
