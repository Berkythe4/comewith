-- 300: gear knows what it is FOR and what kind of part it is, so the assign picker can show everything
-- for CDJs / mixers / speakers in one search and work out what a rig still needs (assets/gear-needs.js).
-- Also: Radio + Scene Map for every staff role (Keith, 2026-12-23).
begin;
set local lock_timeout = '10s';
alter table public.equipment_inventory
  add column if not exists used_with text[] not null default '{}',
  add column if not exists part text,
  add column if not exists pieces integer not null default 1 check (pieces > 0);
alter table public.equipment_inventory add constraint equipment_used_with_check
  check (used_with <@ array['cdj', 'mixer', 'speaker', 'interface']);
alter table public.equipment_inventory add constraint equipment_part_check
  check (part in ('device', 'power', 'rca', 'ethernet', 'switch', 'digital', 'xlr', 'rca_xlr', 'ts', 'usb', 'strip',
                  'case', 'stand', 'wireless', 'headphones', 'other', 'listing'));
comment on column public.equipment_inventory.pieces is 'How many physical pieces this row is ("XLR 25 ft x2" = 2).';
comment on column public.equipment_inventory.part is 'listing = a rental price line for units tracked separately; never assignable.';

do $$
declare n int; r record; keith text := 'Came in the box with the unit (Keith, 2026-12-23). ';
begin
  if exists (select 1 from equipment_inventory where serial_number ~ '^W0(3[5-9]|4[0-8])$') then raise exception 'tags taken'; end if;

  -- The cables that came with the new gear.
  for r in select * from (values ('C','D006',35),('D','D007',36),('E','D008',37),('F','D009',38)) v(u, tag, i) loop
    insert into equipment_inventory (name, category, brand, serial_number, status, notes, used_with, part)
    select x.nm || ' (CDJ Unit ' || r.u || ')', 'Wire', 'for cdj', 'W0' || (r.i + x.off), d.status, keith, '{cdj}', x.p
      from equipment_inventory d, (values ('CDJ power cable', 0, 'power'), ('CDJ RCA-RCA cable', 4, 'rca'), ('CDJ ethernet cable', 8, 'ethernet')) x(nm, off, p)
     where d.serial_number = r.tag and d.deleted_at is null;
  end loop;
  insert into equipment_inventory (name, category, brand, serial_number, status, notes, used_with, part)
  select 'Mixer power cable (' || v.m || ')', 'Wire', 'for mixer', v.w, d.status, keith, '{mixer}', 'power'
    from (values ('DJM-V10', 'W047', 'D010'), ('DJM-A9', 'W048', 'D011')) v(m, w, d) join equipment_inventory d on d.serial_number = v.d and d.deleted_at is null;

  -- Marked wishlist, but loaded at real events: owned.
  update equipment_inventory set status = 'available', pieces = case when name like 'CAT6%' then 3 else 2 end
   where status = 'wishlist' and name in ('CAT6 Ethernet 10 ft x3', 'XLR cable 25 ft x2');
  get diagnostics n = row_count; if n <> 2 then raise exception 'owned cables %', n; end if;
  update equipment_inventory set pieces = 2 where serial_number = 'A017' or name in ('XLR cable 50 ft x2', 'RCA cable 10 ft pair x2', 'USB C<>C 5 3ft X2');

  n := 0;
  for r in select * from (values
    ('{D006,D007,D008,D009}', '{cdj}', 'device'), ('{D010,D011}', '{mixer}', 'device'),
    ('{S003,S005,S006,S007,S008}', '{speaker}', 'device'), ('{M004}', '{interface}', 'device'),
    ('{W003,W004,W005}', '{cdj}', 'power'), ('{W001,W002,W007,W026}', '{speaker}', 'power'),
    ('{W011,W012}', '{cdj}', 'rca'), ('{W009,W010}', '{speaker}', 'rca'),
    ('{W013,W014,W015}', '{cdj}', 'ethernet'), ('{W016,W017}', '{cdj,mixer}', 'ethernet'),
    ('{A010}', '{cdj,mixer}', 'switch'), ('{W025,W027}', '{cdj,mixer}', 'digital'),
    ('{W028,W029,W032,W033,W034}', '{speaker,mixer,interface}', 'xlr'),
    ('{W030,W031}', '{speaker,mixer,interface}', 'rca_xlr'), ('{W008}', '{speaker,interface}', 'ts'),
    ('{W019,W020,W021,W022,W023,W024}', '{interface}', 'usb'), ('{W018}', '{cdj,mixer,speaker,interface}', 'strip'),
    ('{A011,A012,A013,A014}', '{cdj}', 'case'), ('{A015,A016}', '{mixer}', 'case'),
    ('{A017}', '{speaker}', 'stand'), ('{A008,A009}', '{speaker,mixer}', 'wireless'), ('{M003}', '{mixer,interface}', 'other')
  ) v(tags, uw, p) loop
    update equipment_inventory set used_with = r.uw::text[], part = r.p
     where serial_number = any (r.tags::text[]) and status <> 'retired' and deleted_at is null;
    get diagnostics n = row_count;
    if n <> cardinality(r.tags::text[]) then raise exception '% matched %', r.tags, n; end if;
  end loop;
  update equipment_inventory set used_with = v.uw::text[], part = v.p
    from (values ('CAT6 Ethernet 10 ft x3', '{cdj,mixer}', 'ethernet'), ('XLR cable 25 ft x2', '{speaker,mixer,interface}', 'xlr'),
                 ('XLR cable 50 ft x2', '{speaker,mixer,interface}', 'xlr'), ('RCA cable 10 ft pair x2', '{cdj,mixer}', 'rca'),
                 ('Pioneer CDJ Dual Stand', '{cdj}', 'stand'), ('Desk Mount 4 KRK', '{speaker}', 'stand'), ('DJ Headphones', '{mixer}', 'headphones'),
                 ('Pioneer CDJ-3000 (Pair)', '{cdj}', 'listing'), ('Alpha Theta Wave 8 Speaker (Pair)', '{speaker}', 'listing')) v(nm, uw, p)
   where name = v.nm and status <> 'retired' and deleted_at is null;

  -- What travels with each unit.
  insert into equipment_components (parent_id, child_id)
  select p.id, c.id from (values ('D006','{W035,W039,W043,A011}'), ('D007','{W036,W040,W044,A012}'), ('D008','{W037,W041,W045,A013}'),
      ('D009','{W038,W042,W046,A014}'), ('D010','{W047,A015}'), ('D011','{W048,A016}')) v(p, kids)
    join equipment_inventory p on p.serial_number = v.p and p.deleted_at is null
    join equipment_inventory c on c.serial_number = any (v.kids::text[]) and c.deleted_at is null
   where not exists (select 1 from equipment_components e where e.parent_id = p.id and e.child_id = c.id);
  get diagnostics n = row_count; if n <> 20 then raise exception 'bundles %', n; end if;

  update module_registry set default_roles = '{operations,marketing,full,partners}' where key in ('ra-market', 'market');
  insert into module_registry (key, label, nav_group, sort_order, built, signed_off, master_only, default_roles)
  values ('scene-map', '🗺️ Scene Map', 'Radio', 30, true, true, false, '{operations,marketing,full,partners}')
  on conflict (key) do update set default_roles = excluded.default_roles, built = true, signed_off = true;
end $$;
commit;
