-- ============================================================
-- COME WITH - 312 merge two actors (Keith, 2026-12-26: "build the merge for actors in the back end")
--
-- merge_actors(keep, drop, check): one transaction. p_check = true writes nothing and returns what WOULD move, so the
-- preview and the merge can never disagree. Every foreign key to actors is read from the catalogue, so a table added
-- later is covered without touching this. Links that are NOT foreign keys are listed by hand: the artist_ids arrays,
-- files / taggables (subject_type 'actor') and the artist ids inside events.recap_videos.
--
-- Master admins only: it moves payees, and with them the 1099 picture. Amounts are never changed.
-- An actor with a login is never merged away (actors.user_id is what makes someone an artist or a staff alias).
-- The merged actor is archived with merged_into set, never deleted. A value the kept one already has wins; the other
-- value goes in the notes.
-- ============================================================
begin;

alter table public.actors add column if not exists merged_into uuid references public.actors(id);
comment on column public.actors.merged_into is '312: archived because it was merged into this actor (merge_actors).';

create or replace function public.merge_actors(p_keep uuid, p_drop uuid, p_check boolean default false)
returns jsonb language plpgsql security definer set search_path to 'public' as $function$
declare
  k public.actors; d public.actors; r record; n bigint; moves jsonb := '{}'; shared jsonb; other jsonb; extra text; dtax boolean;
begin
  if not public.is_master_admin() then raise exception 'Only a master admin can merge actors.' using errcode = '42501'; end if;
  if p_keep = p_drop then raise exception 'Pick two different actors.'; end if;
  perform 1 from public.actors where id in (p_keep, p_drop) order by id for update;
  select * into k from public.actors where id = p_keep and deleted_at is null;
  select * into d from public.actors where id = p_drop and deleted_at is null;
  if k.id is null or d.id is null then raise exception 'One of them is archived. Set it active first.'; end if;
  if k.kind <> d.kind then raise exception 'One is a person and the other is an org. Change the Kind of one of them first.'; end if;
  if d.user_id is not null and d.user_id is distinct from k.user_id then
    raise exception '% has a login, so it cannot be merged away.%', d.display_name, case when k.user_id is null then ' Keep that one instead.' else ' Both have their own login.' end;
  end if;

  -- what points at the one going away
  for r in
    select c.conrelid::regclass::text t, a.attname::text col, false arr from pg_constraint c join pg_attribute a on a.attrelid = c.conrelid and a.attnum = c.conkey[1]
     where c.contype = 'f' and c.confrelid = 'public.actors'::regclass and cardinality(c.conkey) = 1
    union all
    select format('%I', c.table_name), c.column_name, true from information_schema.columns c join information_schema.tables t using (table_schema, table_name)
     where c.table_schema = 'public' and t.table_type = 'BASE TABLE' and c.column_name = 'artist_ids' and c.udt_name = '_uuid'
  loop
    execute format(case when r.arr then 'select count(*) from %s where $1 = any(%I)' else 'select count(*) from %s where %I = $1' end, r.t, r.col) into n using d.id;
    if n > 0 then moves := moves || jsonb_build_object(r.t || '.' || r.col, n); end if;
  end loop;
  select count(*) into n from public.files where subject_type = 'actor' and subject_id = d.id; if n > 0 then moves := moves || jsonb_build_object('files.subject_id', n); end if;
  select count(*) into n from public.taggables where subject_type = 'actor' and subject_id = d.id; if n > 0 then moves := moves || jsonb_build_object('taggables.subject_id', n); end if;
  select count(*) into n from public.events where recap_videos::text like '%' || d.id || '%'; if n > 0 then moves := moves || jsonb_build_object('events.recap_videos', n); end if;

  -- on the same event twice: one line survives, with both roles
  select coalesce(jsonb_agg(jsonb_build_object('event', e.name, 'date', e.event_date, 'keep_role', x.role, 'drop_role', y.role, 'keep_fee', x.fee, 'drop_fee', y.fee) order by e.event_date), '[]')
    into shared from public.event_participants x join public.event_participants y on y.event_id = x.event_id and y.actor_id = d.id join public.events e on e.id = x.event_id where x.actor_id = k.id;
  -- both filled in and different: the kept one wins, the other is written in the notes
  select coalesce(jsonb_agg(jsonb_build_object('field', l, 'keep', kv, 'drop', dv)), '[]'), string_agg('Other ' || lower(l) || ': ' || dv, E'\n') into other, extra from (values
      ('Name', d.display_name, k.display_name), ('Legal name', d.legal_name, k.legal_name), ('Email', d.email, k.email), ('Phone', d.phone, k.phone),
      ('Instagram', d.instagram, k.instagram), ('Website', d.website, k.website), ('SoundCloud', d.soundcloud, k.soundcloud), ('TikTok', d.tiktok, k.tiktok),
      ('Bio', d.bio, k.bio), ('Based in', d.based_in, k.based_in), ('Genres', d.genres, k.genres), ('1099 status', d.tax_1099_status, k.tax_1099_status),
      ('Org', (select display_name from public.actors where id = d.org_id and id <> k.id), (select display_name from public.actors where id = k.org_id and id <> d.id))) t(l, dv, kv)
    where nullif(btrim(dv), '') is not null and nullif(btrim(kv), '') is not null and lower(btrim(dv)) <> lower(btrim(kv));

  if p_check then
    return jsonb_build_object('moves', moves, 'shared_events', shared, 'other', other, 'loses_page', d.public_profile and not k.public_profile, 'page_link', d.public_profile);
  end if;

  -- 1. rows that can exist only once per actor: fold the second one into the first
  update public.event_participants x set
      roles = (select array_agg(v order by o) from (select v, min(o) o from unnest(array[x.role] || x.roles || array[y.role] || y.roles) with ordinality u(v, o) where v is not null group by v) z),
      fee = coalesce(x.fee, y.fee), set_start = coalesce(x.set_start, y.set_start), set_end = coalesce(x.set_end, y.set_end), bill_order = coalesce(x.bill_order, y.bill_order),
      is_contractor = coalesce(x.is_contractor, false) or coalesce(y.is_contractor, false),
      notes = nullif(concat_ws(E'\n', x.notes, case when y.notes is distinct from x.notes then y.notes end,
                case when x.fee is not null and y.fee is not null and x.fee <> y.fee then 'Merged from ' || d.display_name || ', whose fee here was $' || y.fee end), '')
    from public.event_participants y where x.actor_id = k.id and y.actor_id = d.id and y.event_id = x.event_id;
  delete from public.event_participants y using public.event_participants x where y.actor_id = d.id and x.actor_id = k.id and x.event_id = y.event_id;
  delete from public.actor_roles y using public.actor_roles x where y.actor_id = d.id and x.actor_id = k.id and x.role = y.role;
  delete from public.task_assignments y using public.task_assignments x where y.actor_id = d.id and x.actor_id = k.id and x.task_id = y.task_id and x.role = y.role;
  delete from public.artist_gig_hidden y using public.artist_gig_hidden x where y.actor_id = d.id and x.actor_id = k.id and x.event_id = y.event_id;
  update public.actor_vendor_details x set category = coalesce(x.category, y.category), account_ref = coalesce(x.account_ref, y.account_ref),
      default_payment_method = coalesce(x.default_payment_method, y.default_payment_method), typical_use = coalesce(x.typical_use, y.typical_use)
    from public.actor_vendor_details y where x.actor_id = k.id and y.actor_id = d.id;
  delete from public.actor_vendor_details y using public.actor_vendor_details x where y.actor_id = d.id and x.actor_id = k.id;
  update public.venue_contacts x set is_primary = coalesce(x.is_primary, false) or coalesce(y.is_primary, false), notes = nullif(concat_ws(E'\n', x.notes, case when y.notes is distinct from x.notes then y.notes end), '')
    from public.venue_contacts y where x.actor_id = k.id and y.actor_id = d.id and y.venue_id = x.venue_id and coalesce(y.function, '') = coalesce(x.function, '');
  delete from public.venue_contacts y using public.venue_contacts x where y.actor_id = d.id and x.actor_id = k.id and x.venue_id = y.venue_id and coalesce(x.function, '') = coalesce(y.function, '');
  delete from public.vendor_contacts where (vendor_actor_id, contact_actor_id) in ((k.id, d.id), (d.id, k.id));
  delete from public.vendor_contacts y using public.vendor_contacts x where y.vendor_actor_id = d.id and x.vendor_actor_id = k.id and x.contact_actor_id = y.contact_actor_id and coalesce(x.function, '') = coalesce(y.function, '');
  delete from public.vendor_contacts y using public.vendor_contacts x where y.contact_actor_id = d.id and x.contact_actor_id = k.id and x.vendor_actor_id = y.vendor_actor_id and coalesce(x.function, '') = coalesce(y.function, '');

  -- 2. the kept record
  dtax := coalesce(k.tax_1099_status, '') = '' and d.tax_1099_status is not null;
  update public.actors set
      legal_name = coalesce(nullif(legal_name, ''), d.legal_name), email = coalesce(nullif(email, ''), d.email), phone = coalesce(nullif(phone, ''), d.phone),
      instagram = coalesce(nullif(instagram, ''), d.instagram), website = coalesce(nullif(website, ''), d.website), soundcloud = coalesce(nullif(soundcloud, ''), d.soundcloud),
      tiktok = coalesce(nullif(tiktok, ''), d.tiktok), bio = coalesce(nullif(bio, ''), d.bio), photo_path = coalesce(nullif(photo_path, ''), d.photo_path),
      based_in = coalesce(nullif(based_in, ''), d.based_in), genres = coalesce(nullif(genres, ''), d.genres), socials = coalesce(d.socials, '{}') || coalesce(socials, '{}'),
      org_id = nullif(nullif(case when org_id is null or org_id = d.id then d.org_id else org_id end, k.id), d.id),
      tax_1099_status = case when dtax then d.tax_1099_status else tax_1099_status end,
      tax_1099_note = nullif(concat_ws(E'\n', tax_1099_note, case when d.tax_1099_note is distinct from tax_1099_note then d.tax_1099_note end), ''),
      notes = nullif(concat_ws(E'\n', notes, case when d.notes is distinct from notes then d.notes end, extra), '')
    where id = k.id;

  -- 3. everything else, lineups first: a payment to an artist finds its booking through the lineup
  for r in
    select c.conrelid::regclass::text t, a.attname::text col from pg_constraint c join pg_attribute a on a.attrelid = c.conrelid and a.attnum = c.conkey[1]
     where c.contype = 'f' and c.confrelid = 'public.actors'::regclass and cardinality(c.conkey) = 1
     order by (c.conrelid = 'public.event_participants'::regclass) desc, 1, 2
  loop
    execute format('update %s set %I = $1 where %I = $2', r.t, r.col, r.col) using k.id, d.id;
  end loop;
  for r in select format('%I', c.table_name) t from information_schema.columns c join information_schema.tables t using (table_schema, table_name)
     where c.table_schema = 'public' and t.table_type = 'BASE TABLE' and c.column_name = 'artist_ids' and c.udt_name = '_uuid' loop
    execute format('update %s set artist_ids = (select array_agg(v order by o) from (select v, min(o) o from unnest(array_replace(artist_ids, $2, $1)) with ordinality u(v, o) group by v) z) where $2 = any(artist_ids)', r.t) using k.id, d.id;
  end loop;
  update public.files set subject_id = k.id where subject_type = 'actor' and subject_id = d.id;
  delete from public.taggables y using public.taggables x where y.subject_type = 'actor' and x.subject_type = 'actor' and y.subject_id = d.id and x.subject_id = k.id and x.tag_id = y.tag_id;
  update public.taggables set subject_id = k.id where subject_type = 'actor' and subject_id = d.id;
  update public.events e set recap_videos = (
      select jsonb_agg(case when jsonb_typeof(v -> 'artist_ids') = 'array'
               then jsonb_set(v, '{artist_ids}', (select coalesce(jsonb_agg(i order by o), '[]') from (select i, min(o) o from jsonb_array_elements(v -> 'artist_ids') with ordinality q(i, o) group by i) z)) else v end order by ord)
        from jsonb_array_elements(replace(e.recap_videos::text, d.id::text, k.id::text)::jsonb) with ordinality w(v, ord))
    where jsonb_typeof(e.recap_videos) = 'array' and e.recap_videos::text like '%' || d.id || '%';

  update public.actors set deleted_at = now(), merged_into = k.id, public_profile = false, user_id = null where id = d.id;
  return jsonb_build_object('kept', k.id, 'name', k.display_name, 'moves', moves);
end $function$;

revoke all on function public.merge_actors(uuid, uuid, boolean) from public, anon;
grant execute on function public.merge_actors(uuid, uuid, boolean) to authenticated;

commit;
