-- 295_user_notes_response_times.sql
-- Keith, 2026-12-21: "add the same exact notes feature that exists in the backend on the front end. User notes should
-- be priority entries and we need KPI response times."
--
-- * SAME table (feedback_log), so a DJ's note lands in the team's Notes page. origin='user' marks it: it came from the
--   artist tool, whoever typed it, and the dashboard lists it first.
-- * feedback_log's RLS does not change (Notes-module access only). A DJ reaches their OWN notes through five
--   security-definer functions, so status, assignee and the response stamps are never theirs to write.
-- * feedback_replies: the thread. by_team=true from the dashboard, false from the DJ tool.
-- * RESPONSE = the first thing the user can SEE: a team reply, or the note marked done. Assigning it is not a response.
--   Stamped here (first_response_at, resolved_at), never by the client. Reopening clears resolved_at only.
-- * v_user_note_kpis (last 90 days) is the one definition of the numbers. A note unanswered for over 24 h counts as a
--   miss in within_24h_pct, so ignoring a note cannot improve the score; no notes = null, never 0.
begin;

alter table public.feedback_log
  add column origin text not null default 'team' check (origin in ('team','user')),
  add column first_response_at timestamptz,
  add column first_response_by uuid references public.profiles(id) on delete set null,
  add column resolved_at timestamptz,
  add column author_seen_at timestamptz;
create index feedback_log_user_idx on public.feedback_log (created_by, created_at desc) where origin = 'user';

create table public.feedback_replies (
  id         uuid primary key default gen_random_uuid(),
  note_id    uuid not null references public.feedback_log(id) on delete cascade,
  author_id  uuid default auth.uid() references public.profiles(id) on delete set null,
  by_team    boolean not null default true,
  body       text not null check (char_length(btrim(body)) between 1 and 4000),
  created_at timestamptz not null default now()
);
create index feedback_replies_note on public.feedback_replies (note_id, created_at);
alter table public.feedback_replies enable row level security;
revoke all on public.feedback_replies from anon;
create policy "Notes module reads replies" on public.feedback_replies for select to authenticated
  using (public.user_can_access_module('notes'));
create policy "Notes module replies as the team" on public.feedback_replies for insert to authenticated
  with check (public.user_can_access_module('notes') and by_team and author_id = auth.uid());

create or replace function public.feedback_log_stamp_response() returns trigger language plpgsql set search_path = public as $$
begin
  if new.status = 'done' and old.status is distinct from 'done' then
    new.resolved_at := now();
    if new.origin = 'user' and new.first_response_at is null then
      new.first_response_at := now(); new.first_response_by := auth.uid();
    end if;
  elsif new.status = 'open' and old.status = 'done' then
    new.resolved_at := null;
  end if;
  return new;
end $$;
create trigger feedback_log_stamp_response before update of status on public.feedback_log
  for each row execute function public.feedback_log_stamp_response();

create or replace function public.feedback_reply_stamp() returns trigger language plpgsql security definer set search_path = public as $$
begin
  if new.by_team then
    update feedback_log set first_response_at = new.created_at, first_response_by = new.author_id
     where id = new.note_id and origin = 'user' and first_response_at is null;
  end if;
  return null;
end $$;
revoke all on function public.feedback_reply_stamp() from public, anon, authenticated;
create trigger feedback_reply_stamp after insert on public.feedback_replies
  for each row execute function public.feedback_reply_stamp();

-- Bell for the team. Never fails the user's save.
create or replace function public.dj_note_bell(p_note uuid, p_title text, p_body text) returns void
language plpgsql security definer set search_path = public as $$
begin
  insert into notifications (user_id, from_user_id, kind, title, body, subject_type, subject_id)
  select p.id, auth.uid(), 'user_note', p_title, left(p_body, 160), 'note', p_note
    from profiles p
   where p.deleted_at is null and p.id is distinct from auth.uid()
     and (p.role = 'master_admin' or p.id = (select assigned_to from feedback_log where id = p_note));
exception when others then raise warning 'user_note bell failed: %', sqlerrm;
end $$;
revoke all on function public.dj_note_bell(uuid, text, text) from public, anon, authenticated;

create or replace function public.dj_note_save(p_id uuid, p_type text, p_note text, p_page text) returns uuid
language plpgsql security definer set search_path = public as $$
declare v_id uuid; v_who text;
begin
  if not dj_is_artist() then raise exception 'Artist accounts only'; end if;
  if char_length(btrim(coalesce(p_note, ''))) not between 1 and 4000 then raise exception 'Write a note (up to 4,000 characters)'; end if;
  if p_id is null then
    if (select count(*) from feedback_log where created_by = auth.uid() and origin = 'user' and created_at > now() - interval '1 day') >= 50 then
      raise exception 'That is 50 notes today - try again tomorrow'; end if;
    insert into feedback_log (created_by, type, note, page, origin, author_seen_at)
    values (auth.uid(), p_type, btrim(p_note), left('DJ tool: ' || coalesce(nullif(btrim(p_page), ''), 'General'), 120), 'user', now())
    returning id into v_id;
    select display_name into v_who from actors where user_id = auth.uid() and deleted_at is null limit 1;
    perform dj_note_bell(v_id, 'User note from ' || coalesce(v_who, 'an artist') || ' (' || p_type || ')', btrim(p_note));
  else
    update feedback_log set type = p_type, note = btrim(p_note), page = left('DJ tool: ' || coalesce(nullif(btrim(p_page), ''), 'General'), 120)
     where id = p_id and created_by = auth.uid() and origin = 'user' and first_response_at is null and status = 'open' returning id into v_id;
    if v_id is null then raise exception 'Come With has already answered this note - reply to it instead'; end if;
  end if;
  return v_id;
end $$;

create or replace function public.dj_note_delete(p_id uuid) returns void
language plpgsql security definer set search_path = public as $$
begin
  delete from feedback_log where id = p_id and created_by = auth.uid() and origin = 'user' and first_response_at is null and status = 'open';
  if not found then raise exception 'Come With has already answered this note, so it stays on record'; end if;
end $$;

-- A reply to a note marked done reopens it: "that didn't fix it" must not vanish into the Done list.
create or replace function public.dj_note_reply(p_id uuid, p_body text) returns void
language plpgsql security definer set search_path = public as $$
declare v_who text;
begin
  perform 1 from feedback_log where id = p_id and created_by = auth.uid() and origin = 'user';
  if not found or not dj_is_artist() then raise exception 'Note not found'; end if;
  insert into feedback_replies (note_id, author_id, by_team, body) values (p_id, auth.uid(), false, btrim(p_body));
  update feedback_log set status = 'open' where id = p_id and status = 'done';
  update feedback_log set author_seen_at = now() where id = p_id;
  select display_name into v_who from actors where user_id = auth.uid() and deleted_at is null limit 1;
  perform dj_note_bell(p_id, coalesce(v_who, 'An artist') || ' replied on their note', btrim(p_body));
end $$;

create or replace function public.dj_my_notes() returns jsonb
language sql stable security definer set search_path = public as $$
  select coalesce(jsonb_agg(jsonb_build_object(
      'id', f.id, 'type', f.type, 'note', f.note, 'page', regexp_replace(coalesce(f.page, ''), '^DJ tool: ', ''), 'status', f.status,
      'created_at', f.created_at, 'first_response_at', f.first_response_at, 'resolved_at', f.resolved_at,
      'unread', coalesce(greatest(f.resolved_at, (select max(r.created_at) from feedback_replies r where r.note_id = f.id and r.by_team)) > f.author_seen_at, false),
      'replies', coalesce((select jsonb_agg(jsonb_build_object('by_team', r.by_team, 'body', r.body, 'at', r.created_at,
          'who', case when r.by_team then coalesce(split_part(p.full_name, ' ', 1), 'Come With') else 'You' end) order by r.created_at)
        from feedback_replies r left join profiles p on p.id = r.author_id where r.note_id = f.id), '[]'::jsonb)
    ) order by f.created_at desc), '[]'::jsonb)
  from feedback_log f where f.created_by = auth.uid() and f.origin = 'user' and dj_is_artist()
$$;

create or replace function public.dj_notes_seen(p_id uuid) returns void
language sql security definer set search_path = public as $$
  update feedback_log set author_seen_at = now() where id = p_id and created_by = auth.uid() and origin = 'user'
$$;

revoke all on function public.dj_note_save(uuid, text, text, text), public.dj_note_delete(uuid), public.dj_note_reply(uuid, text),
  public.dj_my_notes(), public.dj_notes_seen(uuid) from public, anon;
grant execute on function public.dj_note_save(uuid, text, text, text), public.dj_note_delete(uuid), public.dj_note_reply(uuid, text),
  public.dj_my_notes(), public.dj_notes_seen(uuid) to authenticated;

-- security_invoker: feedback_log's own RLS decides who gets numbers. A DJ reads nulls and zeros, not the team's record.
create view public.v_user_note_kpis with (security_invoker = true) as
select count(*)::int as notes_90d,
       count(*) filter (where status = 'open' and first_response_at is null)::int as waiting,
       count(*) filter (where status = 'open' and first_response_at is null and created_at < now() - interval '24 hours')::int as overdue_24h,
       min(created_at) filter (where status = 'open' and first_response_at is null) as oldest_waiting_at,
       count(first_response_at)::int as answered,
       round((percentile_cont(0.5) within group (order by extract(epoch from first_response_at - created_at) / 3600.0))::numeric, 1) as median_first_response_hrs,
       round(100.0 * count(*) filter (where first_response_at <= created_at + interval '24 hours')
         / nullif(count(*) filter (where first_response_at is not null or created_at < now() - interval '24 hours'), 0), 1) as within_24h_pct,
       count(resolved_at)::int as resolved,
       round((percentile_cont(0.5) within group (order by extract(epoch from resolved_at - created_at) / 3600.0))::numeric, 1) as median_resolve_hrs
  from public.feedback_log
 where origin = 'user' and created_at > now() - interval '90 days';
revoke all on public.v_user_note_kpis from anon;

-- The Strategy board (site.* = the Site block) and the nightly snapshot. Definition as live on prod, two values added.
create or replace view public.v_kpi_computed as
 WITH di AS (
         SELECT k.event_id,
            k.name,
            k.event_date,
            k.total_attendance,
            k.net_pl,
            k.total_raised,
            k.cost_to_raise_per_dollar
           FROM (v_kpi_dance_infusion k
             JOIN events e ON ((e.id = k.event_id)))
          WHERE (e.status = 'completed'::text)
        ), pt AS (
         SELECT k.event_id,
            k.name,
            k.event_date,
            k.capacity,
            k.tickets_sold,
            k.sell_through_pct,
            k.net_pl
           FROM (v_kpi_parties k
             JOIN events e ON ((e.id = k.event_id)))
          WHERE (e.status = 'completed'::text)
        ), gk AS (
         SELECT v_guest_kpis.total_guests,
            v_guest_kpis.subscribed,
            v_guest_kpis.guests_with_attendance,
            v_guest_kpis.repeat_guests,
            v_guest_kpis.avg_spend_per_paying_guest,
            v_guest_kpis.total_guest_spend
           FROM v_guest_kpis
         LIMIT 1
        ), se AS (
         SELECT site_events.id,
            site_events.occurred_at,
            site_events.kind,
            site_events.path,
            site_events.referrer,
            site_events.utm_source,
            site_events.utm_medium,
            site_events.utm_campaign,
            site_events.link_url,
            site_events.link_label,
            site_events.outbound,
            site_events.session_id
           FROM site_events
          WHERE (site_events.occurred_at >= (now() - '30 days'::interval))
        ), rl AS (
         SELECT h.user_id,
            h.station_slug,
            h.station_name,
            h.first_seen_at,
            h.last_seen_at,
            h.visits
           FROM (listener_station_history h
             LEFT JOIN profiles p ON ((p.id = h.user_id)))
          WHERE ((h.station_slug !~~ 'preview:%'::text) AND ((p.role IS NULL) OR (p.role <> ALL (ARRAY['master_admin'::text, 'sub_admin'::text]))))
        ), rm AS (
         SELECT v_radio_media.id,
            v_radio_media.station_no,
            v_radio_media.name,
            v_radio_media.published_at,
            v_radio_media.mix_youtube_url,
            v_radio_media.yt_video_id,
            v_radio_media.yt_title,
            v_radio_media.yt_views,
            v_radio_media.yt_likes,
            v_radio_media.yt_comments,
            v_radio_media.mix_sc_plays,
            v_radio_media.mix_sc_likes,
            v_radio_media.mix_sc_reposts,
            v_radio_media.mix_sc_comments,
            v_radio_media.mix_stats_at
           FROM v_radio_media
        ), rmy AS (
         SELECT rm.id,
            rm.station_no,
            rm.name,
            rm.published_at,
            rm.mix_youtube_url,
            rm.yt_video_id,
            rm.yt_title,
            rm.yt_views,
            rm.yt_likes,
            rm.yt_comments,
            rm.mix_sc_plays,
            rm.mix_sc_likes,
            rm.mix_sc_reposts,
            rm.mix_sc_comments,
            rm.mix_stats_at
           FROM rm
          WHERE (rm.yt_views IS NOT NULL)
        ), es AS (
         SELECT v_kpi_event_series.metric_key,
            v_kpi_event_series.event_id,
            v_kpi_event_series.name,
            v_kpi_event_series.event_date,
            v_kpi_event_series.value,
            v_kpi_event_series.seq
           FROM v_kpi_event_series
          WHERE (v_kpi_event_series.seq = 1)
        ), cr AS (
         SELECT v_kpi_content_recent.avg_views_recent,
            v_kpi_content_recent.avg_views_prior
           FROM v_kpi_content_recent
        )
 SELECT metric_key,
    value
   FROM ( VALUES ('di.raised_per_event'::text,( SELECT round(avg(di.total_raised), 2) AS round
                   FROM di)), ('di.cost_to_raise'::text,( SELECT round(avg(di.cost_to_raise_per_dollar), 2) AS round
                   FROM di)), ('di.attendance'::text,( SELECT round(avg(di.total_attendance), 0) AS round
                   FROM di)), ('di.to_ms_total'::text,( SELECT sum(di.net_pl) AS sum
                   FROM di)), ('parties.net_pl'::text,( SELECT round(avg(pt.net_pl), 2) AS round
                   FROM pt)), ('parties.sell_through'::text,( SELECT round(avg(pt.sell_through_pct), 1) AS round
                   FROM pt)), ('parties.net_pl_total'::text,( SELECT sum(pt.net_pl) AS sum
                   FROM pt)), ('audience.subscribers'::text,( SELECT (count(*))::numeric AS count
                   FROM subscribers
                  WHERE (subscribers.status = 'subscribed'::text))), ('audience.subscribers_come_with'::text,( SELECT (count(DISTINCT s.id))::numeric AS count
                   FROM (subscribers s
                     JOIN subscriber_segments g ON ((g.subscriber_id = s.id)))
                  WHERE ((s.status = 'subscribed'::text) AND (g.segment = 'come_with'::text)))), ('audience.subscribers_dance_infusion'::text,( SELECT (count(DISTINCT s.id))::numeric AS count
                   FROM (subscribers s
                     JOIN subscriber_segments g ON ((g.subscriber_id = s.id)))
                  WHERE ((s.status = 'subscribed'::text) AND (g.segment = 'dance_infusion'::text)))), ('radio.listeners'::text,( SELECT (count(DISTINCT rl.user_id))::numeric AS count
                   FROM rl)), ('radio.episode_visits'::text,( SELECT (COALESCE(sum(rl.visits), (0)::bigint))::numeric AS "coalesce"
                   FROM rl)), ('radio.playlists_saved'::text,( SELECT (count(*))::numeric AS count
                   FROM (listener_playlists l
                     LEFT JOIN profiles p ON ((p.id = l.user_id)))
                  WHERE ((p.role IS NULL) OR (p.role <> ALL (ARRAY['master_admin'::text, 'sub_admin'::text]))))), ('radio.yt_avg_views'::text,( SELECT round(avg(rmy.yt_views), 0) AS round
                   FROM rmy)), ('radio.yt_views_total'::text,( SELECT sum(rmy.yt_views) AS sum
                   FROM rmy)), ('radio.yt_engagement'::text,( SELECT
                        CASE
                            WHEN (sum(rmy.yt_views) > (0)::numeric) THEN round(((100.0 * (sum(rmy.yt_likes) + sum(rmy.yt_comments))) / sum(rmy.yt_views)), 2)
                            ELSE NULL::numeric
                        END AS "case"
                   FROM rmy)), ('radio.sc_plays'::text,( SELECT (sum(rm.mix_sc_plays))::numeric AS sum
                   FROM rm)), ('site.visitors_30d'::text,( SELECT (count(DISTINCT se.session_id))::numeric AS count
                   FROM se
                  WHERE (se.kind = 'view'::text))), ('site.views_30d'::text,( SELECT (count(*))::numeric AS count
                   FROM se
                  WHERE (se.kind = 'view'::text))), ('site.clicks_30d'::text,( SELECT (count(*))::numeric AS count
                   FROM se
                  WHERE (se.kind = 'click'::text))), ('guest.repeat_pct'::text,( SELECT
                        CASE
                            WHEN (gk.guests_with_attendance > 0) THEN round(((100.0 * (gk.repeat_guests)::numeric) / (gk.guests_with_attendance)::numeric), 1)
                            ELSE NULL::numeric
                        END AS "case"
                   FROM gk)), ('parties.net_pl_last'::text,( SELECT es.value
                   FROM es
                  WHERE (es.metric_key = 'parties.net_pl_last'::text))), ('parties.sell_through_last'::text,( SELECT es.value
                   FROM es
                  WHERE (es.metric_key = 'parties.sell_through_last'::text))), ('di.raised_last'::text,( SELECT es.value
                   FROM es
                  WHERE (es.metric_key = 'di.raised_last'::text))), ('di.cost_to_raise_last'::text,( SELECT es.value
                   FROM es
                  WHERE (es.metric_key = 'di.cost_to_raise_last'::text))), ('di.attendance_last'::text,( SELECT es.value
                   FROM es
                  WHERE (es.metric_key = 'di.attendance_last'::text))), ('content.avg_views_recent'::text,( SELECT cr.avg_views_recent
                   FROM cr)),
        ('site.user_note_response_hrs'::text, ( SELECT n.median_first_response_hrs FROM public.v_user_note_kpis n)),
        ('site.user_note_within_24h_pct'::text, ( SELECT n.within_24h_pct FROM public.v_user_note_kpis n))) v(metric_key, value);

-- 24 h is a starting target; change it on the board with "Edit target".
insert into public.kpi_targets (metric_key, workstream, label, target_value, comparison, unit, effective_date, active)
values ('site.user_note_response_hrs', 'audience', 'User notes: time to first response', 24, 'lte', 'hrs', current_date, true);

notify pgrst, 'reload schema';

commit;
