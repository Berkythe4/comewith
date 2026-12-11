-- =============================================================================
-- 265  CWR YouTube growth plan: tasks + social calendar cards (DATA ONLY)
-- =============================================================================
-- Source: Keith's CWR_YouTube_Tasks.csv (56 rows), folded into the radio
-- production run as agreed on 2026-12-11 (the "v2" per-episode run, which
-- dashboard.html's RADIO_CADENCE now generates for future episodes):
--
--   per episode, anchored on the Thursday drop (D):
--     D-5 Sat  Playlist v1 ready                          DJ
--     D-3 Mon  Playlist v2 final -> Janelle         *     DJ       (episode link)
--     D-3 Mon  YouTube Posts-tab poll                     Keith
--     D-2 Tue  Record the set                       *     DJ       (Tuesday: what we already do)
--     D-1 Wed  Render, upload + schedule release    *     Keith    (absorbs the CSV's "Premiere setup")
--     D-1 Wed  3 highlights recap to Janelle              DJ       (moved from Thu)
--     D-1 Wed  Premiere teaser + invites                  Keith
--     D   Thu  Post the episode                     *     Janelle  (episode link)
--     D   Thu  Premiere chat 3 PM (Keith + KRNeY)         Keith
--     D+1 Fri  Reply to comments + artist timestamps      Keith
--     D+3 Sun  3 Shorts (Fri-Sun)                         Keith
--     D+5 Tue  Recap post: IG + YouTube Posts tab   *     Janelle + Keith (merges two)
--   (* = milestone: the only tasks drawn on the calendar grid)
--
-- Ep11-16 get this run (72 tasks); the CSV's 14 one-time rows go in as written
-- (dates and owner from the CSV; P2 -> medium, P3 -> low). Social calendar gets
-- the YouTube posts the plan implies (poll, teaser, 3 Shorts, Posts-tab recap per
-- episode), the Ep10 one-off poll + 2 Shorts, and the IG release/recap cards that
-- Ep11-13 already have but Ep14-16 did not. All cards at stage 'idea'.
--
-- "Keith" on a task is the Berky actor: it is the actor linked to Keith's login
-- and the one every task of his is already assigned to (Keith Berkman has none).
-- Berky = Keith, so "Keith + KRNeY" in the Premiere chat is right every episode.
--
-- Ep11 = SHOW 15, Ep12 = SHOW 16, Ep13 = SHOW 17 (SHOW 17 is still NAMED "Ep12";
-- its drop date 1/21 makes it Ep13 - see CARRYOVER). Ep14-16 have no station row
-- yet, so their tasks/cards carry no station_id.
--
-- Additive only. Touches no existing row. Refuses to run twice.
-- =============================================================================
begin;

do $$
declare
  a_keith   constant uuid := '09939421-2095-4151-b943-2d943bf83615';  -- actor "Berky" = Keith's login
  a_janelle constant uuid := '737162ab-bed3-47b8-b0f0-a43fb204b9ad';
  a_krney   constant uuid := '400d9160-327d-461a-bf26-1cd9a9723372';
  p_keith   constant uuid := 'bd71f88d-fd0a-4e3a-a712-7ac958318c8b';  -- profiles (social_posts.owner_id)
  p_janelle constant uuid := '52245d29-ca9f-4ad7-8dcd-6c893459dd3b';
  ep record; st record; ot record;
  v_station uuid; v_token text; v_dj uuid; v_id uuid; v_d date; v_link text;
  v_desc text; v_next text;
  n_t int := 0; n_a int := 0; n_p int := 0;
begin
  if exists (select 1 from public.tasks
             where deleted_at is null and title = 'Ep11: Record the set' and due_date = date '2026-12-22') then
    raise exception '265 already applied (Ep11: Record the set exists on 12/22)';
  end if;

  -- ---------------------------------------------------------------- per episode
  for ep in
    select * from (values
      (11, date '2026-12-24', 15, 'KRNeY', 'Berky, Thu 1/7'),
      (12, date '2027-01-07', 16, 'Berky', 'KRNeY, Thu 1/21'),
      (13, date '2027-01-21', 17, 'KRNeY', 'Berky, Thu 2/4'),
      (14, date '2027-02-04', null::int, 'Berky', 'KRNeY, Thu 2/18'),
      (15, date '2027-02-18', null::int, 'KRNeY', 'Berky, Thu 3/4'),
      (16, date '2027-03-04', null::int, 'Berky', 'KRNeY, Thu 3/18')
    ) as e(n, drop_d, show_no, dj, next_up)
  loop
    v_station := null; v_token := null;
    if ep.show_no is not null then
      select id, public_token::text into v_station, v_token
        from public.sc_playlists where station_no = ep.show_no;
      if v_station is null then raise exception 'SHOW % not found', ep.show_no; end if;
    end if;
    v_dj := case ep.dj when 'KRNeY' then a_krney else a_keith end;
    v_link := case when v_token is not null then 'https://comewith.org/radio.html?t=' || v_token end;
    v_desc := format('[Ep%s · per-episode] Come With Radio%s · drops Thu %s · mixed by %s',
                     ep.n, coalesce(' · SHOW ' || ep.show_no, ''), to_char(ep.drop_d, 'FMMM/FMDD'), ep.dj);

    for st in
      select * from (values
        (-5, 'Playlist v1 ready',                                                                  'dj',      false, false),
        (-3, 'Playlist v2 / practice mix — tracklist FINAL, then send to Janelle',                 'dj',      true,  true),
        (-3, 'YouTube Posts-tab poll',                                                             'keith',   false, false),
        (-2, 'Record the set',                                                                     'dj',      true,  false),
        (-1, 'Render, upload + schedule the release — YouTube Premiere, SoundCloud and site all at Thu 3 PM (subscribe graphic, chapters, pinned question, end screen)', 'keith', true, false),
        (-1, '3 highlights recap to Janelle (for the Thursday post)',                              'dj',      false, false),
        (-1, 'Premiere teaser (YouTube Posts tab + IG Story) + personal invites to core ~50',      'keith',   false, false),
        ( 0, 'Post the episode',                                                                   'janelle', true,  true),
        ( 0, 'Be in the Premiere chat, 3 PM (Keith + KRNeY)',                                      'keith',   false, false),
        ( 1, 'Reply to every comment + send featured artists their timestamps',                    'keith',   false, false),
        ( 3, '3 Shorts (Fri–Sun), each linked to the full episode',                                'keith',   false, false),
        ( 5, 'Recap post — IG carousel + YouTube Posts tab',                                       'both',    true,  false)
      ) as s(off, title, who, ms, eplink)
    loop
      insert into public.tasks (title, description, status, priority, due_date, pillar, source,
                                milestone, station_id, link_url, created_by)
      values (format('Ep%s: %s', ep.n, st.title), v_desc, 'todo', 'medium', ep.drop_d + st.off, 'radio', 'manual',
              st.ms, v_station, case when st.eplink then v_link end, a_keith)
      returning id into v_id;
      n_t := n_t + 1;

      insert into public.task_assignments (task_id, actor_id, role)
      select v_id, x, 'doer' from unnest(case st.who
          when 'dj'      then array[v_dj]
          when 'keith'   then array[a_keith]
          when 'janelle' then array[a_janelle]
          when 'both'    then array[a_janelle, a_keith] end) as x;
      n_a := n_a + (case when st.who = 'both' then 2 else 1 end);
    end loop;

    -- social cards: YouTube side of the run (Keith)
    insert into public.social_posts (title, brief, channels, stage, scheduled_for, account, format, phase,
                                     owner_id, station_id, created_by)
    values
      (format('CWR Ep%s YouTube poll (Posts tab)', ep.n),
       format('YouTube Posts-tab poll the Monday of drop week for Ep%s (%s, drops Thu %s). E.g. which NYC show are you hitting? Drives Premiere reminders.', ep.n, ep.dj, to_char(ep.drop_d,'FMMM/FMDD')),
       array['youtube'], 'idea', ((ep.drop_d - 3) + time '12:00') at time zone 'America/New_York', 'come_with', 'post', 'radio', p_keith, v_station, p_keith),
      (format('CWR Ep%s Premiere teaser (YouTube Posts + IG Story)', ep.n),
       format('Teaser for tomorrow''s 3 PM YouTube Premiere of Ep%s (%s). Posts tab + IG Story with the Premiere link; same day, personal invites to the core ~50.', ep.n, ep.dj),
       array['youtube','instagram'], 'idea', ((ep.drop_d - 1) + time '12:00') at time zone 'America/New_York', 'come_with', 'story', 'radio', p_keith, v_station, p_keith),
      (format('CWR Ep%s Short 1/3 (%s)', ep.n, ep.dj),
       format('YouTube Short from Ep%s, linked to the full episode. Pick a drop or a transition with a named artist.', ep.n),
       array['youtube'], 'idea', ((ep.drop_d + 1) + time '12:00') at time zone 'America/New_York', 'come_with', 'reel', 'radio', p_keith, v_station, p_keith),
      (format('CWR Ep%s Short 2/3 (%s)', ep.n, ep.dj),
       format('YouTube Short from Ep%s, linked to the full episode.', ep.n),
       array['youtube'], 'idea', ((ep.drop_d + 2) + time '12:00') at time zone 'America/New_York', 'come_with', 'reel', 'radio', p_keith, v_station, p_keith),
      (format('CWR Ep%s Short 3/3 (%s)', ep.n, ep.dj),
       format('YouTube Short from Ep%s, linked to the full episode.', ep.n),
       array['youtube'], 'idea', ((ep.drop_d + 3) + time '12:00') at time zone 'America/New_York', 'come_with', 'reel', 'radio', p_keith, v_station, p_keith),
      (format('CWR Ep%s recap (YouTube Posts tab)', ep.n),
       format('YouTube Posts-tab recap of Ep%s, matching Janelle''s IG Tuesday recap. Next up: %s.', ep.n, ep.next_up),
       array['youtube'], 'idea', ((ep.drop_d + 5) + time '12:00') at time zone 'America/New_York', 'come_with', 'post', 'radio', p_keith, v_station, p_keith);
    n_p := n_p + 6;

    -- IG release + recap: Ep11-13 already have them; add the missing Ep14-16 in the same shape
    if ep.n >= 14 then
      insert into public.social_posts (title, brief, stage, scheduled_for, account, format, phase, owner_id, created_by)
      values
        (format('CWR Ep%s release (%s)', ep.n, ep.dj),
         format('Release post for CWR Ep%s, mixed by %s (drops Thu %s). Post on drop day. Reel cut + tracklist with NYC show dates/venues/prices. Tag artists, ask for reshares. CTA comewith.org/radio.', ep.n, ep.dj, to_char(ep.drop_d,'FMMM/FMDD')),
         'idea', (ep.drop_d + time '18:00') at time zone 'America/New_York', 'come_with', 'reel', 'radio', p_janelle, p_keith),
        (format('CWR Ep%s recap (%s)', ep.n, ep.dj),
         format('Tuesday recap of CWR Ep%s (%s, dropped Thu %s). Standout tracks + upcoming NYC shows. Tag artists. CTA comewith.org/radio. Next up: %s.', ep.n, ep.dj, to_char(ep.drop_d,'FMMM/FMDD'), ep.next_up),
         'idea', ((ep.drop_d + 5) + time '12:00') at time zone 'America/New_York', 'come_with', 'carousel', 'radio', p_janelle, p_keith);
      n_p := n_p + 2;
    end if;
  end loop;

  -- ---------------------------------------------------------------- one-timers (CSV as written)
  for ot in
    select * from (values
      (date '2026-12-13', 'YouTube: update banner + About (schedule: new NYC mix every other Thu 3 PM ET + comewith.org/radio)', 'medium', false),
      (date '2026-12-13', 'YouTube: Ep10 cleanup (chapters/timestamps, pinned question comment, end screen: Subscribe + All Episodes playlist)', 'medium', false),
      (date '2026-12-14', 'YouTube: first Posts-tab poll (Which NYC show are you hitting this weekend?)', 'low', false),
      (date '2026-12-15', 'YouTube: 2 Shorts from Ep10 (Emmy ''Override'' drop + Kyle Watson ''Guess'' flip), linked to full episode', 'medium', false),
      (date '2026-12-15', 'Artist loop Ep10: send Emmy + Kyle Watson their timestamps, ask to share', 'medium', false),
      (date '2026-12-18', 'YouTube: channel trailer (30-60 sec, on-screen text, no voice)', 'low', false),
      (date '2026-12-19', 'Design new static episode background (replace solid purple; keep current thumbnail style)', 'medium', false),
      (date '2026-12-20', 'Design on-screen ''Subscribe for new episodes'' graphic (lower-third, first 60 sec + end of every episode)', 'medium', false),
      (date '2026-12-26', 'Checkpoint #1: send YouTube Insights screenshot to Claude', 'medium', true),
      (date '2027-01-09', 'Checkpoint #2: send YouTube Insights screenshot to Claude', 'medium', true),
      (date '2027-01-23', 'Checkpoint #3 + ads decision: if ''Channels your audience watches'' has data, build targeted ad test (claims are non-US only; confirm ad eligibility in Google Ads)', 'medium', true),
      (date '2027-01-31', 'Scorecard Jan: monthly audience 50 / sub watch-time 25% / 5 comments per ep', 'low', true),
      (date '2027-02-01', 'YouTube ad test live (if checkpoint #3 passed): NYC + channel placements, ~2 weeks', 'low', true),
      (date '2027-03-06', 'Scorecard DI4: monthly audience 100+ / sub watch-time 35% / 10 comments per ep / +25 net subs', 'low', true)
    ) as o(d, title, prio, ms)
  loop
    insert into public.tasks (title, description, status, priority, due_date, pillar, source, milestone, created_by)
    values (ot.title, '[one-time] CWR YouTube growth plan', 'todo', ot.prio, ot.d, 'radio', 'manual', ot.ms, a_keith)
    returning id into v_id;
    insert into public.task_assignments (task_id, actor_id, role) values (v_id, a_keith, 'doer');
    n_t := n_t + 1; n_a := n_a + 1;
  end loop;

  -- one-off social cards from the one-timers
  insert into public.social_posts (title, brief, channels, stage, scheduled_for, account, format, phase, owner_id, created_by)
  values
    ('YouTube poll: which NYC show are you hitting this weekend?',
     'First YouTube Posts-tab poll. Options: 3-4 NYC shows this weekend from the Ep10 tracklist.',
     array['youtube'], 'idea', timestamp '2026-12-14 12:00' at time zone 'America/New_York', 'come_with', 'post', 'radio', p_keith, p_keith),
    ('CWR Ep10 Short: Emmy Adelle ''Override'' drop',
     'YouTube Short from Ep10, linked to the full episode. Emmy plays Arlo Williamsburg 12/31.',
     array['youtube'], 'idea', timestamp '2026-12-15 12:00' at time zone 'America/New_York', 'come_with', 'reel', 'radio', p_keith, p_keith),
    ('CWR Ep10 Short: Kyle Watson ''Guess'' flip',
     'YouTube Short from Ep10, linked to the full episode.',
     array['youtube'], 'idea', timestamp '2026-12-15 17:00' at time zone 'America/New_York', 'come_with', 'reel', 'radio', p_keith, p_keith);
  n_p := n_p + 3;

  -- ---------------------------------------------------------------- the counts the dry run promised
  if n_t <> 86 then raise exception 'tasks: expected 86, made %', n_t; end if;
  if n_a <> 92 then raise exception 'assignments: expected 92, made %', n_a; end if;
  if n_p <> 45 then raise exception 'social cards: expected 45, made %', n_p; end if;
  raise notice '265: % tasks, % assignments, % social cards', n_t, n_a, n_p;
end $$;

commit;
