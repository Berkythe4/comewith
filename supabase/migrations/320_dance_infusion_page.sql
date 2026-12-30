-- 320: Dance Infusion's own page (dance-infusion.html) + DI #3 impact report prep. 2026-12-30.
--
-- 1. v_public_impact_report returned events.impact_report WHOLE, so publishing a report also
--    published its working notes: DI #2's live row gave anyone with the site key its bank
--    balance, reconciliation notes, sponsor cash and a receipt path; DI #3's would have added
--    "MS $1,965 not yet sent". It now returns a WHITELIST of what the pages draw. A new field
--    a report page needs must be added here, or the page will not see it (that is the point).
-- 2. DI #2 config.to_mission = 3000, so the audit page needs one number, not the payments
--    behind it. (The page that reads it ships FIRST: LEARNINGS section 46.)
-- 3. DI #3 joins the public archive (is_featured) - attendance only, no money claim.
-- 4. DI #3 report draft: "the_money" section and the current state of its open items.
--    impact_report_public is NOT touched: only Keith publishes.
-- 5. Site Editor keys for the new page (dip.*), two typos in the price tiles.
-- 6. The report email as a DRAFT campaign. Nothing here sends.
begin;

do $$
declare n int;
begin
  update public.events set impact_report = jsonb_set(impact_report, '{config,to_mission}', '3000'::jsonb)
   where id = 'ff2b1917-9a3f-42f8-8b9f-4a1deec2338e' and slug = 'dance-infusion-2';
  get diagnostics n = row_count; if n <> 1 then raise exception 'DI #2 not found'; end if;

  update public.events set
      is_featured = true,
      recap_blurb = coalesce(nullif(recap_blurb, ''), '96 on the floor at Signal for our third benefit for the National MS Society.'),
      impact_report = jsonb_set(jsonb_set(impact_report,
        '{content,narratives,the_money}', to_jsonb($t$We told you half of what we raise would reach the mission. This time it was a little under 30%.

The $25 in every ticket and every donation goes to the National MS Society, as promised. What fell short was everything around it: the day cost more to put on than it brought in, and founder sponsorship made up the difference. Closing that gap is the job for the next one.$t$::text)),
        '{config,internal_status}', to_jsonb('DRAFT, updated 2026-12-30. No MS Society payment is recorded for DI #3 yet ($1,965). Frick Frack $500 unpaid. Keith closing sponsorship became $500 (12-07), was $896.95. Share to mission: 1,965 / 6,619.40 raised = 29.7%.'::text))
   where id = 'f13bf700-7383-497b-91b8-d1f6781e077b' and slug = 'dance-infusion-3' and impact_report_public is not true;
  get diagnostics n = row_count; if n <> 1 then raise exception 'DI #3 not found, or already published'; end if;
end $$;

create or replace view public.v_public_impact_report as
select e.id, e.name, e.event_date, v.name as venue_name, e.series, e.hero_image_path,
  jsonb_strip_nulls(jsonb_build_object(
    'config', (select jsonb_object_agg(k, val) from jsonb_each(e.impact_report -> 'config') c(k, val)
                where k in ('event_name','event_date','attendees_confirmed','attendance','tickets_sold','artists_count',
                            'to_mission','cumulative_to_mission','growth','growth_lede',
                            'ms_society_diy_direct','third_party_ms_donations')),
    'content', (select jsonb_object_agg(k, val) from jsonb_each(e.impact_report -> 'content') c(k, val)
                where k in ('team','event','photos','artists','contact','narratives','human_moment','sponsor_display')),
    'audit', case when e.impact_report -> 'audit' ? 'target_pct'
                  then jsonb_build_object('target_pct', e.impact_report #> '{audit,target_pct}') end,
    'expenses', (select jsonb_agg(jsonb_build_object('id', x -> 'id', 'amount', x -> 'amount') order by o)
                   from jsonb_array_elements(e.impact_report -> 'expenses') with ordinality t(x, o)
                  where x ->> 'id' in ('e1','e2','e3','e4')),
    'sponsors', (select jsonb_agg(jsonb_build_object('name', x -> 'name', 'tier', x -> 'tier') order by o)
                   from jsonb_array_elements(e.impact_report -> 'sponsors') with ordinality t(x, o)),
    'di1', case when e.impact_report ? 'di1' then jsonb_build_object(
      'sponsors', jsonb_build_object('count', e.impact_report #> '{di1,sponsors,count}'),
      'mission_impact', jsonb_build_object('donated_to_ms_society', e.impact_report #> '{di1,mission_impact,donated_to_ms_society}'),
      'financials_internal', jsonb_build_object('total_raised', e.impact_report #> '{di1,financials_internal,total_raised}')) end
  )) as impact_report
from public.events e
left join public.venues v on v.id = e.venue_id
where e.impact_report_public = true and e.deleted_at is null
order by e.event_date desc;

revoke all on public.v_public_impact_report from public, anon, authenticated;
grant select on public.v_public_impact_report to anon, authenticated;

insert into public.site_content (key, value) values
  ('dip.lede', 'Daytime dance parties in Brooklyn that raise money for the National MS Society.'),
  ('dip.why_h', 'Why MS'),
  ('dip.why', 'Nearly one million people in the United States live with multiple sclerosis. The National MS Society funds research, advocacy and support for them, and Dance Infusion is how our corner of Brooklyn pitches in.'),
  ('dip.nights_h', 'Every one so far'),
  ('dip.help_h', 'Be part of the next one'),
  ('dip.sponsor', 'Sponsors help cover the room and the sound, so more of what we raise reaches the MS Society. Packages come with entry and drink tickets, and your name in the impact report.'),
  ('dip.volunteer', 'DJs, raffle prizes, a hand at the door: tell us what you''d like to bring.'),
  ('dip.join_h', 'Know before it sells'),
  ('dip.join', 'Dates, lineups and impact reports for Dance Infusion.')
on conflict (key) do nothing;

update public.site_content set value = '100% of the ticket is donated' where key = 'di.tier1_desc' and value = '%100 Ticket sales donated';
update public.site_content set value = '$' || value where key in ('di.tier1_amt', 'di.tier2_amt') and value ~ '^\d+$';

insert into public.mailing_campaigns (name, subject, preview_text, segment_filter, cc, status, body_html)
select 'DI#3 Impact Report', 'Dance Infusion #3: $1,965 for the MS Society', 'What 96 people on a dance floor did in one afternoon.',
  'dance_infusion', 'dana.miele@nmss.org,Rich.Klein@nmss.org', 'draft',
$h$<div style="font-family:Arial,Helvetica,sans-serif;font-size:16px;line-height:1.55;color:#1b2335;max-width:560px;margin:0 auto">
<p>Hey,</p>
<p>On November 14, 96 people came out to Signal and danced for the National MS Society. Together we sent</p>
<p style="font-size:52px;line-height:1;font-weight:bold;color:#16243f;margin:18px 0">$1,965</p>
<p>to the mission. That makes $6,105 across three Dance Infusions.</p>
<p>The impact report has the day, the people who made it happen, and a straight answer on where the money went, including where we fell short of our own goal.</p>
<p style="margin:28px 0"><a href="https://comewith.org/dance-infusion/3" style="display:inline-block;background:#16243f;color:#ffffff;padding:15px 30px;border-radius:10px;text-decoration:none;font-weight:bold">Read the impact report</a></p>
<p>Want to sponsor, play or help out at the next one? Just reply to this email. The date goes to this list first.</p>
<p>Thank you for being part of it.</p>
<p>See you on the floor,<br>The Dance Infusion Team</p>
<p style="font-size:14px"><a href="https://comewith.org/dance-infusion" style="color:#16243f">comewith.org/dance-infusion</a></p>
</div>$h$
where not exists (select 1 from public.mailing_campaigns where name = 'DI#3 Impact Report');

commit;
