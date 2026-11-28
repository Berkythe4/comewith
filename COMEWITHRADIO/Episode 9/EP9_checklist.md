# Come With NYC Radio Ep 9 (SHOW 13): release checklist

**Mixed by Berky.** Drop moved to **Sun 2026-11-29** (was Thu 11/26; late). Mix length **1:01:22**. 30 tracks.
Runbook: `NOTES_WEEKLY_RELEASE.md`. Tracklist source: Keith's hand list `Show_13_Tracklist.txt` (no Rekordbox export).

Status key: [x] done  [ ] to do  [?] waiting on Keith

## A. Tracklist onto the website (DONE 2026-11-28)
- [x] Hand list -> `EP9_tracklist.txt` (Rekordbox-shaped, UTF-16) + `EP9_times.txt`, via `build_ep9_tracklist.py`.
      Times strictly increasing; last start + its length = the mix (1:01:22).
- [x] SHOW 13 synced to the 30 played tracks, in order (`apply_station_from_rekordbox.py --from 2026-11-29`,
      `--pair "19=AND I AM TELLING YOU"`: the remix guard read "2026 Extended Remix" as a remixer).
      All 30 matched an existing station row, so SoundCloud links/artwork survive. No inserts.
- [x] 17 unplayed picks logged passed@13; they carry into SHOW 14 at finalize.
- [x] Show chips re-derived from `ra_artists`/`ra_events.lineup`, counted from **11/29**. 6 of 30 cards have no show:
      #5 MPH, #6-7 TroyBoi (their only dates were 11/28), #13 EDEN, #17 Patrice Bäumel, #28 MIJA (11/27).
- [x] SHOW 13: name `Come With NYC Radio Ep9`, `mix_by` Berky, `drop_date` 2026-11-29, `mix_duration_ms` 3,682,410,
      `desc_public` + `desc_sc` (Claude's DRAFT, in the house format: edit freely)
- [x] Read back through `get-station` (token): 30 tracks, played order, chips present
- [?] **Name corrections made to the hand list** (to the release spelling on the station's SoundCloud rows). Check these:
  - #2/#3 "Brian Kearney - Back Once Gain" -> **Bryan Kearney - Back Once Again**; "Missy Elliot" -> Elliott
  - #6/#7 "Troy Boi" / "Tory Boi", "John Casey" -> **TroyBoi**, **Jon Casey**
  - #8 "Billie Gillies - DNA (Lovin You)" -> **Billy Gillies - DNA (Loving You)**
  - #15 "Dana Williams" -> **Dena Williams** (as on the SoundCloud upload)
  - #16 "Cylces" -> Cycles; #18 "Hig ON You", "Melisa" -> High On You, Melissa
  - #19 -> **And I Am Telling You I'm Not Going (2026 Extended Remix)** (the version on the station)
  - **#20 was typed "Catz 'n Dogzx Aaron Veal - Dance or You \*\*"**. The station's song is
    **Catz 'n Dogz, Miller Blue - Dance For You**; Aaron Veal is on #26 (Out Of Control). Used Miller Blue. Your `**`
    suggests you weren't sure either: if it was a different song, tell me and it's a one-line fix + re-render.
  - #26 "Arnold Veal" -> **Aaron Veal**; #24 "Baseline Rythm" -> Rhythm
  - #28 typed with no title -> **MIJA - I WANNA BE A BIG STAR (ft. Cakes Da Killa & Wreckno)** (the only MIJA song credited to both)
  - #29 "Skream & Alex Culross - Bass Tool": station row was SKREAMIZM - Bass Tool (Radio Edit); credited Skream, Alex Culross
  - #5 "Mirage w/ Skrillex" -> credited **MPH, Skrillex - Mirage**
- [ ] Genres / release dates: none on the cards. The station's genres are SoundCloud ARTIST tags and wrong for several
      (Of The Trees and Bryan Kearney = "Amapiano"), so they were not used. Optional Beatport run for release_date.

## B. Video
- [x] Cues `EP9_cues.csv` (every upcoming show per card); preview cards checked (1, 5, 19, 20)
- [x] `CWR_Ep9_mix.mp3` (320 kbps) for SoundCloud
- [x] **DRAFT** render `CWR_Ep9_DRAFT_generic-cover_do-not-upload.mp4`, with the default station thumbnail as the cover
- [?] **Ep 9 cover art: not found.** Not on SHOW 13 (`cover_url` empty), not in storage (nothing uploaded since 11/20),
      not in this folder/Downloads. The only radio art on the site is `ops.radio_artwork` = the July launch image.
      Upload it in the dashboard (SHOW 13 -> ✎ Details -> cover) or drop it in this folder, then re-render:
      `python render/make_episode.py --episode 9 --cues "<abs>/Episode 9/EP9_cues.csv" --cover "<abs>/Episode 9/CWR_Ep9_cover.jpg"`
      and delete the DRAFT.
- Intro: MIXED BY BERKY, drop 11/29. Closing slide: next drop **2026-12-10** (SHOW 14).

## C. Upload + schedule (Keith)
- [ ] YouTube: upload the final MP4 (title + description in `EP9_youtube.txt`)
- [ ] SoundCloud: upload `CWR_Ep9_mix.mp3` PRIVATE or scheduled, description = `EP9_soundcloud_description.txt`
- [ ] Then: find the SC upload (`find_mix` / ☁ Find my upload), save SC url + YouTube url on SHOW 13, set
      `scheduled_go_live` (or Go live now), dry-run `radio-publish-due?dry=1&station=13`
- [ ] Social: release post (Social Calendar has no Ep 9 card yet)

## D. After it goes live
- [ ] Press play on both players on the episode page; read `station_notes` on SHOW 13
- [ ] If it goes live after 11/29, re-run the sync with the real date so no card names a past show
      (John Summit's Barclays 11/29 is the first chip to expire)
