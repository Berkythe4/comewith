# Come With NYC Radio Ep 9 (SHOW 13): release checklist

**Mixed by KRNeY.** Episode drop date **Thu 2026-11-26** (chips counted from it, Keith 11/28: the 11/27-28 shows count). Released **Sat 11/28, 4:00 PM ET**. Mix length **1:01:22**. 30 tracks.
Runbook: `NOTES_WEEKLY_RELEASE.md`. Tracklist source: Keith's hand list `Show_13_Tracklist.txt` (no Rekordbox export).

Status key: [x] done  [ ] to do  [?] waiting on Keith

## A. Tracklist onto the website (DONE 2026-11-28)
- [x] Hand list -> `EP9_tracklist.txt` (Rekordbox-shaped, UTF-16) + `EP9_times.txt`, via `build_ep9_tracklist.py`.
      Times strictly increasing; last start + its length = the mix (1:01:22).
- [x] SHOW 13 synced to the 30 played tracks, in order (`apply_station_from_rekordbox.py --from 2026-11-26`,
      `--pair "19=AND I AM TELLING YOU"`: the remix guard read "2026 Extended Remix" as a remixer).
      All 30 matched an existing station row, so SoundCloud links/artwork survive. No inserts.
- [x] 17 unplayed picks logged passed@13; they carry into SHOW 14 at finalize.
- [x] Show chips re-derived from `ra_artists`/`ra_events.lineup`, counted from **11/26**: all 30 cards carry a show.
- [x] SHOW 13: name `Come With NYC Radio Ep9`, `mix_by` KRNeY, `drop_date` 2026-11-26, `scheduled_go_live` 2026-11-28 21:00 UTC, `mix_duration_ms` 3,682,410,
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
- [x] Final render `CWR_Ep9_YouTube.mp4`, standard station thumbnail as the cover (Keith: use what we have)
- Intro: MIXED BY KRNEY, THU NOV 26. Closing slide: next drop **2026-12-10** (SHOW 14).

## C. Upload + schedule (Keith)
- [ ] YouTube: upload the final MP4 (title + description in `EP9_youtube.txt`)
- [ ] SoundCloud: upload `CWR_Ep9_mix.mp3` PRIVATE or scheduled, description = `EP9_soundcloud_description.txt`
- [ ] Then: find the SC upload (`find_mix` / ☁ Find my upload), save SC url + YouTube url on SHOW 13, set
      `scheduled_go_live` (or Go live now), dry-run `radio-publish-due?dry=1&station=13`
- [ ] Social: release post (Social Calendar has no Ep 9 card yet)

## D. After it goes live
- [ ] Press play on both players on the episode page; read `station_notes` on SHOW 13
