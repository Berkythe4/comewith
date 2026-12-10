# Come With NYC Radio Ep 10 (SHOW 14): release checklist

Drop date **Thu 2026-12-10** (chips counted from it). Runbook: `../NOTES_WEEKLY_RELEASE.md`.
Tracklist source: **`CWR_Ep10_V2.txt`** (Keith, 2026-12-09: the exact tracklist, 19 tracks; replaces
`HISTORY 2026-12-08.txt`). Rows are in played order; the `#` column (15..33) is not the position.
`build_ep10_tracklist.py` -> `EP10_tracklist.txt`.

**NO COPY until Keith gives his feedback** (descriptions, YouTube/SoundCloud text, social).

Status key: [x] done  [ ] to do  [?] waiting on Keith

## A. Tracklist + shows
- [x] V2 cleaned -> `EP10_tracklist.txt` (19). Name fixes: #5 artist tag "Kyle Walker" ->
      Charli XCX, Billie Eilish - Guess (Kyle Watson Dark Flip); #10 filed under Catz 'n Dogz ->
      Leon Bridges - River (Catz 'n Dogz 2024 Remix); #15 Emmy Adelle - Override (Extended Mix).
      Bracketed Beatport genres trimmed ("Techno (Raw / Deep / Hypnotic)" -> Techno).
- [x] Emmy's show added (from the Come With Google Calendar; it's on Posh):
      `ra_events` `man:2026-12-31-emmy-adelle-arlo-williamsburg`, Arlo Williamsburg, Thu 12/31,
      lineup Emmy Adelle + The Knocks. DICE lists the same night (The Knocks only); one show on the card.
- [x] `EP10_shows.json`: all 19 carry an upcoming NYC show. Tool fixes made on the way:
      `&ME` was split on "&" and missed &ME NYE (Duggal Greenhouse 12/31); RA + DICE spellings
      of Catz 'n Dogz printed twice; "LET IT HAPPEN (Tame Impala Dance Party)" at Drom was read as a
      Tame Impala show from its title (title-fill lineup entries are now ignored, as on the Scene Map).
- [x] IN / OUT times in `EP10_times.txt` (12/09). V2 rows 10 (River) and 13 (Regenerate) NOT
      played -> dropped in `build_ep10_tracklist.py`: the set is **17**. One blend: 1+2 both in 0:00,
      1 out 3:20. Mastered WAV starts aligned with the recording (0.49 s lead-in both); +1.7 s tail.
- [x] SHOW 14 synced on prod (12/09): 17 played rows in order, shows re-derived from the drop date,
      genres kept, 42 unplayed picks logged passed@14 (carry to the next show). Emmy's row got her
      Posh link as show_url. Sync tool now ignores title-fill lineups too (it had put the Drom
      Tame Impala tribute night on #11). SC link script run: Override has no SoundCloud upload
      (page shows a search link).

## B. Video
- [x] Base cards `card_previews/card_01..19.png`; blend previews `blend_01_02.png`, `blend_02_03.png`
      (new: render_episode.render_blend_card: the two tracks side by side with a lime X between,
      header stays NOW PLAYING, show chips aligned. Keith liked it 12/09.)
- [x] Audio is FINAL (Keith 12/10: no transition redo): `CWR_EP.10_Mastered.wav`, 68:56.
- [x] Cover = Janelle's Ep 10 art on SHOW 14 `cover_url` -> `CWR_Ep10_cover_src.jpg`;
      upload files `CWR_Ep10_cover_sc_1600.jpg` + `CWR_Ep10_cover_yt_1280x720.jpg` (make_thumbs.py).
      Ep 9's new art (Keith's `Ep9_Thumbnail.jpeg`) -> `Episode 9/CWR_Ep9_thumbnail_sc_1600.jpg` + `_yt_1280x720.jpg`.
- [x] Times renumbered to the 17 played -> `EP10_times17.txt`. 1 + 2 both IN 0:00, 1 OUT 3:20.
      cues_with_shows now allows equal INs when the earlier track has an OUT; render_episode skips a
      0-length solo card, so the video opens on the 1+2 blend card with the intro overlaid on it.
- [x] Cues `EP10_cues.csv`; `CWR_Ep10_mix.mp3` (320 kbps, 68:56) for SoundCloud.
- [x] Final render `CWR_Ep10_YouTube.mp4` 12/10: 68:56, 1080p h264 + AAC 192k. Frames checked: intro,
      1+2 blend (0:30), track 2 solo (4:00), Emmy 13/17 (51:40), closing 'Dec 24'.
- [x] SoundCloud: upload the mastered WAV, not the MP3 (Keith 12/10; lossless source for SC's transcode).
- [x] Upload text: `EP10_soundcloud_youtube_description.txt` (= desc_sc on SHOW 14).

## C. Upload + schedule (Keith)
- [ ] YouTube + SoundCloud uploads; SC/YT links on SHOW 14; go-live; dry-run `radio-publish-due?dry=1&station=14`
- [x] Copy: desc_public + desc_sc saved 12/09; IG caption drafted in Social Calendar (press "Use this")

## D. After it goes live
- [ ] Play both players on the episode page; read `station_notes` on SHOW 14
