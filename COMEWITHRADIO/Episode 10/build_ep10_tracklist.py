# -*- coding: utf-8 -*-
"""Ep 10 (SHOW 14): Keith's exact tracklist (CWR_Ep10_V2.txt, 2026-12-09) -> the cleaned
export the render tools read (UTF-16, tab separated).

V2 replaces HISTORY 2026-12-08.txt (Keith: "use this instead"). Its "#" column is
Rekordbox's playlist number (15..33), not the position: the ROWS are in played order,
so row N is track N.

Name fixes, all to the release spelling, because the tags on the files are rips' tags:
  5  artist tag "Kyle Walker" is wrong: the song is Kyle Watson's flip of Charli XCX
 10  "Leon Bridges - River (Catz 'n Dogz 2024 Remix)" filed under Catz 'n Dogz -> Leon Bridges
 15  "Emmy Adelle — Override Extended" -> Override (Extended Mix)
Bracketed Beatport genres are trimmed ("Techno (Raw / Deep / Hypnotic)" printed as
"TECHNO (RAW · DEEP" on the card), and "_" in tag folders reads as "/".
Everything else is byte-for-byte what Rekordbox wrote (Rødhåd stays Rødhåd).
"""
import io, os, re

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "CWR_Ep10_V2.txt")
OUT = os.path.join(HERE, "EP10_tracklist.txt")
N_TRACKS = 17
# Keith's times sheet (2026-12-09): V2 rows 10 (Leon Bridges - River) and 13 (Booka
# Shade - Regenerate) were NOT played. They are dropped here, so the export is the 17
# played tracks and SHOW 14's sync logs those two as passed.
NOT_PLAYED = {10, 13}

FIX = {  # V2 row -> (artist, title)
    5:  ("Charli XCX, Billie Eilish", "Guess (Kyle Watson Dark Flip)"),
    10: ("Leon Bridges", "River (Catz 'n Dogz 2024 Remix)"),
    15: ("Emmy Adelle", "Override (Extended Mix)"),
}

lines = io.open(SRC, encoding="utf-16").read().splitlines()
head = lines[0].split("\t")
col = {h: i for i, h in enumerate(head)}
rows = ["#\tTrack Title\tArtist\tGenre\tTime\tBPM\tKey"]
n = v = 0
for ln in lines[1:]:
    if not ln.strip():
        continue
    c = ln.split("\t")
    v += 1
    if v in NOT_PLAYED:
        continue
    n += 1
    artist, title = c[col["Artist"]], c[col["Track Title"]]
    if v in FIX:
        artist, title = FIX[v]
    genre = re.sub(r"\s*\([^)]*\)", "", c[col["Genre"]]).replace("_", " / ").strip()
    rows.append("\t".join([str(n), title, artist, genre, c[col["Time"]],
                           c[col["BPM"]], c[col["Key"]]]))

assert n == N_TRACKS and v == 19, (n, v)
with io.open(OUT, "w", encoding="utf-16") as f:
    f.write("\r\n".join(rows) + "\r\n")
print("wrote %d tracks -> %s" % (n, OUT))
