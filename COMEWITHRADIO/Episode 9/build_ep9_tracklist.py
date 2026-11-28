# -*- coding: utf-8 -*-
"""Ep 9 (SHOW 13): Keith's hand list (Show_13_Tracklist.txt) -> the Rekordbox-shaped
export the render tools read (UTF-16, tab separated) + the "N = h:mm:ss" times sheet.

Names are corrected to the release spelling (the station's SoundCloud rows), because the
hand list was typed fast: "Brian Kearney - Back Once Gain", "Tory Boi", "Cylces",
"Arnold Veal". Every correction is listed in EP9_checklist.md.
"""
import io, os

HERE = os.path.dirname(os.path.abspath(__file__))
MIX_SECS = 3682.41  # ffprobe CWR_Show13.wav

# (start, artist, title) in played order
T = [
    ("0:00",  "Of The Trees, Tape B", "Brackish"),
    ("2:18",  "Skrillex, Missy Elliott & Mr. Oizo", "RATATA (Bryan Kearney Rework)"),
    ("3:40",  "Bryan Kearney", "Back Once Again"),
    ("4:35",  "Britney Spears", "I Wanna Go (John Summit Remix)"),
    ("5:40",  "MPH, Skrillex", "Mirage"),
    ("7:36",  "TroyBoi, Jon Casey", "Zurna"),
    ("9:27",  "TroyBoi", "GO OFF! (with MC Harvey)"),
    ("11:40", "Billy Gillies", "DNA (Loving You) [feat. Hannah Boleyn]"),
    ("13:47", "Of The Trees, Player Dave", "Acadia"),
    ("16:32", "BNYX®", "SWITCH IT"),
    ("18:59", "Nero", "Talking to God"),
    ("20:28", "Nero", "Gravity"),
    ("23:46", "EDEN", "Twiin"),
    ("26:19", "AMTRAC", "Believe"),
    ("29:11", "GoldFish, Bruno Be", "Coffee In The Afternoon (feat. Dena Williams)"),
    ("30:56", "Bonobo", "Cycles"),
    ("33:45", "Patrice Bäumel", "This World"),
    ("36:12", "Sander van Doorn", "High On You (feat. Melissa de Kleine)"),
    ("37:58", "David Morales, Elle Cato", "And I Am Telling You I'm Not Going (2026 Extended Remix)"),
    ("40:18", "Catz 'n Dogz, Miller Blue", "Dance For You"),
    ("41:30", "Bonobo, Aanya Martin", "Can’t You See"),
    ("44:25", "John Summit, Absolutely", "DON'T BELIEVE IT"),
    ("46:16", "Kyle Watson", "Keep Control"),
    ("48:50", "BIJOU", "Baseline Rhythm"),
    ("50:41", "Kyle Watson", "At Ya (Extended Mix)"),
    ("52:18", "Catz 'n Dogz, Aaron Veal", "Out Of Control"),
    ("54:45", "Biscits", "Freak (Deeper Purpose & Buogo Remix)"),
    ("55:48", "MIJA", "I WANNA BE A BIG STAR (ft. Cakes Da Killa & Wreckno)"),
    ("58:00", "Skream, Alex Culross", "Bass Tool"),
    ("59:50", "Nora En Pure", "Watermark"),
]


def secs(v):
    m, s = v.split(":")
    return int(m) * 60 + int(s)


def hms(n):
    n = int(round(n))
    return "%d:%02d:%02d" % (n // 3600, n % 3600 // 60, n % 60)


starts = [secs(t[0]) for t in T]
assert starts == sorted(starts) and len(set(starts)) == len(starts)
ends = starts[1:] + [MIX_SECS]

rows = ["#\tTrack Title\tArtist\tGenre\tTime\tBPM\tKey"]
times = ["# Ep 9 (SHOW 13) start times, from Keith's Show_13_Tracklist.txt"]
for i, ((st, artist, title), a, b) in enumerate(zip(T, starts, ends), 1):
    d = int(round(b - a))
    rows.append("%d\t%s\t%s\t\t%02d:%02d\t\t" % (i, title, artist, d // 60, d % 60))
    times.append("%d = %s   %s - %s" % (i, hms(a), artist, title))

with io.open(os.path.join(HERE, "EP9_tracklist.txt"), "w", encoding="utf-16") as f:
    f.write("\r\n".join(rows) + "\r\n")
with io.open(os.path.join(HERE, "EP9_times.txt"), "w", encoding="utf-8") as f:
    f.write("\n".join(times) + "\n")
print("wrote %d tracks; last ends at %s (mix %s)" % (len(T), hms(ends[-1]), hms(MIX_SECS)))
