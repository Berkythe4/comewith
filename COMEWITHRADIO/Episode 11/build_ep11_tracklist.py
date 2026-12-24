#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Ep 11 (SHOW 15, mixed by KRNeY): Keith's chapter list -> the two files the render tools read.

Source: "Show15 Ep11 track list.txt" (YouTube-chapter style, artist = the SoundCloud UPLOADER).
No Rekordbox export this episode, so the credits below are cleaned by hand: the uploader
("Danny Tenaglia (Official)", "Lustwerk Music", "Liquid Earth") is replaced by who actually made
the record, and the remixer stays in brackets so credits_of() picks them up for show chips.

!! DO NOT RE-RUN without re-adding genres: after the 12-24 Beatport sync the Genre column of
!! CWR_Ep11_V2.txt was filled from SHOW 15 (Tony Touch x2 = Hip-Hop by hand). This script blanks it.

Writes:
  CWR_Ep11_V2.txt   Rekordbox-shaped export (UTF-16, tab separated, header names) - no bpm/key/genre
  EP11_times.txt    "N = mm:ss" start sheet
"""
import os

HERE = os.path.dirname(os.path.abspath(__file__))

# (start, artist, title)  - played order
T = [
    ("0:00",  "Imogen Heap, HEYZ",                      "Hide And Seek (HEYZ Flip)"),
    ("1:18",  "Ian Asher",                              "Runaway (U & I)"),
    ("3:02",  "SAN PACHO",                              "Bootay"),
    ("6:02",  "Y2K",                                    "Wawawa"),
    ("8:44",  "Natte Visstick, Vieze Asbak, Mr. Polska", "Polska Jumpstyle (Yellow Claw Trap Remix)"),
    ("9:53",  "Yellow Claw, REXY=DEXY",                 "KAMIKAZE"),
    ("11:20", "Timmy Trumpet",                          "Drinking To Forget You (feat. CERES)"),
    ("13:14", "Ian Asher",                              "Way Too Self Aware"),
    ("15:31", "Timmy Trumpet",                          "In My Head"),
    ("17:38", "Objekt",                                 "Bad Apples"),
    ("20:08", "Tony Touch",                             "The Piece Maker (feat. Gang Starr)"),
    ("22:46", "Tony Touch",                             "What's That? [Que Eso?] (feat. De La Soul & Mos Def)"),
    ("25:02", "Hanumankind, Kumarion",                  "Big Dawgs Want It (HEYZ Shift)"),
    ("26:13", "Kyson, Urulu",                          "I've Got You (Urulu Reinterpretation)"),
    ("28:57", "Polo & Pan",                             "Jiminy"),
    ("30:32", "&ME",                                    "L.I.F.E"),
    ("32:46", "Macchiatto, Galcher Lustwerk",           "Let's Go"),
    ("35:32", "Donato Dozzy",                           "Aquatica"),
    ("37:18", "The Knocks",                             "No Requests (Extended Mix)"),
    ("39:45", "Danny Tenaglia",                         "Move That Body"),        # Keith 12-24: list said 36:45
    ("42:20", "Deborah Cox",                            "Nobody's Supposed To Be Here (Hex Hector Dance Mix)"),
    ("44:28", "SOSA",                                   "Bugbeat (Extended Mix)"),
    ("45:45", "Nicole Moudaber",                        "Body and Soul"),
    ("46:58", "Nicole Moudaber",                        "Slap Back"),
    ("49:02", "Patrick Topping",                        "All the DJs"),
    ("50:30", "Anti Up",                                "Right Now (San Pacho Remix)"),
    ("52:29", "Polo & Pan",                             "Ani Kuni"),
    ("54:23", "Rinzen",                                 "Come Back 2 Me"),
    ("55:23", "Ian Asher",                              "All Good Things (Come To An End)"),
    ("57:50", "Justin Timberlake",                      "Rock Your Body (Twin Diplomacy Remix)"),
]

cols = ["#", "Track Title", "Artist", "Genre", "Time", "BPM", "Key"]
rows = ["\t".join(cols)]
for i, (_, a, t) in enumerate(T, 1):
    rows.append("\t".join([str(i), t, a, "", "", "", ""]))
with open(os.path.join(HERE, "CWR_Ep11_V2.txt"), "w", encoding="utf-16", newline="") as f:
    f.write("\r\n".join(rows) + "\r\n")

with open(os.path.join(HERE, "EP11_times.txt"), "w", encoding="utf-8") as f:
    f.write("# Come With NYC Radio Ep 11 (SHOW 15, mixed by KRNeY): start times\n")
    f.write("# From 'Show15 Ep11 track list.txt'. A '?' = not yet confirmed.\n")
    for i, (s, a, t) in enumerate(T, 1):
        f.write("%d = %s    # %s - %s\n" % (i, s, a, t))
print("wrote %d tracks" % len(T))
