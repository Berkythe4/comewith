#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Ep 11: shows all_shows.py missed or got wrong, checked against ra_events on prod 2026-12-24.
Run after all_shows.py, before preview_cards / cues_with_shows.

  #4  Y2K          - only matches were "Y2K Parrty" / "Reggaeton Y2K" THEME nights -> removed
  #11,#12 Tony Touch - RA lists him as "DJ TONY TOUCH" (SOB's 1/21, ra 2587700)
  #13 HEYZ Shift   - HEYZ is the remixer; SILO 1/16 (same show as #1)
  #15,#27 Polo & Pan - "&" split the name; Knockdown Center 1/1 (ra 2581714)
  #18 Aquatica     - Eric Cloutier (the uploader) also plays: 12/26, venue TBA (ra 2568145)
"""
import json, os

P = os.path.join(os.path.dirname(os.path.abspath(__file__)), "EP11_shows.json")
d = json.load(open(P, encoding="utf-8"))
by = {r["n"]: r for r in d}

TONY = {"date": "2027-01-21", "venue": "SOB's", "title": "The G Simone Experience",
        "url": "https://ra.co/events/2587700", "sources": ["ra"], "artists": ["Tony Touch"]}
POLO = {"date": "2027-01-01", "venue": "Knockdown Center", "title": "New Year's Day: Polo & Pan",
        "url": "https://ra.co/events/2581714", "sources": ["ra", "dice"], "artists": ["Polo & Pan"]}
CLOUT = {"date": "2026-12-26", "venue": "TBA", "title": "WINTER RESONANCE - Eric Cloutier / KETCH / Terrence Dixon LIVE",
         "url": "https://ra.co/events/2568145", "sources": ["ra"], "artists": ["Eric Cloutier"]}
heyz = [s for s in by[1]["shows"] if "HEYZ" in s.get("artists", [])]
assert heyz, "HEYZ show missing from #1"

by[4]["shows"] = []
by[11]["shows"] = [TONY]
by[12]["shows"] = [TONY]
by[13]["shows"] = [dict(heyz[0])]
by[15]["shows"] = [POLO]
by[27]["shows"] = [POLO]
if not any(s.get("artists") == ["Eric Cloutier"] for s in by[18]["shows"]):
    by[18]["shows"] = [CLOUT] + by[18]["shows"]

with open(P + ".tmp", "w", encoding="utf-8") as f:
    json.dump(d, f, ensure_ascii=False, indent=1)
os.replace(P + ".tmp", P)
for r in d:
    print("%2d %-45s %s" % (r["n"], (r["artist"] + " - " + r["title"])[:45],
          "; ".join("%s %s (%s)" % (s["date"], s["venue"], ", ".join(s.get("artists", []))) for s in r["shows"]) or "-- NO SHOW"))

# 2026-12-24 later: #14 - Liquid Earth (the uploader) is on RA's Signal NYE Weekender lineup (ra 2577615).
# Applied directly to EP11_shows.json; re-add here if all_shows.py is re-run.
