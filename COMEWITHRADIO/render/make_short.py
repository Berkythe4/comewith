"""make_short.py - cut a vertical YouTube Short from a finished episode video.

The episode video is a 1920x1080 card per track (cover art left, artist /
title / genre / show pills right). A centre crop to 9:16 would cut the text,
so this RESTACKS the card instead, on a 1080x1920 canvas:

    COME WITH NYC RADIO . EP n          (header, drawn)
    cover art                           (cropped from the card, enlarged)
    artist / title / genre [/ pills]    (cropped from the card)
    FULL EPISODE + EVERY TRACK          (footer, drawn - above the Shorts UI)
    comewith.org/radio

Usage:
  python COMEWITHRADIO/render/make_short.py "<episode.mp4>" <start mm:ss> <end mm:ss> <out.mp4> \
      --ep 10 [--no-pills]

--no-pills drops the date / venue row: use it when the artist's show has
already happened, so the Short does not advertise a past date.
Crop boxes match the card layout of make_episode.py (EP 10, 2026-12). If the
card layout changes, re-check them against a real frame.
"""
import argparse
import subprocess
import sys

FONT_BLACK = "C\\:/Windows/Fonts/ariblk.ttf"
FONT_MONO = "C\\:/Windows/Fonts/consola.ttf"
GREEN = "0xC6F24E"

# (x, y, w, h) in the 1920x1080 card
COVER = (96, 212, 472, 472)
TEXT_WITH_PILLS = (640, 290, 1200, 350)   # artist .. show pills ("05 / 17" left out)
TEXT_NO_PILLS = (640, 290, 1200, 250)     # artist .. genre
BG = "0x150D1C"                           # the card's own dark


def secs(t: str) -> float:
    parts = [float(p) for p in t.split(":")]
    s = 0.0
    for p in parts:
        s = s * 60 + p
    return s


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("start")
    ap.add_argument("end")
    ap.add_argument("out")
    ap.add_argument("--ep", required=True)
    ap.add_argument("--no-pills", action="store_true")
    a = ap.parse_args()

    start, end = secs(a.start), secs(a.end)
    dur = end - start
    if dur <= 0 or dur > 180:
        print(f"clip is {dur:.1f}s - a Short must be 0-180s", file=sys.stderr)
        return 2

    cx, cy, cw, ch = COVER
    tx, ty, tw, th = TEXT_NO_PILLS if a.no_pills else TEXT_WITH_PILLS
    text_h = round(th * 1000 / tw)
    fade_out = max(dur - 1.0, 0)
    foot = 1060 + text_h + 70

    fc = (
        "[0:v]split=2[c][t];"
        f"color=c={BG}:s=1080x1920:r=30:d={dur:.3f}[bg];"
        f"[c]crop={cw}:{ch}:{cx}:{cy},scale=720:720[cov];"
        # the text block is shown as a deliberate panel: the card's gradient
        # never matches a flat background, so give it an edge on purpose
        f"[t]crop={tw}:{th}:{tx}:{ty},scale=1000:{text_h},"
        f"drawbox=x=0:y=0:w=iw:h=ih:color=0x4A3D58:t=3[txt];"
        "[bg][cov]overlay=180:300[v1];"
        f"[v1][txt]overlay=40:1060[v2];"
        f"[v2]drawtext=fontfile='{FONT_MONO}':text='COME WITH NYC RADIO  ·  EP {a.ep}':"
        f"fontcolor={GREEN}:fontsize=44:x=(w-text_w)/2:y=190,"
        f"drawtext=fontfile='{FONT_BLACK}':text='FULL EPISODE + EVERY TRACK':"
        f"fontcolor=white:fontsize=50:x=(w-text_w)/2:y={foot},"
        f"drawtext=fontfile='{FONT_MONO}':text='comewith.org/radio':"
        f"fontcolor={GREEN}:fontsize=46:x=(w-text_w)/2:y={foot + 75},"
        "format=yuv420p[v];"
        f"[0:a]afade=t=in:d=0.15,afade=t=out:st={fade_out:.2f}:d=1.0[a]"
    )
    cmd = [
        "ffmpeg", "-v", "error", "-y", "-ss", f"{start:.3f}", "-t", f"{dur:.3f}", "-i", a.src,
        "-filter_complex", fc, "-map", "[v]", "-map", "[a]",
        "-r", "30", "-c:v", "libx264", "-preset", "medium", "-crf", "18",
        "-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart", a.out,
    ]
    r = subprocess.run(cmd)
    return r.returncode


if __name__ == "__main__":
    sys.exit(main())
