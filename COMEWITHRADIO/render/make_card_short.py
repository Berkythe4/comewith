"""make_card_short.py - a Short / Reel from short_cards.py cards + the mix audio.

  python make_card_short.py "<mix.wav>" <start> <end> "<out.mp4>" "<card.png>" [<mm:ss> "<card.png>" ...]

Times are mix times (m:ss). Extra cards crossfade in at the mix time given.
Audio comes from the mix itself, not the already compressed episode video.
"""
import subprocess
import sys

FADE = 0.5


def secs(t):
    s = 0.0
    for p in t.split(":"):
        s = s * 60 + float(p)
    return s


def main():
    mix, start, end, out, first, *rest = sys.argv[1:]
    a, b = secs(start), secs(end)
    dur = b - a
    cards = [(0.0, first)] + [(secs(rest[i]) - a, rest[i + 1]) for i in range(0, len(rest), 2)]
    if not 0 < dur <= 180 or any(not 0 <= t < dur for t, _ in cards):
        raise SystemExit("check the times: clip must be 0-180s and card changes inside it")
    cmd = ["ffmpeg", "-v", "error", "-y"]
    for _, c in cards:
        cmd += ["-loop", "1", "-framerate", "30", "-t", f"{dur}", "-i", c]
    cmd += ["-ss", f"{a}", "-t", f"{dur}", "-i", mix]
    fc, last = "[0:v]format=rgba[b0];", "b0"
    for i, (t, _) in enumerate(cards[1:], 1):
        fc += (f"[{i}:v]format=rgba,fade=t=in:st={t}:d={FADE}:alpha=1[c{i}];"
               f"[{last}][c{i}]overlay=0:0[b{i}];")
        last = f"b{i}"
    # progress line along the bottom of the card's rule
    fc += (f"color=c=0xA6E22E:s=840x6:r=30:d={dur}[bar];"
           f"color=c=0x5C4868:s=840x6:r=30:d={dur}[trk];"
           f"[trk][bar]overlay=x='-840+840*t/{dur}':y=0[pg];"
           f"[{last}][pg]overlay=120:1400,format=yuv420p[v];"
           f"[{len(cards)}:a]afade=t=in:d=0.15,afade=t=out:st={dur - 1}:d=1[a]")
    cmd += ["-filter_complex", fc, "-map", "[v]", "-map", "[a]", "-t", f"{dur}", "-r", "30",
            "-c:v", "libx264", "-preset", "medium", "-crf", "17", "-profile:v", "high",
            "-colorspace", "bt709", "-color_primaries", "bt709", "-color_trc", "bt709",
            "-c:a", "aac", "-b:a", "256k", "-ar", "48000", "-movflags", "+faststart", out]
    sys.exit(subprocess.run(cmd).returncode)


if __name__ == "__main__":
    main()
