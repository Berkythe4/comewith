"""short_cards.py - native 1080x1920 cards for Shorts / Reels, holiday version.

Drawn at full size (make_short.py crops the landscape card instead). Reads the
artist, title and show from the episode's cues CSV, so a card can only say what
the episode video said.

Safe area: nothing that must be read sits above y=200, below y=1500, or in the
right-hand 120px below y=1000, where Reels / Shorts draw their own buttons.

  python short_cards.py "<cues.csv>" "<cover.jpg>" "<out dir>" --ep 11 --mixed-by KRNeY 1 19 20
"""
import argparse
import csv
import json
import math
import os
import random
from datetime import date

from PIL import Image, ImageDraw, ImageFilter, ImageFont

W, H = 1080, 1920
LIME, CREAM = (166, 226, 46), (240, 230, 214)
SOFT, LINE = (190, 178, 196), (92, 72, 104)
BULBS = [(255, 59, 48), (255, 193, 37), (52, 199, 89), (64, 140, 255), (255, 122, 26), (232, 80, 220)]
F = "C:/Windows/Fonts/"


def font(name, size):
    return ImageFont.truetype(F + name, size)


def background():
    rnd = random.Random(11)
    im = Image.new("RGB", (W, H))
    d = ImageDraw.Draw(im)
    a, b = (34, 17, 42), (12, 6, 16)
    for y in range(H):
        t = y / H
        d.line([(0, y), (W, y)], fill=tuple(round(p + (q - p) * t) for p, q in zip(a, b)))
    im = im.convert("RGBA")
    for n, rlo, rhi, blur, al in ((45, 9, 20, 6, 70), (170, 2, 4, 0.7, 170)):
        lay = Image.new("RGBA", (W, H), (255, 255, 255, 0))
        ld = ImageDraw.Draw(lay)
        for _ in range(n):
            x, y, r = rnd.uniform(0, W), rnd.uniform(0, H), rnd.uniform(rlo, rhi)
            ld.ellipse([x - r, y - r, x + r, y + r], fill=(255, 255, 255, rnd.randint(al // 2, al)))
        im = Image.alpha_composite(im, lay.filter(ImageFilter.GaussianBlur(blur)))
    # string lights, drawn at 3x and reduced so the edges stay clean
    s = 3
    lay = Image.new("RGBA", (W * s, 200 * s), (0, 0, 0, 0))
    glow = Image.new("RGBA", lay.size, (0, 0, 0, 0))
    ld, gd = ImageDraw.Draw(lay), ImageDraw.Draw(glow)

    def wire(x):
        return 22 + 26 * abs(math.sin(math.pi * x / 360))

    ld.line([(x * s, wire(x) * s) for x in range(0, W + 1, 4)], fill=(38, 74, 42, 255), width=4 * s)
    for i, x in enumerate(range(45, W, 90)):
        y, c = wire(x), BULBS[i % len(BULBS)]
        gd.ellipse([(x - 40) * s, (y - 5) * s, (x + 40) * s, (y + 80) * s], fill=c + (120,))
        ld.rectangle([(x - 8) * s, (y - 3) * s, (x + 8) * s, (y + 13) * s], fill=(38, 74, 42, 255))
        ld.ellipse([(x - 17) * s, (y + 8) * s, (x + 17) * s, (y + 46) * s], fill=c + (255,))
        ld.polygon([((x - 16) * s, (y + 31) * s), ((x + 16) * s, (y + 31) * s), (x * s, (y + 66) * s)], fill=c + (255,))
        ld.ellipse([(x - 10) * s, (y + 15) * s, (x - 3) * s, (y + 27) * s], fill=(255, 255, 255, 170))
    for g in (glow.filter(ImageFilter.GaussianBlur(16 * s)), lay):
        im.alpha_composite(g.resize((W, 200), Image.LANCZOS))
    return im


def wrap(d, text, fnt, maxw):
    lines, cur = [], ""
    for w in text.split():
        t = f"{cur} {w}".strip()
        if d.textlength(t, font=fnt) <= maxw or not cur:
            cur = t
        else:
            lines.append(cur)
            cur = w
    return lines + [cur]


def fit(d, text, face, sizes, maxw, maxlines):
    """Largest size that fits; never truncates a name silently."""
    for s in sizes:
        fnt = font(face, s)
        ls = wrap(d, text, fnt, maxw)
        if len(ls) <= maxlines and all(d.textlength(x, font=fnt) <= maxw for x in ls):
            return fnt, ls, s
    raise SystemExit(f"does not fit the card: {text}")


def listen_subscribe(d, y):
    """Quiet call to action on the carousel track slides: outlined, not filled."""
    d.text((W // 2, y), "LISTEN TO THE FULL EPISODE", font=font("consolab.ttf", 34), fill=CREAM, anchor="mt")
    uf, sf = font("ariblk.ttf", 36), font("consolab.ttf", 32)
    uw, pw = d.textlength("comewith.org/radio", font=uf), d.textlength("SUBSCRIBE", font=sf) + 48
    x, mid = W / 2 - (uw + 24 + pw) / 2, y + 66
    d.text((x, mid), "comewith.org/radio", font=uf, fill=LIME, anchor="lm")
    x += uw + 24
    d.rounded_rectangle([x, mid - 26, x + pw, mid + 26], 26, outline=LIME, width=3)
    d.text((x + pw / 2, mid + 1), "SUBSCRIBE", font=sf, fill=LIME, anchor="mm")


def card(bg, cover, row, ep, mixed_by, size, head=196, foot=1402, subscribe=False):
    """head / foot = y of the header text and of the footer rule; subscribe = the carousel footer."""
    im = bg.copy()
    d = ImageDraw.Draw(im)
    cx = W // 2

    def center(y, text, fnt, fill):
        d.text((cx, y), text, font=fnt, fill=fill, anchor="mt")

    center(head, f"COME WITH NYC RADIO  ·  EP {ep}", font("consolab.ttf", 42), CREAM)
    center(head + 54, f"MIXED BY {mixed_by}", font("consolab.ttf", 42), LIME)

    top = head + 122
    mask = Image.new("L", (size * 2, size * 2), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, size * 2 - 1, size * 2 - 1], 72, fill=255)
    im.paste(cover.resize((size, size), Image.LANCZOS), (cx - size // 2, top), mask.resize((size, size), Image.LANCZOS))

    y = top + size + 38
    fnt, ls, s = fit(d, row["artist"], "ariblk.ttf", (68, 62, 56, 50, 46), 840, 2)
    for x in ls:
        center(y, x, fnt, CREAM)
        y += round(s * 1.16)
    y += 12
    fnt, ls, s = fit(d, row["title"], "arial.ttf", (54, 50, 46, 42), 840, 2)
    if len(ls) == 2 and " (" in row["title"]:      # break at the bracket, not inside it
        head, tail = row["title"].split(" (", 1)
        if all(d.textlength(x, font=fnt) <= 840 for x in (head, "(" + tail)):
            ls = [head, "(" + tail]
    for x in ls:
        center(y, x, fnt, SOFT)
        y += round(s * 1.2)
    y += 26

    show = json.loads(row["shows"])[0]
    dt = date.fromisoformat(show["date"])
    pf = font("consolab.ttf", 40)
    pills = [(f"{dt:%a %b} {dt.day}", LIME), (show["venue"], CREAM)]
    ws = [d.textlength(t, font=pf) + 60 for t, _ in pills]
    x = cx - (sum(ws) + 20) / 2
    for (t, c), w in zip(pills, ws):
        d.rounded_rectangle([x, y, x + w, y + 74], 37, fill=(24, 13, 30), outline=c if c == LIME else LINE, width=3)
        d.text((x + w / 2, y + 37), t, font=pf, fill=c, anchor="mm")
        x += w + 20
    y += 96
    center(y, "PLAYING: " + ", ".join(show["artists"]).upper(), font("consolab.ttf", 36), LIME)
    y += 40

    if y > foot - 10:
        return None
    d.line([(cx - 420, foot), (cx + 420, foot)], fill=LINE, width=2)
    if subscribe:
        listen_subscribe(d, foot + 18)
    else:
        center(foot + 18, "FULL MIX + TRACKLIST", font("consolab.ttf", 34), CREAM)
        center(foot + 58, "comewith.org/radio", font("ariblk.ttf", 40), LIME)
    return im.convert("RGB")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("cues")
    ap.add_argument("cover")
    ap.add_argument("out")
    ap.add_argument("tracks", nargs="+", help="track numbers (idx in the cues)")
    ap.add_argument("--ep", required=True)
    ap.add_argument("--mixed-by", required=True)
    a = ap.parse_args()
    with open(a.cues, encoding="utf-8-sig") as fh:
        rows = {r["idx"]: r for r in csv.DictReader(fh)}
    os.makedirs(a.out, exist_ok=True)
    bg, cover = background(), Image.open(a.cover).convert("RGB")
    # one art size for every card in the call, so the art does not jump when a
    # Short changes track: pass the tracks of ONE clip per call
    for size in range(700, 480, -10):
        cards = {t: card(bg, cover, rows[t], a.ep, a.mixed_by, size) for t in a.tracks}
        if all(cards.values()):
            break
    else:
        raise SystemExit("text does not fit above the footer")
    for t, im in cards.items():
        im.save(os.path.join(a.out, f"track_{int(t):02d}.png"))
    print(f"art {size}px: tracks {', '.join(a.tracks)}")


if __name__ == "__main__":
    main()
