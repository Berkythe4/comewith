"""recap_slides.py - 1080x1350 Instagram recap carousel, same look as short_cards.py.

  python recap_slides.py "<cues.csv>" "<cover.jpg>" "<out dir>" --ep 11 --mixed-by KRNeY \
      --next "EP 12  ·  THU JAN 7" --next-by Berky 19 6 20 1 11

Cover, one slide per track in the order given, then a listen + subscribe slide.
"""
import argparse
import csv
import os

from PIL import Image, ImageDraw

from short_cards import CREAM, LIME, LINE, SOFT, W, background, card, font

H = 1350


def paste_art(im, cover, size, top):
    mask = Image.new("L", (size * 2, size * 2), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, size * 2 - 1, size * 2 - 1], 72, fill=255)
    im.paste(cover.resize((size, size), Image.LANCZOS), ((W - size) // 2, top), mask.resize((size, size), Image.LANCZOS))


def main():
    ap = argparse.ArgumentParser()
    for x in ("cues", "cover", "out"):
        ap.add_argument(x)
    ap.add_argument("tracks", nargs="+")
    for x in ("--ep", "--mixed-by", "--next", "--next-by"):
        ap.add_argument(x, required=True)
    a = ap.parse_args()
    with open(a.cues, encoding="utf-8-sig") as fh:
        rows = {r["idx"]: r for r in csv.DictReader(fh)}
    os.makedirs(a.out, exist_ok=True)
    bg, art = background().crop((0, 0, W, H)), Image.open(a.cover).convert("RGB")
    cx, slides = W // 2, []

    def text(d, y, t, f, size, fill):
        d.text((cx, y), t, font=font(f, size), fill=fill, anchor="mt")

    im = bg.copy()
    paste_art(im, art, 780, 160)
    d = ImageDraw.Draw(im)
    text(d, 985, "IN CASE YOU MISSED IT", "ariblk.ttf", 60, LIME)
    text(d, 1080, f"COME WITH NYC RADIO  ·  EP {a.ep}", "consolab.ttf", 44, CREAM)
    text(d, 1140, f"MIXED BY {a.mixed_by}", "consolab.ttf", 44, CREAM)
    text(d, 1225, "SWIPE FOR THE TRACKS + SHOWS  →", "consolab.ttf", 34, SOFT)
    slides.append(im)

    for size in range(620, 420, -10):        # one art size, so it holds still on a swipe
        mid = [card(bg, art, rows[t], a.ep, a.mixed_by, size, head=140, foot=1210, subscribe=True) for t in a.tracks]
        if all(mid):
            break
    else:
        raise SystemExit("text does not fit above the footer")
    slides += mid

    im = bg.copy()
    paste_art(im, art, 430, 150)
    d = ImageDraw.Draw(im)
    text(d, 625, "LISTEN TO THE", "ariblk.ttf", 72, CREAM)
    text(d, 710, "FULL EPISODE", "ariblk.ttf", 72, CREAM)
    text(d, 812, "comewith.org/radio", "ariblk.ttf", 52, LIME)
    d.rounded_rectangle([cx - 330, 915, cx + 330, 1013], 49, fill=LIME)
    d.text((cx, 964), "SUBSCRIBE ON YOUTUBE", font=font("ariblk.ttf", 42), fill=(20, 10, 26), anchor="mm")
    text(d, 1036, "A new NYC mix every other Thursday", "arial.ttf", 38, SOFT)
    d.line([(cx - 420, 1118), (cx + 420, 1118)], fill=LINE, width=2)
    text(d, 1146, f"NEXT: {a.next}", "consolab.ttf", 44, CREAM)
    text(d, 1204, f"MIXED BY {a.next_by}", "consolab.ttf", 44, LIME)
    slides.append(im)

    for i, s in enumerate(slides, 1):
        s.convert("RGB").save(os.path.join(a.out, f"slide_{i}.jpg"), quality=95, subsampling=0)
    print(len(slides), "slides, art", size)


if __name__ == "__main__":
    main()
