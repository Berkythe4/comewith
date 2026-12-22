"""Fill venues with the details Resident Advisor PUBLISHES (address, website, phone, capacity, RA page).

    SBP_REF=yaytdosxfhcqatmhctzk python -X utf8 scripts/enrich_venues_public.py            # dry: report only
    SBP_REF=yaytdosxfhcqatmhctzk python -X utf8 scripts/enrich_venues_public.py --write    # fill the blanks

Feeds the DJ tool's venue directory (295, dj_public_venues). Re-run it when new rooms have appeared.
Rules:
 * Identity comes from the RA EVENT we already hold (event -> its venue id), never from a name search. A room with
   no RA event is reported and left alone.
 * The RA venue must be the same room: equal normalised name, or (a room inside a building / a respelling) a pin
   within 250 m. Otherwise it is listed for a person, not written.
 * Only BLANKS are filled. A value already on the venue is never overwritten. RA's own contact fields go in
   public_phone, never contact_phone (which is Come With's private contact).
"""
import json, re, subprocess, sys, unicodedata, urllib.request
from concurrent.futures import ThreadPoolExecutor
from math import asin, cos, radians, sin, sqrt
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
WRITE = "--write" in sys.argv
UA = {"Content-Type": "application/json", "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)", "Referer": "https://ra.co/events/us/newyork"}
Q = "query($id: ID!){ event(id:$id){ venue { id name address contentUrl website phone capacity isClosed tba location { latitude longitude } } } }"


def db(sql):
    p = subprocess.run([sys.executable, "-X", "utf8", str(ROOT / "db.py"), "-"], input=sql, capture_output=True, text=True, encoding="utf-8", cwd=ROOT)
    if p.returncode:
        sys.exit(p.stderr)
    return json.loads(p.stdout)


def ra(event_id):
    req = urllib.request.Request("https://ra.co/graphql", data=json.dumps({"query": Q, "variables": {"id": event_id}}).encode(), headers=UA)
    j = json.loads(urllib.request.urlopen(req, timeout=25).read())
    if j.get("errors"):
        raise RuntimeError(str(j["errors"])[:200])
    return (j.get("data") or {}).get("event", {}).get("venue")


def norm(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode().lower().replace("&", " and ")
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def metres(a, b, c, d):
    a, b, c, d = map(radians, (a, b, c, d))
    return 12742000 * asin(sqrt(sin((c - a) / 2) ** 2 + cos(a) * cos(c) * sin((d - b) / 2) ** 2))


def q(v):
    return "null" if v is None else "'" + str(v).replace("'", "''") + "'"


def website(u):
    u = (u or "").strip()
    if not u or " " in u or "." not in u:
        return None
    return u if re.match(r"https?://", u, re.I) else "https://" + u


rows = db("""select v.id, v.name, v.address, v.website, v.capacity, v.lat, v.lng,
  (select e.content_url from ra_events e where e.venue_id = v.id and e.source = 'ra' order by e.event_date desc limit 1) as ev
  from venues v where v.deleted_at is null order by v.name, v.id""")
out, review, none, failed = [], [], [], []


def look(r):
    m = re.search(r"/events/(\d+)", r["ev"] or "")
    if not m:
        return None, None
    try:
        return ra(m.group(1)), None
    except Exception as e:  # reported, never read as "RA has nothing"
        return None, str(e)


with ThreadPoolExecutor(6) as pool:  # six at a time: ~15 s for 200 rooms, still gentle on RA
    looked = list(pool.map(look, rows))
for r, (v, bad) in zip(rows, looked):
    if bad:
        failed.append(f"{r['name']}: {bad}"); continue
    if not r["ev"]:
        none.append(r["name"]); continue
    if not v or v.get("tba") or re.match(r"tba\b", (v.get("name") or ""), re.I):
        none.append(r["name"] + " (TBA on RA)"); continue
    loc = v.get("location") or {}
    dist = metres(r["lat"], r["lng"], loc["latitude"], loc["longitude"]) if r["lat"] and loc.get("latitude") else None
    if norm(v["name"]) != norm(r["name"]) and not (dist is not None and dist < 250):
        review.append(f"{r['name']}  ->  RA: {v['name']} ({'no pin' if dist is None else str(round(dist)) + ' m'}) {v.get('address')}"); continue
    cap = re.sub(r"\D", "", v.get("capacity") or "")
    addr = re.sub(r"\s+", " ", (v.get("address") or "").replace(";", ",")).strip(" ,") or None
    out.append(dict(id=r["id"], name=r["name"], ra_name=v["name"], ra_id=v["id"], address=addr, website=website(v.get("website")),
                    phone=(v.get("phone") or "").strip() or None, capacity=int(cap) if cap and 0 < int(cap) < 200000 else None,
                    closed=bool(v.get("isClosed"))))
print(f"{len(rows)} venues: {len(out)} matched, {len(review)} need a person, {len(none)} not on RA, {len(failed)} FAILED to read")
for k in ("address", "website", "phone", "capacity"):
    print(f"  {k}: {sum(1 for x in out if x[k])}")
print("  closed:", [x["name"] for x in out if x["closed"]])
print("  matched by pin, different name:", [f"{x['name']} = {x['ra_name']}" for x in out if norm(x["name"]) != norm(x["ra_name"])])
print("REVIEW:", *review, sep="\n  ")
print("NOT ON RA:", ", ".join(none))
if failed:
    print("FAILED:", *failed, sep="\n  ")
if "--sample" in sys.argv:
    print(json.dumps(out[:200], indent=0, ensure_ascii=False))
if WRITE and out:
    vals = ",\n".join(f"({q(x['id'])}::uuid,{q(x['ra_id'])},{q(x['address'])},{q(x['website'])},{q(x['phone'])},{x['capacity'] or 'null'}::int,{str(x['closed']).lower()})" for x in out)
    res = db(f"""with d(id, ra_id, address, website, phone, capacity, closed) as (values {vals})
      update public.venues v set ra_id = coalesce(v.ra_id, d.ra_id), ra_url = coalesce(v.ra_url, 'https://ra.co/clubs/' || d.ra_id),
        address = coalesce(nullif(btrim(v.address), ''), d.address), website = coalesce(nullif(btrim(v.website), ''), d.website),
        public_phone = coalesce(v.public_phone, d.phone), capacity = coalesce(v.capacity, d.capacity), is_closed = d.closed
      from d where v.id = d.id returning v.id""")
    print("WROTE", len(res), "venues")
