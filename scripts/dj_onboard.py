"""Give an artist a login to the booking tool (bookings.html).

    python scripts/dj_onboard.py --ref yaytdosxfhcqatmhctzk --actor <actor uuid>          # dry: says what it would do
    python scripts/dj_onboard.py --ref yaytdosxfhcqatmhctzk --actor <actor uuid> --send   # does it

What it does:
  1. Reads the actor (must exist, not deleted, have an email, and not already be linked to a login).
  2. If an auth user with that email already exists (e.g. a radio listener account), it LINKS that one
     and sends nothing. Otherwise it sends a Supabase INVITE (one auth email - the project is capped at
     2/hour until custom SMTP is set up) whose link opens bookings.html, where they set a password.
  3. Sets actors.user_id. The profile row stays role 'customer': the tool needs no admin role, and
     dj_is_artist() is what unlocks it.
The artist's email is read from the database and never printed in full. Sending is outward-facing:
run --send only on Keith's say-so.
"""
import argparse, json, re, sys, urllib.request, urllib.error
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REDIRECT = "https://comewith.org/bookings.html"

ap = argparse.ArgumentParser()
ap.add_argument("--ref", required=True, help="project ref, as a literal (prod: yaytdosxfhcqatmhctzk)")
ap.add_argument("--actor", required=True)
ap.add_argument("--send", action="store_true")
a = ap.parse_args()
if not re.fullmatch(r"[0-9a-f-]{36}", a.actor): sys.exit("--actor must be a uuid")
print(f"[dj_onboard] project={a.ref} actor={a.actor} mode={'SEND' if a.send else 'dry'}")

env = {}
for line in (ROOT / ".env").read_text(encoding="utf-8").splitlines():
    if "=" in line and not line.strip().startswith("#"):
        k, v = line.split("=", 1); env[k.strip()] = v.strip().strip("'\"")
PAT = env.get("SBP_PAT") or sys.exit("SBP_PAT missing from .env")
UA = {"User-Agent": "comewith-dj-onboard/1.0"}

def sql(q):
    req = urllib.request.Request(f"https://api.supabase.com/v1/projects/{a.ref}/database/query",
                                 data=json.dumps({"query": q}).encode(), method="POST",
                                 headers={"Authorization": "Bearer " + PAT, "Content-Type": "application/json", **UA})
    try: return json.load(urllib.request.urlopen(req, timeout=60))
    except urllib.error.HTTPError as e: sys.exit(f"SQL failed: {e.code} {e.read().decode()[:300]}")

def mask(e):
    u, _, d = e.partition("@"); return (u[:2] + "***@" + d) if d else "***"

rows = sql(f"select id, display_name, email, user_id, public_profile, deleted_at from public.actors where id = '{a.actor}'")
if not rows: sys.exit("no such actor")
act = rows[0]
if act["deleted_at"]: sys.exit("actor is deleted")
if act["user_id"]: sys.exit(f"{act['display_name']} is already linked to a login ({act['user_id']}). Nothing to do.")
email = (act["email"] or "").strip().lower()
if not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", email): sys.exit(f"{act['display_name']} has no usable email on their actor row")
lit = email.replace("'", "''")
print(f"  artist: {act['display_name']}  email: {mask(email)}  public_profile: {act['public_profile']}")

existing = sql(f"select id from auth.users where lower(email) = '{lit}'")
linked_to = sql(f"select a.display_name from public.actors a join auth.users u on u.id = a.user_id where lower(u.email) = '{lit}'") if existing else []
if linked_to: sys.exit(f"that login is already linked to another actor ({linked_to[0]['display_name']}). Resolve by hand.")

if existing:
    uid = existing[0]["id"]
    print(f"  an account already exists for {mask(email)} - will LINK it, no email sent")
else:
    print(f"  no account yet - will send ONE Supabase invite to {mask(email)} (link opens {REDIRECT})")
    uid = None

if not a.send:
    print("dry run: nothing changed. Re-run with --send."); sys.exit(0)

if uid is None:
    req = urllib.request.Request(f"https://api.supabase.com/v1/projects/{a.ref}/api-keys?reveal=true", headers={"Authorization": "Bearer " + PAT, **UA})
    srk = [k["api_key"] for k in json.load(urllib.request.urlopen(req)) if k.get("name") == "service_role"][0]
    req = urllib.request.Request(f"https://{a.ref}.supabase.co/auth/v1/invite?redirect_to={urllib.request.quote(REDIRECT, safe='')}",
                                 data=json.dumps({"email": email, "data": {"invited_for": "bookings"}}).encode(), method="POST",
                                 headers={"Authorization": "Bearer " + srk, "apikey": srk, "Content-Type": "application/json", **UA})
    try: uid = json.load(urllib.request.urlopen(req, timeout=60))["id"]
    except urllib.error.HTTPError as e:
        body = e.read().decode()[:300]
        sys.exit(f"invite failed: {e.code} {body}" + ("\n  (auth email cap: 2/hour project-wide - wait, or set up Resend SMTP)" if e.code == 429 else ""))
    print(f"  invite sent; auth user {uid}")

done = sql(f"update public.actors set user_id = '{uid}' where id = '{a.actor}' and user_id is null returning id")
if len(done) != 1: sys.exit("link did not apply (actor changed underneath?)")
prof = sql(f"select role, deleted_at from public.profiles where id = '{uid}'")
print(f"  linked. profile role = {prof[0]['role'] if prof else 'MISSING'}")
if not prof: print("  WARNING: no profiles row - handle_new_user did not fire; bookings will not unlock")
