"""End-to-end test of Social Calendar v3 (288 + social-mcp v8), on PROD.

    python scripts/e2e_social_v3.py

Part F of the 2026-12-21 sprint, live:
  1. the backfill tagged Shorts, polls and Posts-tab recaps YouTube / Keith
  2. Tuesday 2026-12-29 has ONE shared recap: Both, Keith (YouTube) + Janelle (Instagram) - 291
  3. Janelle attaches a reel file -> Keith's bell rings; "Make YouTube Short" (the RPC,
     as Keith) creates the linked twin; Keith can read the file (storage RLS) and a
     signed URL downloads the same bytes
  4. update_post_meta moves an idea post 6 PM -> 3 PM and the note appears; an approved
     post moves only with keith_approved (and the owner is belled)
  5. list_posts owner=martin returns only Martin's posts
  plus: posted posts refused, no delete, bad secret 404.

Everything it creates is removed at the end: test posts (hard delete, notes cascade),
their notifications, the storage object. connector_log rows stay - it is a log.
Signed-in steps run as Janelle / Keith with `set local role authenticated` + JWT claims,
so RLS and the triggers are in the path. Needs SBP_PAT and SOCIAL_MCP_SECRET in .env.
"""
import io
import json
import sys
import urllib.error
import urllib.request

sys.path.insert(0, str(__import__("pathlib").Path(__file__).resolve().parent))
import e2e_social_mcp as base  # noqa: E402  (mcp / tool / sql / check helpers)
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace", line_buffering=True)

REF, KEITH, JANELLE = base.REF, base.KEITH, base.JANELLE
MARTIN = "090ceac3-a8d9-4842-b84d-f0d821bd3b03"
STAMP = base.STAMP
UA = {"User-Agent": "comewith-e2e"}
check, tool, sql = base.check, base.tool, base.sql


def as_user(uid, body, commit=True):
    return sql(f"""begin;
select set_config('request.jwt.claims', '{{"sub":"{uid}","role":"authenticated"}}', true);
set local role authenticated;
{body}
{'commit;' if commit else ''}""")


def secret_key():
    req = urllib.request.Request(f"https://api.supabase.com/v1/projects/{REF}/api-keys?reveal=true",
                                 headers={"Authorization": "Bearer " + base.env("SBP_PAT"), **UA})
    keys = json.load(urllib.request.urlopen(req))
    k = [x["api_key"] for x in keys if x.get("type") == "secret"] or [x["api_key"] for x in keys if x.get("name") == "service_role"]
    return k[0]


def storage(method, path, key, data=None, ctype=None):
    h = {"Authorization": "Bearer " + key, "apikey": key, **UA}
    if ctype:
        h["Content-Type"] = ctype
    req = urllib.request.Request(f"https://{REF}.supabase.co/storage/v1/{path}", data=data, method=method, headers=h)
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return r.status, r.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()


def main():
    made, obj, key = [], None, None
    try:
        # ---- 1. backfill ---------------------------------------------------------------
        rows = sql("""select title, platform, format, (select is_owner from profiles where id = owner_id) as keith
                      from social_posts where deleted_at is null and title !~* 'premiere teaser'
                        and (title ~* '\\mshorts?\\M' or title ~* 'youtube poll' or title ~* '\\(youtube posts tab\\)')""")
        bad = [r["title"] for r in rows if r["platform"] != "youtube" or not r["keith"]
               or r["format"] not in ("short", "community")]
        check(len(rows) >= 15 and not bad, f"1. backfill: {len(rows)} Shorts / polls / Posts-tab recaps are YouTube + Keith"
              + (f" (wrong: {bad[:3]})" if bad else ""))
        gone = sql("select count(*)::int n from social_posts where deleted_at is null and title ~* '^CWR Ep1[1-6] (youtube poll|premiere teaser)'")[0]
        check(gone["n"] == 0, f"   no pre-drop poll / teaser left for Ep11-16 (291): {gone['n']}")

        # ---- 2. the Tuesday with both recaps ----------------------------------------------
        tue = sql("""select title, platform, (select case when is_owner then 'K' when email = 'janelle@comewith.org' then 'J' else '?' end
                     from profiles where id = owner_id) || (select case when email = 'janelle@comewith.org' then 'J' else '' end
                     from profiles where id = co_owner_id) o from social_posts where deleted_at is null and title ~* 'recap'
                     and (scheduled_for at time zone 'America/New_York')::date = '2026-12-29'""")
        pairs = sorted((r["platform"], r["o"]) for r in tue)
        check(pairs == [("both", "KJ")], f"2. Tue 12-29: ONE shared recap, ◎ J ▶ K -> {pairs}")

        # ---- 3. the reel hand-off --------------------------------------------------------
        r = tool("create_post_skeleton", {"title": f"E2E v3 reel {STAMP} - delete me", "scheduled_at": "2027-06-01T18:00:00-04:00",
                                           "account": "come_with", "format": "reel", "phase": "general"})
        reel = r.get("created", {}).get("id")
        made.append(reel)
        check(bool(reel) and r["created"]["platform"] == "instagram" and r.get("owner") == "janelle",
              "3. IG reel skeleton -> platform instagram, owner Janelle (default)")
        key = secret_key()
        obj = f"{reel}/{STAMP}-e2e-reel.mp4"
        payload = b"\x00\x00\x00\x18ftypmp42 e2e " + STAMP.encode()
        st, _ = storage("POST", f"object/social-assets/{obj}", key, payload, "video/mp4")
        check(st == 200, f"   file uploaded to the private social-assets bucket ({st})")
        r = as_user(JANELLE, f"update social_posts set asset_path = '{obj}' where id = '{reel}';")
        bell = sql(f"select count(*)::int n, max(title) t from notifications where subject_id = '{reel}' "
                   f"and user_id = '{KEITH}' and kind = 'reel_ready'")[0]
        check("_error" not in r and bell["n"] == 1 and bell["t"].startswith("Reel ready for YouTube Short: E2E v3 reel"),
              f"   Janelle attaches it -> Keith's bell: \"{bell['t']}\"")
        att = sql(f"select asset_attached_at is not null a from social_posts where id = '{reel}'")[0]["a"]
        check(att, "   asset_attached_at stamped by the trigger")
        r = as_user(KEITH, f"select public.social_make_youtube_short('{reel}');")
        tw = sql(f"""select t.id, t.platform, t.format, t.stage, t.asset_path, t.linked_post_id::text lp,
                       (select is_owner from profiles where id = t.owner_id) keith,
                       (t.scheduled_for - s.scheduled_for) = interval '1 day' plus1, s.linked_post_id = t.id back
                     from social_posts s join social_posts t on t.id = s.linked_post_id where s.id = '{reel}'""")
        if tw:
            made.append(tw[0]["id"])
        check(bool(tw) and tw[0]["platform"] == "youtube" and tw[0]["format"] == "short" and tw[0]["stage"] == "idea"
              and tw[0]["keith"] and tw[0]["plus1"] and tw[0]["back"] and tw[0]["lp"] == reel and tw[0]["asset_path"] == obj,
              "   Make YouTube Short -> twin youtube/short/idea, owner Keith, +1 day, same file, linked both ways")
        as_user(KEITH, f"select public.social_make_youtube_short('{reel}');")
        n_twins = sql(f"select count(*)::int n from social_posts where linked_post_id = '{reel}'")[0]["n"]
        check(n_twins == 1, "   pressing it again makes no second twin")
        seen = as_user(KEITH, f"select count(*)::int n from storage.objects where bucket_id = 'social-assets' and name = '{obj}';", commit=False)
        anon = sql(f"""begin; set local role anon;
select count(*)::int n from storage.objects where bucket_id = 'social-assets' and name = '{obj}';""")
        check(isinstance(seen, list) and seen and seen[0]["n"] == 1 and isinstance(anon, list) and anon and anon[0]["n"] == 0,
              "   storage RLS: Keith can read the file, anon cannot")
        st, body = storage("POST", f"object/sign/social-assets/{obj}", key, json.dumps({"expiresIn": 600}).encode(), "application/json")
        signed = json.loads(body).get("signedURL") if st == 200 else None
        got = urllib.request.urlopen(urllib.request.Request(f"https://{REF}.supabase.co/storage/v1{signed}", headers=UA)).read() if signed else b""
        check(got == payload, "   a signed URL downloads the same bytes")
        st, _ = storage("GET", f"object/public/social-assets/{obj}", key)
        check(st >= 400, f"   no public URL for it ({st})")

        # ---- 4. update_post_meta -----------------------------------------------------------
        r = tool("create_post_skeleton", {"title": f"E2E v3 move {STAMP} - delete me", "scheduled_at": "2027-06-02T18:00:00-04:00",
                                           "account": "come_with", "format": "community", "phase": "radio", "platform": "youtube"})
        mv = r.get("created", {}).get("id")
        made.append(mv)
        check(bool(mv) and r.get("owner") == "keith", "4. YouTube skeleton -> owner Keith (default)")
        r = tool("update_post_meta", {"id": mv, "scheduled_at": "2027-06-02T15:00:00-04:00"})
        row = sql(f"""select scheduled_for = '2027-06-02T19:00:00Z' moved,
            (select body from social_post_notes where post_id = '{mv}' order by created_at desc limit 1) note,
            (select detail from connector_log where post_id = '{mv}' and tool = 'update_post_meta' and ok order by id desc limit 1) log
            from social_posts where id = '{mv}'""")[0]
        check(not r["_isError"] and row["moved"], "   idea post moved 6 PM -> 3 PM")
        check(bool(row["note"]) and "6:00 PM -> " in row["note"] and "3:00 PM" in row["note"], f"   note: {row['note']}")
        check(bool(row["log"]) and '"from"' in row["log"] and '"to"' in row["log"], "   connector_log holds old -> new")
        as_user(KEITH, f"update social_posts set stage = 'approved' where id = '{mv}';")
        r = tool("update_post_meta", {"id": mv, "scheduled_at": "2027-06-03T15:00:00-04:00"})
        check(r["_isError"] and "keith_approved" in json.dumps(r), "   approved, no flag -> refused")
        r = tool("update_post_meta", {"id": mv, "scheduled_at": "2027-06-03T15:00:00-04:00", "keith_approved": True,
                                      "reason": "E2E: clashes with the Premiere"})
        b = sql(f"select count(*)::int n, max(title) t from notifications where subject_id = '{mv}' and user_id = '{KEITH}' and kind = 'claude_moved'")[0]
        st = sql(f"select stage, scheduled_for = '2027-06-03T19:00:00Z' moved from social_posts where id = '{mv}'")[0]
        check(not r["_isError"] and st["moved"] and st["stage"] == "approved" and b["n"] == 1,
              f"   approved + keith_approved + reason -> moved, stage kept, owner belled: \"{b['t']}\"")
        r = tool("update_post_meta", {"id": mv, "stage": "posted"})
        check(r.get("_isError") or "_error" in r, "   refused: changing stage")
        as_user(KEITH, f"update social_posts set stage = 'posted', posted_at = now() where id = '{mv}';")
        r = tool("update_post_meta", {"id": mv, "title": "nope", "keith_approved": True, "reason": "x"})
        check(r["_isError"] and "posted" in json.dumps(r), "   refused: a posted post, even with the flag")
        r = tool("delete_post", {"id": mv})
        check(r.get("_isError") or "_error" in r, "   refused: delete (no such tool)")
        st, _ = base.mcp("tools/list", url=f"{base.URL}/not-the-secret-not-the-secret-not-the-x")
        check(st == 404, "   bad secret -> 404")

        # ---- 5. owner filter ---------------------------------------------------------------
        r = tool("create_post_skeleton", {"title": f"E2E v3 martin {STAMP} - delete me", "scheduled_at": "2027-06-04T12:00:00-04:00",
                                           "account": "come_with", "format": "post", "phase": "general", "owner": "martin"})
        mt = r.get("created", {}).get("id")
        made.append(mt)
        lst = tool("list_posts", {"from": "2027-06-01", "to": "2027-06-05", "owner": "martin"})
        owners = {p["owner"] for p in lst.get("posts", [])}
        check(mt in [p["id"] for p in lst.get("posts", [])] and owners == {"martin"},
              f"5. owner filter M -> only Martin's posts ({lst.get('count')})")
        r = tool("create_post_skeleton", {"title": f"E2E v3 both {STAMP} - delete me", "scheduled_at": "2027-06-05T15:00:00-04:00",
                                           "account": "come_with", "format": "reel", "phase": "radio", "platform": "both"})
        bo = r.get("created", {}).get("id")
        made.append(bo)
        check(bool(bo) and r["created"]["owner"] == "keith" and r["created"]["co_owner"] == "janelle",
              "6. a 'both' item is ONE post: YouTube side Keith, Instagram side Janelle (289)")
        jl = tool("list_posts", {"from": "2027-06-05", "to": "2027-06-05", "owner": "janelle"})
        check(bo in [p["id"] for p in jl.get("posts", [])], "   owner filter J finds it by its co-owner")
        ytbad = sql("select count(*)::int n from social_posts where deleted_at is null and platform = 'youtube' "
                    "and owner_id is distinct from (select id from profiles where is_owner)")[0]["n"]
        check(ytbad == 0, "   every YouTube post is Keith's")
        allp = tool("list_posts", {"from": "2027-06-01", "to": "2027-06-05"})
        check({p["owner"] for p in allp.get("posts", []) if p["id"] in made} >= {"janelle", "keith", "martin"},
              "   unfiltered, the same window holds J, K and M posts")
    finally:
        ids = [x for x in made if x]
        if ids:
            q = ",".join(f"'{x}'" for x in ids)
            sql(f"update social_posts set linked_post_id = null where id in ({q}); delete from notifications where subject_id in ({q});"
                f" delete from social_posts where id in ({q});")
            left = sql(f"select count(*)::int n from social_posts where id in ({q})")
            print(f"\ncleanup: {len(ids)} test posts deleted ({'ok' if left and left[0]['n'] == 0 else 'CHECK MANUALLY ' + q})")
        if obj and key:
            st, _ = storage("DELETE", f"object/social-assets/{obj}", key)
            print(f"cleanup: storage object removed ({st})")
    print("\nALL PASS" if not base.fails else f"\n{base.fails} FAILED")
    sys.exit(1 if base.fails else 0)


if __name__ == "__main__":
    main()
