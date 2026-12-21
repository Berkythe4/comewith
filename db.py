"""Run SQL against the Supabase project via the Management API.

Reads credentials from environment variables (never written to disk):
  SBP_PAT  - Supabase Personal Access Token (sbp_...)
  SBP_REF  - Project ref (the subdomain piece of the dashboard URL)

Usage:
  python db.py "select 1 as one;"                       (inline SQL)
  python db.py supabase/migrations/013_grants.sql       (SQL file)
  python db.py -                                        (SQL from stdin)

Prints the API response as indented JSON to stdout.
Prints a one-line "project= source=" banner to stderr so you can confirm
which Supabase project the query hit.

Exits nonzero on HTTP/network error and prints the response body to stderr.
Uses only the Python stdlib so no pip install is required.
"""

import json
import os
import sys
import urllib.error
import urllib.request
from pathlib import Path


def load_dotenv():
    """Read .env in the script directory and populate os.environ for any
    keys not already set. Tolerates a missing file. Lines starting with #
    and blank lines are skipped. Values may be wrapped in single or double
    quotes; quotes are stripped."""
    env_path = Path(__file__).parent / ".env"
    if not env_path.exists():
        return
    for raw in env_path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


load_dotenv()

def normalize_ref(raw):
    """Accept the bare ref, the project URL, or the dashboard URL and return
    just the short ref the Management API expects."""
    if not raw:
        return raw
    s = raw.strip().rstrip("/")
    s = s.replace("https://", "").replace("http://", "")
    if ".supabase.co" in s:
        s = s.split(".supabase.co")[0]
    elif "supabase.com/dashboard/project/" in s:
        s = s.split("supabase.com/dashboard/project/")[1].split("/")[0]
    return s


PAT = os.environ.get("SBP_PAT")
REF = normalize_ref(os.environ.get("SBP_REF"))

if not PAT or not REF:
    print(
        "ERROR: Set SBP_PAT and SBP_REF environment variables before running.\n"
        "  PowerShell:  $env:SBP_PAT='sbp_xxx'; $env:SBP_REF='your-project-ref'\n"
        "  cmd:         set SBP_PAT=sbp_xxx && set SBP_REF=your-project-ref",
        file=sys.stderr,
    )
    sys.exit(1)

if len(sys.argv) < 2:
    print(
        "Usage: python db.py <SQL string | path/to/file.sql | ->",
        file=sys.stderr,
    )
    sys.exit(1)

arg = sys.argv[1]

if arg == "-":
    sql = sys.stdin.read()
    source = "<stdin>"
else:
    path = Path(arg)
    if path.exists() and path.is_file():
        sql = path.read_text(encoding="utf-8")
        source = str(path)
    else:
        sql = arg
        source = "<inline>"

URL = f"https://api.supabase.com/v1/projects/{REF}/database/query"
HEADERS = {
    "Authorization": f"Bearer {PAT}",
    "Content-Type": "application/json",
    # Cloudflare in front of the Management API rejects urllib's default UA
    "User-Agent": "comewith-db.py/1.0 (+https://comewith.org)",
}

print(f"[db.py] project={REF} source={source}", file=sys.stderr)


# ---------------------------------------------------------------------------
# Refuse a migration whose NUMBER is already recorded under a DIFFERENT file,
# BEFORE running it. The record is keyed on the number, so the old upsert let a
# second file silently overwrite the first one's row - twice now (LEARNINGS §160:
# 288 and 289 on 2026-12-21, both machines' work applied, one row each left).
# Re-applying the SAME file still works. A dry run is never blocked.
# Override (you renumbered nothing and mean it): DB_ALLOW_NUMBER_REUSE=1.
# ---------------------------------------------------------------------------
def _number_taken(sql_text, src):
    import re as _re
    name = Path(src).name
    m = _re.match(r"^(\d{3,})_.+\.sql$", name)
    if not m or _re.search(r"(?mi)^\s*rollback\s*;", sql_text):
        return None
    version = m.group(1).lstrip("0") or "0"
    q = ("select filename from public.applied_migrations where version = '"
         + version + "' and to_regclass('public.applied_migrations') is not null")
    r = urllib.request.Request(URL, data=json.dumps({"query": q}).encode("utf-8"),
                               headers=HEADERS, method="POST")
    try:
        with urllib.request.urlopen(r, timeout=60) as resp:
            rows = json.loads(resp.read().decode("utf-8") or "[]")
    except Exception:
        return None                              # can't check: don't block on bookkeeping
    if rows and rows[0].get("filename") not in (None, name):
        return version, rows[0]["filename"]
    return None


if source not in ("<inline>", "<stdin>") and not os.environ.get("DB_ALLOW_NUMBER_REUSE"):
    taken = _number_taken(sql, source)
    if taken:
        print(f"[db.py] REFUSED: migration number {taken[0]} is already applied as {taken[1]}.\n"
              f"        Another machine took this number. git fetch, renumber {Path(source).name} to the\n"
              f"        next free one, and dry-run again. Nothing was run.", file=sys.stderr)
        sys.exit(2)

body = json.dumps({"query": sql}).encode("utf-8")
req = urllib.request.Request(URL, data=body, headers=HEADERS, method="POST")

try:
    with urllib.request.urlopen(req, timeout=180) as resp:
        raw = resp.read().decode("utf-8")
        result = json.loads(raw) if raw else None
except urllib.error.HTTPError as e:
    err_body = e.read().decode("utf-8", errors="replace")
    print(f"FAIL on {source}", file=sys.stderr)
    print(f"HTTP {e.code} {e.reason}", file=sys.stderr)
    print(f"Body: {err_body}", file=sys.stderr)
    sys.exit(1)
except urllib.error.URLError as e:
    print(f"FAIL on {source}: network error: {e.reason}", file=sys.stderr)
    sys.exit(1)

print(json.dumps(result, indent=2, default=str))


# ---------------------------------------------------------------------------
# Record the migration, so prod knows what has been run.
#
# Only for a real migration FILE, and only when it actually committed. A dry run
# (commit swapped for rollback) threw its work away and must not be recorded, or
# the table starts lying in the most dangerous direction — claiming applied when
# nothing landed.
# ---------------------------------------------------------------------------
def _record_migration(sql_text, src):
    import hashlib
    import re as _re

    name = Path(src).name
    m = _re.match(r"^(\d{3,})_.+\.sql$", name)
    if not m:
        return                                  # ad-hoc SQL, nothing to record
    if _re.search(r"(?mi)^\s*rollback\s*;", sql_text):
        print(f"[db.py] dry run detected - NOT recording {name}", file=sys.stderr)
        return

    version = m.group(1).lstrip("0") or "0"
    digest = hashlib.sha256(sql_text.encode("utf-8")).hexdigest()
    who = os.environ.get("COMPUTERNAME") or os.environ.get("HOSTNAME") or "unknown"

    def lit(v):
        return "null" if v is None else "'" + str(v).replace("'", "''") + "'"

    # Self-bootstrapping: creating the table here means the recorder works no
    # matter which order 148 and any other migration are applied in.
    rec = f"""
      create table if not exists public.applied_migrations (
        version text primary key, filename text not null, sha256 text,
        applied_at timestamptz not null default now(), applied_by text, note text);
      insert into public.applied_migrations (version, filename, sha256, applied_by)
      values ({lit(version)}, {lit(name)}, {lit(digest)}, {lit(who)})
      on conflict (version) do update
        set filename = excluded.filename, sha256 = excluded.sha256,
            applied_at = now(), applied_by = excluded.applied_by;
    """
    body2 = json.dumps({"query": rec}).encode("utf-8")
    req2 = urllib.request.Request(URL, data=body2, headers=HEADERS, method="POST")
    try:
        with urllib.request.urlopen(req2, timeout=60):
            print(f"[db.py] recorded migration {version} ({name})", file=sys.stderr)
    except Exception as exc:                     # never fail the apply over bookkeeping
        print(f"[db.py] WARNING: applied {name} but could not record it: {exc}",
              file=sys.stderr)


if source not in ("<inline>", "<stdin>"):
    _record_migration(sql, source)
