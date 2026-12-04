"""Give the Block Planner its Google sign-in app (OAuth client) - no key file.

Run it YOURSELF in a separate PowerShell window (never paste the secret into a chat):

  python scripts\\set_google_oauth_client.py "C:\\Users\\Admin\\Downloads\\client_secret_....json"
      reads the JSON that Google's "Download JSON" button gives you, or

  python scripts\\set_google_oauth_client.py
      asks for the Client ID, then the Client secret (typing is hidden).

Sets GOOGLE_OAUTH_CLIENT_ID and GOOGLE_OAUTH_CLIENT_SECRET on the prod project via
the Management API (SBP_PAT from .env). Prints the client ID only - never the
secret. Then open the planner and press "Connect Google".
"""
import getpass
import json
import sys
import urllib.error
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REF = "yaytdosxfhcqatmhctzk"
REDIRECT = "https://yaytdosxfhcqatmhctzk.supabase.co/functions/v1/block-planner-oauth"


def pat():
    for raw in (ROOT / ".env").read_text(encoding="utf-8").splitlines():
        if raw.strip().startswith("SBP_PAT="):
            return raw.split("=", 1)[1].strip().strip('"').strip("'")
    sys.exit("SBP_PAT not in .env")


def main():
    if len(sys.argv) > 1 and not sys.argv[1].startswith("-"):
        try:
            j = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
        except (OSError, ValueError) as e:
            sys.exit(f"Could not read that file as JSON: {e}")
        c = j.get("web") or j.get("installed") or {}
        if "installed" in j:
            sys.exit("That client is a Desktop app. Create a 'Web application' client instead (guide part C).")
        cid, secret = c.get("client_id"), c.get("client_secret")
        uris = c.get("redirect_uris") or []
        if uris and REDIRECT not in uris:
            print(f"WARNING: the client's redirect URIs do not include\n  {REDIRECT}\n"
                  "Google will refuse the sign-in until you add it (guide part C).")
    else:
        cid = input("Client ID: ").strip()
        secret = getpass.getpass("Client secret (hidden): ").strip()
    if not cid or not cid.endswith(".apps.googleusercontent.com"):
        sys.exit("That is not a Google OAuth client ID (it ends in .apps.googleusercontent.com).")
    if not secret:
        sys.exit("No client secret given.")
    body = json.dumps([
        {"name": "GOOGLE_OAUTH_CLIENT_ID", "value": cid},
        {"name": "GOOGLE_OAUTH_CLIENT_SECRET", "value": secret},
    ]).encode("utf-8")
    req = urllib.request.Request(
        f"https://api.supabase.com/v1/projects/{REF}/secrets", data=body, method="POST",
        headers={"Authorization": f"Bearer {pat()}", "Content-Type": "application/json", "User-Agent": "comewith-planner-setup/1.0"},
    )
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            status = r.status
    except urllib.error.HTTPError as e:
        sys.exit(f"Supabase refused: HTTP {e.code} {e.read().decode('utf-8', 'replace')[:300]}")
    print(f"OK ({status}) - the planner's Google sign-in app is set (client {cid[:12]}...).")
    print("Next: open the planner (dashboard -> Plan) and press Connect Google.")


if __name__ == "__main__":
    main()
