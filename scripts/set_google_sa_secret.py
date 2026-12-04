"""Store the Block Planner's Google service-account key as a Supabase secret.

Run it YOURSELF in a separate terminal (never paste the key into a chat):

  python scripts/set_google_sa_secret.py C:\\path\\to\\key.json --subject berky@comewith.org

  --subject   turns on domain-wide delegation (the service account acts as that
              user and sees their calendars with no per-calendar sharing).
              Leave it off if you shared the four calendars with the service
              account instead.

Sets GOOGLE_SA_JSON (base64 of the key file) and, if given, GOOGLE_SA_SUBJECT on
the prod project via the Management API (SBP_PAT from .env). Prints only the
service account's email and the secret NAMES - never the key. Supabase secrets
are write-only: what you read back later is a digest, not the value (§52).
Delete the downloaded key file afterwards.
"""
import base64
import json
import sys
import urllib.error
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REF = "yaytdosxfhcqatmhctzk"


def pat():
    for raw in (ROOT / ".env").read_text(encoding="utf-8").splitlines():
        if raw.strip().startswith("SBP_PAT="):
            return raw.split("=", 1)[1].strip().strip('"').strip("'")
    sys.exit("SBP_PAT not in .env")


def main():
    args = [a for a in sys.argv[1:]]
    if not args or args[0].startswith("-"):
        sys.exit(__doc__)
    key_path = Path(args[0])
    subject = None
    if "--subject" in args:
        subject = args[args.index("--subject") + 1]
    raw = key_path.read_text(encoding="utf-8")
    try:
        k = json.loads(raw)
    except ValueError:
        sys.exit("That file is not JSON - download the key as JSON from the service account's Keys tab.")
    if k.get("type") != "service_account" or not k.get("client_email") or "PRIVATE KEY" not in k.get("private_key", ""):
        sys.exit("That JSON is not a service-account key (needs type=service_account, client_email, private_key).")
    secrets = [{"name": "GOOGLE_SA_JSON", "value": base64.b64encode(raw.encode("utf-8")).decode("ascii")}]
    if subject:
        secrets.append({"name": "GOOGLE_SA_SUBJECT", "value": subject})
    req = urllib.request.Request(
        f"https://api.supabase.com/v1/projects/{REF}/secrets",
        data=json.dumps(secrets).encode("utf-8"),
        headers={"Authorization": f"Bearer {pat()}", "Content-Type": "application/json", "User-Agent": "comewith-planner-setup/1.0"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            status = r.status
    except urllib.error.HTTPError as e:
        sys.exit(f"Supabase refused: HTTP {e.code} {e.read().decode('utf-8', 'replace')[:300]}")
    print(f"OK ({status}) - set {', '.join(s['name'] for s in secrets)} for {k['client_email']}")
    print("Next: open the Block Planner (it syncs on open) or wait for the 15-minute cron.")
    print(f"Then delete {key_path}.")


if __name__ == "__main__":
    main()
