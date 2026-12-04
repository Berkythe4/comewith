# Block Planner: connecting Google Calendar (sign in once, no key file)

**Route chosen 2026-12-04: an Internal OAuth app plus one "Connect Google" click (260).**
The service-account route was dropped. comewith.org's Google Cloud org enforces
`iam.disableServiceAccountKeyCreation` (Secure by Default), and turning it off did not
take. Click-by-click guide with copy buttons: artifact "Connect Google to the Block
Planner" (https://claude.ai/artifact/V2NQgo1wGmhRBHB57iuJ68, private). This file is
the same guide.

Already done: project `comewith-planner`, with the Google Calendar API enabled.

## B. Sign-in screen (console.cloud.google.com, project comewith-planner)

1. https://console.cloud.google.com/auth/overview?project=comewith-planner → **Get started**.
   App name `Come With Block Planner`, support email berky@comewith.org → Next.
2. Audience **Internal** → Next. Contact email berky@comewith.org → Next. Agree →
   Continue → Create.
3. https://console.cloud.google.com/auth/scopes?project=comewith-planner → **Add or remove
   scopes**. Tick `openid`, `.../auth/userinfo.email` and `.../auth/calendar.events`
   (exactly that one, not `.readonly`) → Update → Save.

## C. Sign-in app (OAuth client)

4. https://console.cloud.google.com/auth/clients?project=comewith-planner → **+ Create
   client** → **Web application**, name `Block Planner`.
5. Authorized redirect URIs → **+ Add URI** →
   `https://yaytdosxfhcqatmhctzk.supabase.co/functions/v1/block-planner-oauth` → **Create**.
6. In the "OAuth client created" box, click **Download JSON** before closing it. The
   secret is shown only once. If you closed it, use **+ Add secret** on the client.
7. In a NEW PowerShell window:
   ```
   cd C:\Users\Admin\Documents\Comewith
   python scripts\set_google_oauth_client.py "C:\Users\Admin\Downloads\client_secret_XXXX.apps.googleusercontent.com.json"
   ```
   Or run it with no file, and it asks for the Client ID and the (hidden) secret.
   Success prints `OK (…) - the planner's Google sign-in app is set`.
8. Delete the client_secret file.

## D. Connect

9. Dashboard → **🧱 Plan ↗** → banner **Connect Google**.
10. Choose berky@comewith.org → **Continue/Allow**. Back in the planner you'll see "Google
    connected as berky@comewith.org", the dot turns green, and blocks fill the week.
11. Add a task to a block. The event's description in Google Calendar now starts with
    `☐ Task — CW`.

## Troubleshooting

| You see | Fix |
|---|---|
| `Error 400: redirect_uri_mismatch` | step 5's URI must match exactly (no trailing slash) |
| `Error 403: org_internal` or "You signed in as …" | choose berky@comewith.org |
| Banner says "Finish part C" | step 7 didn't print OK; rerun it, then reload the planner |
| "That client is a Desktop app" | recreate the client as Web application |
| Later: "Google sign-in was revoked" | press Connect Google in the planner banner |

## How it works (for the next session)

- `block-planner-oauth` (verify_jwt **false**: Google's redirect carries no Supabase
  token, so POST actions check the owner's JWT themselves). `start` stores state plus a
  PKCE verifier in `planner_oauth_states` (10 min, single use) and returns Google's URL.
  The GET callback exchanges the code. It refuses any account but the owner's
  `profiles.email`, then stores the refresh token in **vault** via
  `planner_set_google_token()`, which only service_role may call.
- `block-planner` reads the token per request (`planner_google_refresh_token()`) and
  refreshes access tokens (`google.ts` mode `oauth`). If a service-account key
  (`GOOGLE_SA_JSON`) is ever set, it wins.
- An Internal app's refresh token is not subject to the 7-day testing expiry, and the
  15-minute cron keeps it in use. `invalid_grant` means the access was revoked: the
  sync reports it, and the banner offers Connect Google.
- The allowlist and write rules are unchanged: 4 calendars only, description only, one
  instance, no reminders, `sendUpdates=none` (LEARNINGS §132).
