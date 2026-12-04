# Block Planner: connecting Google Calendar (one-time, ~15 min)

**Keith's choice (2026-12-04): service account + domain-wide delegation.** It is set
once, and the key never expires. A step-by-step page with copy buttons and tick boxes
was published as a private artifact: "Connect Google to the Block Planner". This file
is the same guide.

Until this is done the planner still works. Sync says "Google not connected", and
block writes are stored as pending and sent on the first sync after.

## A. Create the planner's Google account (console.cloud.google.com, as berky@comewith.org)

1. Open console.cloud.google.com. The avatar at top right must be berky@comewith.org.
   Accept the terms if asked.
2. Project picker (top bar, right of the logo) → **New project** → name `comewith-planner`,
   Organization `comewith.org` → **Create** → bell icon → **Select project**.
3. Open https://console.cloud.google.com/apis/library/calendar-json.googleapis.com, with
   `comewith-planner` in the top bar → **Enable**. The button turns into **Manage**.
4. https://console.cloud.google.com/iam-admin/serviceaccounts → **+ Create service
   account** → name `block-planner` → **Create and continue** → no roles → **Continue**
   → **Done**.
5. Click `block-planner@comewith-planner.iam.gserviceaccount.com` → **Details** tab →
   copy the **Unique ID** (about 21 digits) into Notepad.
6. **Keys** tab → **Add key** → **Create new key** → **JSON** → **Create**. The file
   `comewith-planner-xxxxxxxxxxxx.json` downloads. Treat it like a password.
   - *"Service account key creation is disabled":* in the project picker choose the
     **comewith.org** organization → IAM → **Grant access** → berky@comewith.org, role
     **Organization Policy Administrator** → Save. Switch back to `comewith-planner`.
     Then Organization policies → **Disable service account key creation** (do both
     if two appear) → Manage policy → Override parent's policy → Add a rule →
     Enforcement **Off** → Set policy. Repeat step 6.
7. On the Keys tab, the key's expiry must read **Dec 31, 9999** or be blank. If it shows
   a real date, override **Service account key expiry duration in hours** the same way,
   delete the key and make a new one.

## B. Let it act as you (admin.google.com, needs super admin)

8. https://admin.google.com/ac/owl/domainwidedelegation. Or the long way: **Security** →
   **Access and data control** → **API controls** → **Manage Domain Wide Delegation**.
   No Security menu means your login isn't a super admin.
9. **Add new**: Client ID = the Unique ID from step 5. OAuth scopes =
   `https://www.googleapis.com/auth/calendar.events` → **Authorize**. Usually live in
   minutes (Google says up to 24 hours).

## C. Hand the key to Come With (a NEW PowerShell window, not Claude Code)

10. `cd C:\Users\Admin\Documents\Comewith`
11. `python scripts\set_google_sa_secret.py "C:\Users\Admin\Downloads\comewith-planner-XXXXXXXXXXXX.json" --subject berky@comewith.org`
    (type the start of the file name and press Tab). Success prints
    `OK (…) - set GOOGLE_SA_JSON, GOOGLE_SA_SUBJECT for block-planner@…`.
12. Delete the key file and empty the Recycle Bin.

## D. Check it works

13. Dashboard → **🧱 Plan ↗**. The dot turns green ("synced …") and your blocks fill the week.
14. Add a task to a block. That event's description in Google Calendar now starts with
    `☐ Task — CW`. Removing the task restores the original description exactly.

## If it doesn't go green

| Planner says | Means | Fix |
|---|---|---|
| Google not connected | key never arrived | rerun step 11 and read its message |
| `unauthorized_client` | delegation not active | wait 15 min; check step 9 used the Unique ID (digits) and the exact scope |
| `invalid_grant` | wrong "act as" address | rerun step 11 with `--subject berky@comewith.org` |
| `accessNotConfigured` | Calendar API off | step 3 with `comewith-planner` selected |
| `404` on one calendar | your login can't see it | open it in Google Calendar as berky@comewith.org |

Or ask Claude to "check the planner sync". It reads `planner_state.last_sync_detail`.

## Alternative: sharing instead of delegation

Skip Part B. Share each of the four calendars with
`block-planner@comewith-planner.iam.gserviceaccount.com` ("Make changes to events"), and
run step 11 **without** `--subject`. Workspace may only allow free/busy sharing of the
primary calendar outside the domain, which is why delegation is the recommended path.

## Why a service account

The key lives server-side as a Supabase secret and never expires (OAuth logins for
unpublished apps die after 7 days). The Apps Script deployment `AKfycbzPg…` is not in
this repo, and proxying through it would mean a public URL that can write your
calendars.

## What the planner may do in Google (enforced in code and tested)

- Read and write only Come With, Dance Infusion, Consulting and berky@comewith.org.
  Anything else is refused before Google is asked (`core.ts` allowlist plus an FK in 258).
- Write only the description of one instance: never the series, times or reminders,
  and with `sendUpdates=none`. The `planner_key:` line is always preserved.
