# Block Planner: connecting Google Calendar (one-time)

**Keith's choice (2026-12-04): share the four calendars with a service account.**

The planner is live without this step. You can plan, assign, reorder and complete
tasks, but it can't **read** your blocks or **write** the checklists until Google is
connected. Until then, sync reports "Google Calendar not connected" and every block
write is stored as *pending*. The first sync after you connect catches all of them up.

## About the key: it is set ONCE

Sharing the calendars still needs one key: it is how the planner proves to Google
that it is the account you shared with. A **service-account key has no expiry
date.** It works until someone deletes it, unlike an OAuth login, which Google cuts
off after 7 days for an unpublished app. You set it once, and only rotate it if it
leaks.

One thing to check: some Google Cloud organisations enforce a key-expiry policy
(`iam.serviceAccountKeyExpiryHours`). If step 2 shows an expiry date on the key,
remove that policy for this project, or create the project with no organisation.

## Steps (about 10 minutes)

1. **console.cloud.google.com** → create a project (e.g. `comewith-planner`) →
   *APIs & Services* → *Enable APIs* → **Google Calendar API** → Enable.
2. *IAM & Admin* → *Service accounts* → **Create service account**
   (`block-planner`, no roles needed). Copy its email
   (`block-planner@<project>.iam.gserviceaccount.com`). → *Keys* → *Add key* →
   *Create new key* → **JSON** → download.
   - If key creation is blocked ("iam.disableServiceAccountKeyCreation"), turn
     that org policy off for this project, or use a project with no organisation.
3. **Google Calendar (web)** → for each calendar: *Settings and sharing* →
   *Share with specific people* → add the service account's email →
   **Make changes to events**:
   - Come With
   - Dance Infusion
   - Consulting
   - berky@comewith.org (your own calendar: *Settings* → your name under
     "Settings for my calendars")
   If Google offers only "See only free/busy" for your own calendar, Workspace is
   limiting outside sharing: admin.google.com → *Apps* → *Google Workspace* →
   *Calendar* → *Sharing settings* → *External sharing options for primary
   calendars* → "Share all information, and allow outsiders to change calendars".
4. In a **separate terminal** (never paste the key into a chat):
   ```
   python scripts/set_google_sa_secret.py C:\Users\Admin\Downloads\your-key.json
   ```
5. Delete the downloaded key file.
6. Open the planner (**🧱 Plan ↗** in the dashboard header). It syncs on open.

## Alternative: domain-wide delegation (instead of step 3)

admin.google.com → *Security* → *Access and data control* → *API controls* →
*Manage Domain Wide Delegation* → *Add new*: Client ID = the service account's
**Unique ID**, scope `https://www.googleapis.com/auth/calendar.events`. Then run
step 4 with `--subject berky@comewith.org`. Same key, no per-calendar sharing.

## Why a service account (and not the Apps Script)

- **Server-side only.** The key is a Supabase secret, like every other
  integration here. The browser never holds a Google credential.
- **No expiry** (see above).
- **The Apps Script route was rejected.** That deployment (`AKfycbzPg…`) is not in
  this repo, so its code lives outside git. Proxying through it would mean a public
  web-app URL that can write your calendars, guarded only by a shared secret.

## What the planner may do in Google (enforced in code and tested)

- It reads and writes **only** those four calendars. Anything else is refused
  before a request is made. The allowlist is in
  `supabase/functions/block-planner/core.ts`, with a foreign key in migration 258
  as a second lock.
- It writes **only the description** of **one instance** of a block: never the
  series, never times, never reminders. The request is sent with
  `sendUpdates=none`, so nobody gets an email.
- The `planner_key:` line is preserved on every write.
- Removing the last task from a block puts its description back exactly as you
  wrote it.

## Checking it worked

- The sync dot in the planner turns green ("synced …").
- `select last_sync_status, last_sync_detail from planner_state;` reads `ok`,
  with per-calendar counts.
- Add a task to a block, then open that event in Google Calendar: its description
  starts with `☐ <task> — CW`.
