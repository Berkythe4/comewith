# Block Planner: connecting Google Calendar (one-time)

The planner is live without this step. You can plan, assign, reorder and complete
tasks. But it can't **read** your blocks or **write** the checklists until Google is
connected. Until then, sync reports "Google Calendar not connected" and every block
write is stored as *pending*. The first sync after you connect catches all of them up.

## Why a service account (and not the Apps Script)

- **Server-side only.** The key lives as a Supabase secret, like every other
  integration here. The browser never holds a Google credential.
- **No expiry.** An OAuth refresh token for an app in "testing" mode dies after
  7 days. A service account key does not.
- **The Apps Script route was rejected.** That deployment
  (`AKfycbzPg…`) is not in this repo, so its code lives outside git. Proxying
  through it would mean a public web-app URL that can write your calendars,
  guarded only by a shared secret, plus Apps Script quotas.

## Option A (recommended): domain-wide delegation

comewith.org is a Google Workspace domain. Delegation lets the service account act
as `berky@comewith.org` and see exactly the calendars you see, so nothing has to be
shared calendar by calendar. Workspace policy often limits sharing your **primary**
calendar outside the domain to free/busy, which would block Option B for the Keith
calendar.

1. **console.cloud.google.com** → create a project (e.g. `comewith-planner`) →
   *APIs & Services* → *Enable APIs* → **Google Calendar API** → Enable.
2. *IAM & Admin* → *Service accounts* → **Create service account**
   (`block-planner`, no roles needed) → open it → note its **Unique ID**
   (a long number) → *Keys* → *Add key* → *Create new key* → **JSON** → download.
   - If key creation is blocked ("iam.disableServiceAccountKeyCreation"), turn
     that org policy off for this project, or use a project outside the org.
3. **admin.google.com** → *Security* → *Access and data control* → *API controls*
   → **Manage Domain Wide Delegation** → *Add new*:
   - Client ID: the service account's **Unique ID**
   - OAuth scopes: `https://www.googleapis.com/auth/calendar.events`
4. In a **separate terminal** (never paste the key into a chat):
   ```
   python scripts/set_google_sa_secret.py C:\path\to\key.json --subject berky@comewith.org
   ```
5. Delete the downloaded key file.
6. Open the planner (**🧱 Plan ↗** in the dashboard header). It syncs on open.

## Option B: share the calendars with the service account

Do steps 1–2 above, then in Google Calendar (web) → each calendar's *Settings and
sharing* → *Share with specific people* → add the service account's email
(`block-planner@<project>.iam.gserviceaccount.com`) with **Make changes to events**:

- Come With
- Dance Infusion
- Consulting
- berky@comewith.org (your own calendar)

Then run step 4 **without** `--subject`, and do steps 5–6.

## What the planner may do in Google (enforced in code and tested)

- It reads and writes **only** those four calendars. Anything else is refused
  before a request is made. The allowlist is in
  `supabase/functions/block-planner/core.ts`, with a foreign key in migration 258
  as a second lock.
- It writes **only the description** of **one instance** of a block: never the
  series, never times, never reminders. The request is sent with
  `sendUpdates=none`, so nobody gets an email.
- The `planner_key:` line is preserved on every write. A write that would drop
  it is refused.
- Removing the last task from a block puts its description back exactly as you
  wrote it.

## Checking it worked

- The sync dot in the planner turns green ("synced …").
- `select last_sync_status, last_sync_detail from planner_state;` reads `ok`,
  with per-calendar counts.
- Add a task to a block, then open that event in Google Calendar: its description
  starts with `☐ <task> — CW`.
