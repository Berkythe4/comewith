---
name: project_social_calendar_v3
description: "Social Calendar v3 shipped 2026-12-21 (288, social-mcp v9) - platform, K/J/M owner badges, reel->YouTube Short hand-off, Claude update_post_meta"
metadata:
  node_type: memory
  type: project
  originSessionId: 1ef8cb79-9597-4c1b-95df-ff1f2cfb4384
  modified: 2026-12-21T20:32:29.896Z
---

Shipped and live 2026-12-21 (migration 288, social-mcp v9, commit 8624c71). Builds on [[project_social_calendar_v2_connector]].

- `social_posts.platform` instagram/youtube/both; formats short/video/community added. Backfill by title (Premiere teaser -> both/Keith; Short -> youtube/short/Keith; YouTube poll / "(YouTube Posts tab)" -> youtube/community/Keith; else instagram, Janelle only where unowned). Backup in `backup.social_posts_288`.
- Owner badges K (Keith = profiles.is_owner) / J / M; Martin selectable. Default owner by platform.
- Reel hand-off: asset on an IG reel -> Keith's bell by TRIGGER; "Make YouTube Short" = `social_make_youtube_short()` RPC. Private bucket `social-assets`, 50 MB cap = the project's GLOBAL Free-plan cap; bigger reels as a Drive link.
- Connector `update_post_meta`: never posted; approved/scheduled need keith_approved + reason, bells owner. Claude sets keith_approved only when Keith agreed that exact move in chat.

- 289 (same day, Keith): YouTube is Keith's (all YT posts); a 'both' item = ONE entry with two owners (owner = YouTube/SC side Keith, co_owner_id = IG side Janelle). Episode drop is one item: social_release_card() folds Go live into the planned 'CWR EpN release'. Open question to Keith: merge same-day recaps into one item.
- 12-21 later: new episode = checklist of 5 posts (raSocialPlan; release = Thu 3 PM Premiere [both], 3 Shorts [Keith], ONE shared Tuesday recap [both]); no per-episode poll/teaser (291, no capacity). Janelle listed first everywhere. One evergreen pinned YouTube poll item (12-23, question not chosen; options in its brief). First live fold-in: Ep11 Go live 12-24.
- 294: each episode video (release + Shorts) has a pinned-comment-to-poll step in its brief (RADIO_PIN_STEP). Claude Desktop handoff = DEV_DOCS/social_calendar_claude_desktop_brief.md.

**Why:** Keith uploads every IG reel as a YouTube Short and wanted Claude to make schedule fixes he approves in chat.
**How to apply:** live tests `scripts/e2e_social_v3.py` + `scripts/e2e_social_mcp.py`. Past 📻 SHOW n cards were retagged youtube/video/Keith in 289.
