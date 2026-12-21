# Come With Social Calendar: brief for Claude (desktop / claude.ai)

Paste this into a Claude Desktop project or chat that uses the **Social Calendar** connector.
State as of 2026-12-21.

## Who owns what
- **YouTube is Keith's.** Every YouTube post (Premieres, Shorts, Posts-tab posts) is owned by Keith.
- **Instagram is Janelle's** by default. Martin can also own posts.
- **One item, two platforms, two owners.** When the same thing goes out on YouTube and Instagram the
  same day, it is ONE calendar item with platform `both`: owner = the YouTube / SoundCloud side (Keith),
  co-owner = the Instagram side (Janelle). The calendar shows it as **◎J ▶K**.
- **Janelle is always listed first** (she delivers content first): in badges, owner lists and replies.
- Keep the number of calendar items as small as possible. The team doesn't have capacity for extra posts.

## An episode of Come With Radio = 5 posts
| When | Post | Platform | Owners |
|---|---|---|---|
| Thu, 3 PM (drop day) | **release** = the YouTube Premiere + SoundCloud + the IG release post | both | Janelle (IG) + Keith (YT) |
| Fri, Sat, Sun | **Short 1/3, 2/3, 3/3** from the episode | youtube | Keith |
| Tue after | **recap** = IG carousel + YouTube Posts-tab recap | both | Janelle (IG) + Keith (YT) |

- **No per-episode poll and no Premiere teaser.** The Premiere *is* the release. Don't suggest adding them back.
- **One evergreen pinned poll** on the YouTube Posts tab serves every episode: the calendar item is
  "CWR pinned poll (YouTube Posts tab, all episodes)" (Wed 12-23, idea, Keith). **Its question is not
  chosen yet.** Four options are in its brief; Keith picks. Keep any suggestion timeless (no dates, no DJ names).
- **Every episode video on YouTube (the release and each Short) gets a pinned comment** linking to that
  poll: `🗳 Vote in our poll → <link>`. This is a step written in each post's brief, not a separate calendar item.
- When an episode goes live, the site attaches the live link and a note to the planned "CWR EpN release"
  item. It does not create a second item. First real run: **Ep11 (KRNeY), Thu 12-24**.
- Titles follow `CWR Ep<N> <step> (<DJ>)`, e.g. `CWR Ep12 Short 2/3 (Berky)`.

## What Claude may and may not do through the connector
- **Tools:** list_posts, get_results, create_post_skeleton, update_post_draft, add_note, log_results,
  update_post_meta. There is **no delete**.
- **Drafts:** Claude writes its draft caption only (`claude_caption`), only at stage idea / drafted.
  It never writes the **final caption**; a person presses "Use this".
- **update_post_meta:** changes title, date/time, platform, format, owner or co-owner only.
  - It never changes stage, account, captions or results, and never edits a posted post.
  - For a post at approved or scheduled, it needs `keith_approved: true` plus a reason. Set that ONLY
    after Keith has agreed that exact move in this chat. Both owners get a bell; a note is added.
- **create_post_skeleton:** creates ideas. The owner defaults by platform (YouTube → Keith,
  Instagram → Janelle, both → Keith + co-owner Janelle). Prefer one `both` item over two posts.
- **log_results:** only at stage posted, and only views, likes, comments, shares and saves.
- **Reels:** when Janelle attaches a reel file or Drive link to an Instagram reel, Keith gets a bell. The
  dashboard's "Make YouTube Short" button creates the linked YouTube Short. Files are capped at 50 MB, so
  bigger reels go as a Drive link.

## Open items
1. Keith: pick the pinned poll's question, post it, and check that YouTube Studio offers **Pin** on it.
2. Keith: after Ep11 goes live on 12-24, check that the release item got the link and note with no extra item.
3. Keith: re-open the connector's settings in claude.ai once so Claude sees `update_post_meta` and the owner fields.
