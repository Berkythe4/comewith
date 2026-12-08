# Block Planner

A pop-out (`/planner`, `planner.html`) where Keith drops tasks into his recurring
Google Calendar time blocks. Built 2026-12-04, migration 258.

| Piece | Where |
|---|---|
| Page | `planner.html` + rules in `assets/planner-core.js` |
| Server | `supabase/functions/block-planner/` (`index.ts` HTTP, `engine.ts` sync + write-back, `google.ts`, `adapters.ts`, `core.ts`) |
| Schema | `258_block_planner.sql`: `planner_calendars`, `planner_blocks`, `planner_block_tasks`, `planner_state`, cron `planner-sync` (*/15) |
| Website calendar | dashboard Calendar → **🧱 Blocks** layer (reads `planner_blocks`, owner-only) |
| Opener button | dashboard header **🧱 Plan ↗**; anywhere else: `assets/planner-button.js` |
| Google setup | [GOOGLE_SETUP.md](GOOGLE_SETUP.md) |
| Roadmap seed | [SEED_DRYRUN.md](SEED_DRYRUN.md), dry run only, awaiting Keith |

## Tests

```
node --test supabase/functions/block-planner/core.test.ts supabase/functions/block-planner/engine.test.ts
node scripts/test_planner_core.mjs
node scripts/e2e_planner_ui.mjs        # the real page in headless Edge, fake backend
node scripts/e2e_planner_opener.mjs    # cross-origin pop-out <-> opener postMessage
```

## Adding the button to JSD Ops (React)

```tsx
// once, e.g. in App.tsx
useEffect(() => {
  const onMsg = (e: MessageEvent) => {
    if (e.origin !== 'https://comewith.org') return;           // only the planner
    if (e.data?.type === 'cw-planner:changed') refetchTasks();  // your reload
  };
  window.addEventListener('message', onMsg);
  return () => window.removeEventListener('message', onMsg);
}, []);

<button onClick={() => window.open('https://comewith.org/planner', 'cw-planner', 'width=520,height=860')}>
  Plan ↗
</button>
```

`https://jsd-ops.netlify.app` and `https://dev--jsd-ops.netlify.app` are already
on the planner's allowlist (`OPENER_ORIGINS` in `assets/planner-core.js`). Plain
HTML pages can use `<script src="https://comewith.org/assets/planner-button.js">`
plus `<button data-cw-planner>` instead.

## Adding a task source (e.g. FFBJ's own tool)

Implement the five methods of `TaskAdapter` in `adapters.ts`, add it to
`ADAPTERS`, and add a tab in `planner.html` (`renderTasks` tabs list). No
migration is needed: `planner_block_tasks.task_source` is free text, checked
only for shape.

## JSD Ops: linked (2026-12-08)

Keith's planner is this one; JSD Ops is a task source and gets a copy of his blocks.

- **Tasks:** `jsdopsAdapter` (`adapters.ts`) POSTs to JSD's `public.jsd_planner_tasks / _task_update / _task_done` with JSD's
  public key and `JSD_OPS_PLANNER_KEY`. In JSD the key acts as Keith (owner or consultant only), through JSD's own task functions
  and change log. Site owner's planner only. Not configured = the JSD tab says "Not linked".
- **Blocks:** `jsdmirror.ts` `pushMirror()` runs after every write action and in the cron loop and calls `jsd_planner_push` with
  every planner block from -60 to +60 days and its tasks (window replace). JSD shows them on its Tasks board (Planned column,
  calendar) and to Juicy as who + block title + when. Never edited in JSD.
- **Key:** made / replaced from the jsd-ops repo: `node scripts/planner/link-comewith.mjs <JSD auth user id>` (sets the three
  `JSD_OPS_*` secrets here via the Management API, stores the hash in JSD, never prints the key). Turned off in JSD
  (Tasks → "+ block" → "Turn the link off", or `core.planner_bridge_revoke()`).
- **Opening:** JSD's 🧱 Plan ↗ opens its own `planner.html`, which sends a linked person here (keeping `?block=`).
