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

## JSD Ops: stubbed

JSD Ops has no general task list. Its only task table, `core.run_task`, holds the
steps of a production run, with no priority, due date or owner. Reading it would
also need a JSD-issued key stored in Come With's project, which is JSD's call.
The JSD tab says so. When JSD Ops grows a task table, implement `jsdopsAdapter`.
