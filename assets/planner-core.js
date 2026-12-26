// Block Planner — the page's rules, with no DOM and no network.
// Tested by scripts/test_planner_core.mjs (`node scripts/test_planner_core.mjs`).
// The page (planner.html) only loads, renders and calls the block-planner function.

export const TZ = 'America/New_York';

// Who may open the planner and hear "something changed". postMessage goes ONLY
// to these origins, and messages are only accepted FROM these origins.
export const OPENER_ORIGINS = [
  'https://comewith.org', 'https://www.comewith.org',
  'https://jsd-ops.netlify.app', 'https://dev--jsd-ops.netlify.app',
];
const LOCAL_RE = /^http:\/\/(localhost|127\.0\.0\.1)(:\d{2,5})?$/;
export function isAllowedOrigin(origin) {
  return typeof origin === 'string' && (OPENER_ORIGINS.includes(origin) || LOCAL_RE.test(origin));
}
export const MSG_CHANGED = 'cw-planner:changed';
export const MSG_HELLO = 'cw-planner:hello';

// ---- dates (everything is shown in New York time) ---------------------------
const dfDate = new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit' });
export const etDate = (iso) => dfDate.format(new Date(iso));
export function etTime(iso) {
  return new Date(iso).toLocaleTimeString('en-US', { timeZone: TZ, hour: 'numeric', minute: '2-digit' }).replace(':00', '').replace(' ', '').toLowerCase();
}
// Calendar-date arithmetic on 'YYYY-MM-DD' (noon UTC avoids DST edges).
export function addDays(ds, n) {
  const d = new Date(ds + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
export function dow(ds) { return new Date(ds + 'T12:00:00Z').getUTCDay(); } // 0 = Sun
export function mondayOf(ds) { const w = dow(ds); return addDays(ds, w === 0 ? -6 : 1 - w); }
export function weekDays(monday) { return Array.from({ length: 7 }, (_, i) => addDays(monday, i)); }

export function blockMinutes(b) { return Math.max(0, Math.round((new Date(b.end_at) - new Date(b.start_at)) / 60000)); }

export function groupByDay(blocks) {
  const out = {};
  for (const b of blocks) (out[etDate(b.start_at)] ||= []).push(b);
  for (const k of Object.keys(out)) out[k].sort((a, b) => a.start_at.localeCompare(b.start_at));
  return out;
}

// ---- links -------------------------------------------------------------------
export const taskKey = (source, id) => `${source}:${id}`;
export function linksByBlock(links) {
  const m = new Map();
  for (const l of links) (m.get(l.block_gcal_event_id) || m.set(l.block_gcal_event_id, []).get(l.block_gcal_event_id)).push(l);
  for (const l of m.values()) l.sort((a, b) => a.position - b.position);
  return m;
}
export function taskBlockIndex(links) {
  const m = new Map();
  for (const l of links) { const k = taskKey(l.task_source, l.task_id); (m.get(k) || m.set(k, []).get(k)).push(l.block_gcal_event_id); }
  return m;
}
// Done = the source says done. A link's completed_at is only the fallback for a
// source the planner cannot currently read (JSD while stubbed).
export function linkDone(link, tasksByKey) {
  const t = tasksByKey.get(taskKey(link.task_source, link.task_id));
  return t ? !!t.done : !!link.completed_at;
}

// Load bar: estimated minutes vs block length. Unestimated tasks are COUNTED,
// never treated as 0 minutes (a blank is not a zero).
export function blockLoad(block, links) {
  const capacity = blockMinutes(block);
  let assigned = 0, unestimated = 0;
  for (const l of links) { if (l.est_minutes == null) unestimated++; else assigned += l.est_minutes; }
  const estimated = links.length - unestimated;
  return { capacity, assigned, unestimated, estimated, pct: estimated && capacity ? Math.round((assigned / capacity) * 100) : null };
}

// ---- carryover ---------------------------------------------------------------
// The next live block with the same planner_key that starts after `block` ends
// (and after now). Never a deleted block, never a context event.
export function nextSameKey(blocks, block, nowIso) {
  const after = [block.end_at, nowIso].sort().pop();
  return blocks
    .filter(b => b.planner_key === block.planner_key && !b.deleted_in_gcal && b.gcal_event_id !== block.gcal_event_id && b.start_at >= after)
    .sort((a, b) => a.start_at.localeCompare(b.start_at))[0] || null;
}
// Blocks that have ENDED (within `lookbackDays`) with open tasks. A prompt only:
// nothing here moves anything.
// A link is CARRIED when the same task also sits in a block that starts later:
// it has a new home, so its old block no longer asks about it (264).
export function carriedOn(link, links, blocks) {
  const byId = new Map(blocks.map(b => [b.gcal_event_id, b]));
  const mine = byId.get(link.block_gcal_event_id); if (!mine) return false;
  return links.some(o => o !== link && o.task_source === link.task_source && o.task_id === link.task_id
    && (byId.get(o.block_gcal_event_id)?.start_at || '') > mine.start_at);
}
// ◐ CLOSES the task out of that block at once (Keith, 2026-12-26), whether or not
// the block has ended: the link stays as history with its logged minutes, and the
// task is an open, unplanned task again until it is put in another block.
export const isClosed = (link) => link.outcome === 'worked';
// The links that are PLANS (what "in a block" means): everything but history.
export function planLinks(links) { return links.filter(l => !isClosed(l)); }
// Links still waiting for something: not done, not closed out of their block.
export function openLinks(links, tasksByKey) { return links.filter(l => !isClosed(l) && !linkDone(l, tasksByKey)); }
// Time logged on a task: the minutes of every block it was worked on or finished
// in. The minutes on a block it is only PLANNED in are an estimate and never count.
// `blank` = sessions with no minutes typed: said out loud, never added as 0.
export function timeLogged(links, key) {
  const out = { minutes: 0, sessions: 0, blank: 0 };
  for (const l of links) {
    if (taskKey(l.task_source, l.task_id) !== key || !(isClosed(l) || l.completed_at)) continue;
    out.sessions++;
    if (l.est_minutes == null) out.blank++; else out.minutes += l.est_minutes;
  }
  return out;
}
export function fmtMinutes(m) {
  const h = Math.floor(m / 60), r = m % 60;
  return [h ? `${h}h` : '', r || !h ? `${r}m` : ''].filter(Boolean).join(' ');
}
export function carryoverPrompts(blocks, links, tasksByKey, nowIso, lookbackDays = 7) {
  const lb = linksByBlock(links);
  const floor = new Date(new Date(nowIso).getTime() - lookbackDays * 864e5).toISOString();
  const out = [];
  for (const b of blocks) {
    if (!b.planner_key || b.deleted_in_gcal || b.end_at > nowIso || b.end_at < floor) continue;
    const open = (lb.get(b.gcal_event_id) || []).filter(l => !isClosed(l) && !linkDone(l, tasksByKey) && !carriedOn(l, links, blocks));
    if (open.length) out.push({ block: b, open, next: nextSameKey(blocks, b, nowIso) });
  }
  return out.sort((a, b) => a.block.end_at.localeCompare(b.block.end_at));
}
// Blocks deleted in Google that still hold tasks: those tasks need a new home.
export function orphanedBlocks(blocks, links) {
  const lb = linksByBlock(planLinks(links)); // closed links are history: nothing to re-home
  return blocks.filter(b => b.deleted_in_gcal && (lb.get(b.gcal_event_id) || []).length)
    .map(b => ({ block: b, links: lb.get(b.gcal_event_id) }));
}

// ---- task filtering ------------------------------------------------------------
export function filterTasks(tasks, f, index, today) {
  const q = (f.q || '').trim().toLowerCase();
  const weekEnd = addDays(today, 7);
  return tasks.filter(t => {
    if (f.hideDone && t.done) return false;
    if (f.project && t.project !== f.project) return false;
    if (f.priority === 'none' ? t.priority : (f.priority && t.priority !== f.priority)) return false;
    // owners: any number of names, plus 'unassigned'; a task passes if it matches ANY of them.
    const owners = f.owners && f.owners.length ? f.owners : (f.owner ? [f.owner] : []);
    if (owners.length && !owners.some(o => (o === 'unassigned' ? !t.owners.length : t.owners.includes(o)))) return false;
    if (f.due === 'overdue' && !(t.due && t.due < today && !t.done)) return false;
    if (f.due === 'week' && !(t.due && t.due <= weekEnd)) return false;
    if (f.due === 'none' && t.due) return false;
    // plan: 'unplanned' = not in any block, 'planned' = in at least one block.
    // (unplanned: true is the pre-2026-12-07 spelling of plan: 'unplanned'.)
    const inBlocks = index.get(taskKey(t.source, t.id)) || [];
    const plan = f.plan || (f.unplanned ? 'unplanned' : '');
    if (plan === 'unplanned' && inBlocks.length) return false;
    if (plan === 'planned' && !inBlocks.length) return false;
    if (f.block && !inBlocks.includes(f.block)) return false;
    if (q && !`${t.title} ${t.notes || ''} ${t.context || ''} ${t.project}`.toLowerCase().includes(q)) return false;
    return true;
  });
}
const PRI = { high: 0, medium: 1, low: 2 };
export function sortTasks(tasks) {
  return [...tasks].sort((a, b) =>
    (a.done - b.done) ||
    ((a.due || '9999') .localeCompare(b.due || '9999')) ||
    ((PRI[a.priority] ?? 3) - (PRI[b.priority] ?? 3)) ||
    a.title.localeCompare(b.title));
}

export function moveItem(list, from, to) {
  const out = [...list];
  if (from < 0 || from >= out.length) return out;
  const [x] = out.splice(from, 1);
  out.splice(Math.max(0, Math.min(to, out.length)), 0, x);
  return out;
}

// ---- visible range -------------------------------------------------------------
// 'week' = Mon-Sun of the anchor's week; '5day' = the anchor and the 4 days after.
export const SPANS = { '5day': 5, week: 7 };
export function visibleDays(anchor, span) {
  if (span === 'week') return weekDays(mondayOf(anchor));
  return Array.from({ length: SPANS['5day'] }, (_, i) => addDays(anchor, i));
}
// One press of ‹ / ›: a week jumps whole weeks, 5 days jumps 5 days.
export function stepAnchor(anchor, span, dir) {
  return span === 'week' ? addDays(mondayOf(anchor), 7 * dir) : addDays(anchor, 5 * dir);
}
