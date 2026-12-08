// block-planner / jsdmirror.ts — a COPY of the site owner's blocks for JSD Ops (2026-12-08, Keith).
//
// Keith plans both companies in this planner. JSD Ops shows his blocks (its
// Tasks board's Planned column, its calendar, and who-planned-what for Juicy)
// from a read-only copy in JSD's project, sent after every planner change and
// every sync (cron, 15 min). This planner stays the only place blocks change.
//
// What is sent: every planner block (planner_key set) starting in the window
// -60d..+60d, with its tasks (source, id, title, position, estimate, ◐, done).
// JSD removes copied blocks in that window that were not sent. Context events
// (no planner_key) and descriptions are never sent. Come With task titles are
// sent so Keith's JSD calendar can list them; the copy is owner-only in JSD.
//
// Never throws: JSD being down must not fail a planner write. The result says
// what happened and index.ts returns it as `jsd_mirror`.

import { jsdConfig, jsdRpc } from "./adapters.ts";

// deno-lint-ignore no-explicit-any
type Db = any;
export const MIRROR_BACK_DAYS = 60;
export const MIRROR_AHEAD_DAYS = 60;
// The planner's task_source names -> JSD's ('jsd' is core.task there).
export const MIRROR_SOURCE: Record<string, string> = { jsdops: "jsd", comewith: "comewith" };

// deno-lint-ignore no-explicit-any
export function mirrorPayload(blocks: any[], links: any[], cals: any[], series: any[]) {
  const calById = new Map(cals.map((c) => [c.calendar_id, c]));
  const colorBySeries = new Map(series.map((s) => [s.id, s.color]));
  const byBlock = new Map<string, any[]>();
  for (const l of links) (byBlock.get(l.block_gcal_event_id) || byBlock.set(l.block_gcal_event_id, []).get(l.block_gcal_event_id)!).push(l);
  return blocks.filter((b) => b.planner_key).map((b) => ({
    id: b.gcal_event_id,
    title: b.title || "",
    planner_key: b.planner_key,
    calendar_label: calById.get(b.calendar_id)?.label ?? null,
    color: (b.series_id && colorBySeries.get(b.series_id)) || calById.get(b.calendar_id)?.color || null,
    start_at: b.start_at, end_at: b.end_at, all_day: !!b.all_day, deleted: !!b.deleted_in_gcal,
    links: (byBlock.get(b.gcal_event_id) || [])
      .filter((l) => MIRROR_SOURCE[l.task_source])
      .sort((a, c) => a.position - c.position)
      .map((l) => ({
        source: MIRROR_SOURCE[l.task_source], task_id: String(l.task_id), title: l.task_title_cache ?? null, position: l.position ?? 0,
        est_minutes: l.est_minutes ?? null, outcome: l.outcome ?? null, completed_at: l.completed_at ?? null,
      })),
  }));
}

export async function pushMirror(admin: Db, ownerId: string, isSiteOwner: boolean, now = new Date()) {
  if (!isSiteOwner) return { ok: true, skipped: "not the site owner" };
  if (!jsdConfig()) return { ok: true, skipped: "JSD Ops not linked" };
  try {
    const from = new Date(now.getTime() - MIRROR_BACK_DAYS * 864e5).toISOString();
    const to = new Date(now.getTime() + MIRROR_AHEAD_DAYS * 864e5).toISOString();
    const blocks: any[] = [];
    for (let i = 0; ; i += 1000) {
      const r = await admin.from("planner_blocks").select("gcal_event_id,calendar_id,planner_key,title,start_at,end_at,all_day,deleted_in_gcal,series_id")
        .eq("owner_user_id", ownerId).gte("start_at", from).lte("start_at", to).order("gcal_event_id").range(i, i + 999);
      if (r.error) throw new Error(r.error.message);
      blocks.push(...(r.data || []));
      if (!r.data || r.data.length < 1000) break;
    }
    const ids = blocks.filter((b) => b.planner_key).map((b) => b.gcal_event_id);
    const links: any[] = [];
    for (let i = 0; i < ids.length; i += 150) {
      const r = await admin.from("planner_block_tasks").select("block_gcal_event_id,task_source,task_id,task_title_cache,position,est_minutes,outcome,completed_at")
        .eq("owner_user_id", ownerId).in("block_gcal_event_id", ids.slice(i, i + 150));
      if (r.error) throw new Error(r.error.message);
      links.push(...(r.data || []));
    }
    const [{ data: cals }, { data: series }] = await Promise.all([
      admin.from("planner_calendars").select("calendar_id,label,color").eq("owner_user_id", ownerId),
      admin.from("planner_block_series").select("id,color").eq("owner_user_id", ownerId),
    ]);
    const payload = mirrorPayload(blocks, links, cals || [], series || []);
    const r = await jsdRpc("jsd_planner_push", { p_blocks: payload, p_from: from, p_to: to });
    return { ok: true, blocks: r?.blocks ?? payload.length, links: r?.links ?? null, removed: r?.removed ?? null };
  } catch (e) {
    return { ok: false, error: (e as Error).message };
  }
}
