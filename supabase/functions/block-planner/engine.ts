// block-planner / engine.ts — Google <-> planner_blocks sync and the checklist
// write-back. No HTTP handling here (index.ts), so it can be integration-tested
// against an in-memory database and a fake Google (engine.test.ts).

import * as core from "./core.ts";
import * as G from "./google.ts";
import { ADAPTERS, type AdapterCtx, type PlannerTask } from "./adapters.ts";

// deno-lint-ignore no-explicit-any
type Db = any;
export const PENDING = "pending: Google Calendar is not connected yet (GOOGLE_SA_JSON)";

// ---------------------------------------------------------------------------
// Checklist write-back
// ---------------------------------------------------------------------------
// deno-lint-ignore no-explicit-any
async function checklistItems(ctx: AdapterCtx, links: any[], asAdmin: boolean): Promise<{ items: core.ChecklistItem[]; tasks: Map<string, PlannerTask> }> {
  const bySource = new Map<string, string[]>();
  links.forEach((l) => { (bySource.get(l.task_source) || bySource.set(l.task_source, []).get(l.task_source)!).push(l.task_id); });
  const tasks = new Map<string, PlannerTask>();
  for (const [src, ids] of bySource) {
    const a = ADAPTERS[src];
    if (!a || !a.status().available) continue;
    (await a.get(ctx, ids, asAdmin)).forEach((t) => tasks.set(`${src}:${t.id}`, t));
  }
  const items = links.map((l) => {
    const t = tasks.get(`${l.task_source}:${l.task_id}`);
    return {
      title: t?.title ?? l.task_title_cache ?? `${l.task_source} task ${l.task_id}`,
      done: t ? t.done : !!l.completed_at,
      chip: core.chipFor(l.task_source, t?.project),
    };
  });
  return { items, tasks };
}

// Rewrite the GCal description of each block. `fresh` = descriptions just read
// from Google (sync), so the reconcile needs no extra GET; otherwise each block
// is re-read first so an edit Keith made in Google is never overwritten.
export async function rewriteBlocks(admin: Db, ctx: AdapterCtx, ownerId: string, blockIds: string[],
  opts: { asAdmin?: boolean; fresh?: Map<string, string> } = {}) {
  const out = { written: 0, unchanged: 0, pending: 0, skipped_deleted: 0, errors: [] as { block: string; error: string }[] };
  const ids = [...new Set(blockIds)].filter(Boolean);
  if (!ids.length) return out;
  const { data: blocks, error } = await admin.from("planner_blocks").select("*").eq("owner_user_id", ownerId).in("gcal_event_id", ids);
  if (error) throw new Error(error.message);
  const { data: allLinks, error: le } = await admin.from("planner_block_tasks").select("*").in("block_gcal_event_id", ids).order("position");
  if (le) throw new Error(le.message);
  for (const b of blocks || []) {
    if (b.deleted_in_gcal) { out.skipped_deleted++; continue; }
    try {
      const links = (allLinks || []).filter((l: any) => l.block_gcal_event_id === b.gcal_event_id);
      const { items, tasks } = await checklistItems(ctx, links, !!opts.asAdmin);
      // keep the title cache current so a block still reads if a source goes away
      for (const l of links) {
        const t = tasks.get(`${l.task_source}:${l.task_id}`);
        if (t && t.title !== l.task_title_cache) await admin.from("planner_block_tasks").update({ task_title_cache: t.title }).eq("id", l.id);
      }
      if (!G.configured()) {
        if (b.write_error !== PENDING) await admin.from("planner_blocks").update({ write_error: PENDING }).eq("gcal_event_id", b.gcal_event_id);
        out.pending++; continue;
      }
      let current = opts.fresh?.get(b.gcal_event_id);
      if (current === undefined) {
        const ev = await G.getEvent(b.calendar_id, b.gcal_event_id);
        if (!ev || ev.status === "cancelled") {
          await admin.from("planner_blocks").update({ deleted_in_gcal: true, deleted_detected_at: new Date().toISOString() }).eq("gcal_event_id", b.gcal_event_id);
          out.skipped_deleted++; continue;
        }
        current = ev.description || "";
      }
      const base = core.stripPlannerDecor(current);
      const desired = core.buildDescription(base, items, b.gcal_event_id);
      const now = new Date().toISOString();
      if (desired === current) {
        out.unchanged++;
        if (b.write_error || b.written_description !== desired) {
          await admin.from("planner_blocks").update({ description_base: base, written_description: desired, write_error: null }).eq("gcal_event_id", b.gcal_event_id);
        }
        continue;
      }
      core.assertKeepsKey(current, desired);
      await G.patchDescription(b.calendar_id, b.gcal_event_id, desired);
      await admin.from("planner_blocks").update({ description_base: base, written_description: desired, written_at: now, write_error: null }).eq("gcal_event_id", b.gcal_event_id);
      out.written++;
    } catch (e) {
      const msg = (e as Error).message;
      out.errors.push({ block: b.gcal_event_id, error: msg });
      await admin.from("planner_blocks").update({ write_error: msg.slice(0, 500) }).eq("gcal_event_id", b.gcal_event_id);
      if (e instanceof core.PlannerRefusal) throw e;
    }
  }
  return out;
}

// ---------------------------------------------------------------------------
// Sync
// ---------------------------------------------------------------------------
export async function sync(admin: Db, ctx: AdapterCtx, ownerId: string, fromDays: number, toDays: number, trigger: string) {
  const started = new Date();
  const nowIso = started.toISOString();
  const setState = (status: string, detail: unknown) =>
    admin.from("planner_state").update({ last_sync_at: nowIso, last_sync_status: status, last_sync_detail: detail }).eq("id", true);
  if (!G.configured()) {
    const detail = { trigger, reason: "Google Calendar not connected - press Connect Google in the planner (setup: docs/planner/GOOGLE_SETUP.md)" };
    await setState("skipped: Google Calendar not connected", detail);
    return { ok: false, not_configured: true, ...detail };
  }
  const { timeMin, timeMax } = core.syncWindow(started, fromDays, toDays);
  const { data: prevRows, error: pe } = await admin.from("planner_blocks")
    .select("gcal_event_id,calendar_id,start_at,end_at,deleted_in_gcal")
    .eq("owner_user_id", ownerId)
    .gte("start_at", new Date(new Date(timeMin).getTime() - 60 * 864e5).toISOString())
    .lte("start_at", new Date(new Date(timeMax).getTime() + 60 * 864e5).toISOString());
  if (pe) throw new Error(pe.message);
  const prev = new Map<string, any>((prevRows || []).map((r: any) => [r.gcal_event_id, r]));
  const seen = new Set<string>();
  const fresh = new Map<string, string>();
  const report: any = { trigger, window: { timeMin, timeMax }, calendars: {}, moved: [], deleted: [], dupes: [], errors: [] };

  const { data: cals } = await admin.from("planner_calendars").select("calendar_id,label").eq("owner_user_id", ownerId);
  for (const cal of cals || []) {
    if (!core.isAllowedCalendar(cal.calendar_id)) { report.errors.push(`${cal.label}: not on the code allowlist, skipped`); continue; }
    const c = { fetched: 0, blocks: 0, context: 0, cancelled: 0, complete: false, error: null as string | null };
    report.calendars[cal.label] = c;
    let res;
    try { res = await G.listInstances(cal.calendar_id, timeMin, timeMax); }
    // A refused token or dead API must surface as a failed sync, never as a
    // quiet "ok" with no blocks (CLAUDE.md: blocked != nothing found).
    catch (e) { c.error = (e as Error).message; report.errors.push(`${cal.label}: ${c.error}`); continue; }
    c.fetched = res.items.length; c.complete = res.complete; c.error = res.error || null;
    const rows: any[] = [];
    const movedRows: { id: string; from: string }[] = [];
    for (const ev of res.items) {
      if (ev.status === "cancelled") {
        c.cancelled++;
        const p = prev.get(ev.id);
        if (p && !p.deleted_in_gcal) {
          await admin.from("planner_blocks").update({ deleted_in_gcal: true, deleted_detected_at: nowIso }).eq("gcal_event_id", ev.id);
          report.deleted.push(ev.id);
        }
        seen.add(ev.id);
        continue;
      }
      if (seen.has(ev.id)) { report.dupes.push({ id: ev.id, calendar: cal.label }); continue; }
      const row = core.toBlockRow(ev, cal.calendar_id, ownerId, nowIso);
      if (!row) continue;
      seen.add(ev.id);
      fresh.set(ev.id, ev.description || "");
      row.planner_key ? c.blocks++ : c.context++;
      const m = core.movedFrom(prev.get(ev.id), row);
      if (m) movedRows.push({ id: ev.id, from: m });
      rows.push(row);
    }
    // Uniform keys in every batch: an upsert writes every column it is sent,
    // so per-row extras (moved_*) go in their own update below.
    for (let i = 0; i < rows.length; i += 200) {
      const { error } = await admin.from("planner_blocks").upsert(rows.slice(i, i + 200), { onConflict: "gcal_event_id" });
      if (error) { report.errors.push(`${cal.label} upsert: ${error.message}`); c.complete = false; }
    }
    for (const mv of movedRows) {
      await admin.from("planner_blocks").update({ moved_from_start_at: mv.from, moved_detected_at: nowIso }).eq("gcal_event_id", mv.id);
      report.moved.push(mv);
    }
    // Missing from a COMPLETE read of this calendar: ask Google about each one
    // before believing it is gone (it may have moved out of the window).
    if (c.complete) {
      const wMin = new Date(timeMin).getTime(), wMax = new Date(timeMax).getTime();
      for (const p of prevRows || []) {
        if (p.calendar_id !== cal.calendar_id || p.deleted_in_gcal || seen.has(p.gcal_event_id)) continue;
        const st = new Date(p.start_at).getTime();
        if (st < wMin || st > wMax) continue;
        try {
          const ev = await G.getEvent(cal.calendar_id, p.gcal_event_id);
          if (!ev || ev.status === "cancelled") {
            await admin.from("planner_blocks").update({ deleted_in_gcal: true, deleted_detected_at: nowIso }).eq("gcal_event_id", p.gcal_event_id);
            report.deleted.push(p.gcal_event_id);
          } else {
            const row = core.toBlockRow(ev, cal.calendar_id, ownerId, nowIso);
            if (row) {
              await admin.from("planner_blocks").upsert([row], { onConflict: "gcal_event_id" });
              const m = core.movedFrom(p, row);
              if (m) {
                await admin.from("planner_blocks").update({ moved_from_start_at: m, moved_detected_at: nowIso }).eq("gcal_event_id", p.gcal_event_id);
                report.moved.push({ id: p.gcal_event_id, from: m, out_of_window: true });
              }
            }
          }
        } catch (e) { report.errors.push(`${cal.label} verify ${p.gcal_event_id}: ${(e as Error).message}`); }
      }
    } else {
      report.errors.push(`${cal.label}: read incomplete, deletions NOT checked (${c.error || "partial"})`);
    }
  }

  // Reconcile checklists for every block in the window that holds tasks: a task
  // completed or renamed in the dashboard shows up in Google within 15 minutes.
  const { data: linked } = await admin.from("planner_block_tasks").select("block_gcal_event_id").eq("owner_user_id", ownerId);
  const linkedIds = [...new Set((linked || []).map((l: any) => l.block_gcal_event_id))].filter((id) => fresh.has(id as string)) as string[];
  report.checklists = await rewriteBlocks(admin, ctx, ownerId, linkedIds, { asAdmin: true, fresh });

  const status = report.errors.length || report.checklists.errors.length ? "partial" : "ok";
  report.ms = Date.now() - started.getTime();
  await setState(status, report);
  return { ok: true, status, ...report };
}

