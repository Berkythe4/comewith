// block-planner / engine.ts — Google <-> planner_blocks sync and the checklist
// write-back. No HTTP handling here (index.ts), so it can be integration-tested
// against an in-memory database and a fake Google (engine.test.ts).

import * as core from "./core.ts";
import * as G from "./google.ts";
import { ADAPTERS, type AdapterCtx, type PlannerTask } from "./adapters.ts";

// deno-lint-ignore no-explicit-any
type Db = any;
export const PENDING = "pending: Google Calendar is not connected yet";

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
    if (!a || !a.status(ctx).available) continue;
    (await a.get(ctx, ids, asAdmin)).forEach((t) => tasks.set(`${src}:${t.id}`, t));
  }
  const items = links.map((l) => {
    const t = tasks.get(`${l.task_source}:${l.task_id}`);
    return {
      title: t?.title ?? l.task_title_cache ?? `${l.task_source} task ${l.task_id}`,
      done: t ? t.done : !!l.completed_at,
      worked: l.outcome === "worked",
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
  const out = { written: 0, unchanged: 0, pending: 0, local: 0, skipped_deleted: 0, errors: [] as { block: string; error: string }[] };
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
      // A planner-only block has no Google copy: nothing to write (264).
      if (b.source === "local") { out.local++; continue; }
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
    admin.from("planner_profiles").update({ last_sync_at: nowIso, last_sync_status: status, last_sync_detail: detail }).eq("owner_user_id", ownerId);
  // Planner-only blocks first: they exist whether or not Google is connected (264).
  const local = await materializeLocal(admin, ownerId, started, fromDays, toDays);
  if (!G.configured()) {
    const detail = { trigger, local, reason: "Google Calendar is not connected (optional) - blocks are planner-only" };
    await setState("ok: planner only", detail);
    return { ok: true, status: "ok", not_configured: true, google: false, local, moved: [], deleted: [], ...detail };
  }
  const { timeMin, timeMax } = core.syncWindow(started, fromDays, toDays);
  const { data: prevRows, error: pe } = await admin.from("planner_blocks")
    .select("gcal_event_id,calendar_id,start_at,end_at,deleted_in_gcal")
    .eq("owner_user_id", ownerId).eq("source", "gcal")
    .gte("start_at", new Date(new Date(timeMin).getTime() - 60 * 864e5).toISOString())
    .lte("start_at", new Date(new Date(timeMax).getTime() + 60 * 864e5).toISOString());
  if (pe) throw new Error(pe.message);
  const prev = new Map<string, any>((prevRows || []).map((r: any) => [r.gcal_event_id, r]));
  const seen = new Set<string>();      // ids Google answered for (live or tombstone)
  const live = new Set<string>();      // ids seen LIVE on some calendar this run
  // A tombstone is applied only after every calendar is read: an event MOVED to
  // another calendar leaves a cancelled copy on the old one, and that must never
  // beat the live copy (268: the Dev series moved Consulting -> Dev Work).
  const tombstones: string[] = [];
  const fresh = new Map<string, string>();
  const report: any = { trigger, google: true, local, window: { timeMin, timeMax }, calendars: {}, moved: [], deleted: [], dupes: [], errors: [] };

  const { data: cals } = await admin.from("planner_calendars").select("calendar_id,label,kind").eq("owner_user_id", ownerId);
  for (const cal of cals || []) {
    if (cal.kind === "planner") continue; // the planner-only pseudo-calendar is never read from Google
    if (!G.allowed(cal.calendar_id)) { report.errors.push(`${cal.label}: not a calendar this planner may use, skipped`); continue; }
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
        tombstones.push(ev.id);
        seen.add(ev.id);
        continue;
      }
      if (live.has(ev.id)) { report.dupes.push({ id: ev.id, calendar: cal.label }); continue; }
      const row = core.toBlockRow(ev, cal.calendar_id, ownerId, nowIso);
      if (!row) continue;
      seen.add(ev.id);
      live.add(ev.id);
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
        if (p.calendar_id !== cal.calendar_id || p.deleted_in_gcal || seen.has(p.gcal_event_id) || live.has(p.gcal_event_id)) continue;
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

  for (const id of new Set(tombstones)) {
    if (live.has(id)) continue; // moved, not deleted: the live copy already won
    const p = prev.get(id);
    if (p && !p.deleted_in_gcal) {
      await admin.from("planner_blocks").update({ deleted_in_gcal: true, deleted_detected_at: nowIso }).eq("gcal_event_id", id);
      report.deleted.push(id);
    }
  }

  // A series put on Google: its Google instances take over the planner-only ones.
  report.adopted = await adoptPushed(admin, ownerId, nowIso);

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


// ---------------------------------------------------------------------------
// Planner-only blocks (264)
// ---------------------------------------------------------------------------
// Make the instances of every active, not-yet-on-Google series in the window.
// A changed time updates the instance (moved_from recorded, like a Google move).
// An instance that should no longer exist: if it holds tasks it is FLAGGED
// (deleted_in_gcal, the same re-home prompt as a Google delete), otherwise it is
// removed. Past instances are never touched - they are the "worked on" history.
export async function materializeLocal(admin: Db, ownerId: string, now: Date, fromDays = -7, toDays = 35) {
  const out = { series: 0, upserted: 0, moved: 0, removed: 0, flagged: 0, errors: [] as string[] };
  const fromDate = core.nyDate(new Date(now.getTime() + fromDays * 864e5));
  const toDate = core.nyDate(new Date(now.getTime() + toDays * 864e5));
  const { data: series, error } = await admin.from("planner_block_series").select("*").eq("owner_user_id", ownerId);
  if (error) { out.errors.push(error.message); return out; }
  const calId = core.plannerCalendarId(ownerId);
  const want = new Map<string, any>();
  for (const s of series || []) {
    const inst = core.seriesInstances(s, fromDate, toDate);
    if (inst.length) out.series++;
    for (const i of inst) want.set(i.gcal_event_id, { s, i });
  }
  const { data: have, error: he } = await admin.from("planner_blocks").select("gcal_event_id,start_at,end_at,deleted_in_gcal,series_id")
    .eq("owner_user_id", ownerId).eq("source", "local").gte("start_at", core.zonedTime(fromDate, "00:00"));
  if (he) { out.errors.push(he.message); return out; }
  const haveMap = new Map<string, any>((have || []).map((r: any) => [r.gcal_event_id, r]));
  const nowIso = now.toISOString();
  const rows: any[] = [];
  const moves: { id: string; from: string }[] = [];
  for (const [id, { s, i }] of want) {
    rows.push({
      gcal_event_id: id, recurring_event_id: null, calendar_id: calId, planner_key: s.planner_key, title: s.title,
      description_base: null, html_link: null, start_at: i.start_at, end_at: i.end_at, all_day: false,
      original_start_at: null, gcal_updated: null, deleted_in_gcal: false, deleted_detected_at: null,
      owner_user_id: ownerId, synced_at: nowIso, series_id: s.id, source: "local", write_error: null,
    });
    const m = core.movedFrom(haveMap.get(id), i);
    if (m) moves.push({ id, from: m });
  }
  for (let k = 0; k < rows.length; k += 200) {
    const { error: ue } = await admin.from("planner_blocks").upsert(rows.slice(k, k + 200), { onConflict: "gcal_event_id" });
    if (ue) out.errors.push(ue.message); else out.upserted += Math.min(200, rows.length - k);
  }
  for (const mv of moves) {
    await admin.from("planner_blocks").update({ moved_from_start_at: mv.from, moved_detected_at: nowIso }).eq("gcal_event_id", mv.id);
    out.moved++;
  }
  // A series already put on Google is adoptPushed()'s business, not this one's.
  const pushed = new Set((series || []).filter((s: any) => s.google_event_id).map((s: any) => s.id));
  const stale = (have || []).filter((r: any) => !want.has(r.gcal_event_id) && r.start_at >= nowIso && !r.deleted_in_gcal && !pushed.has(r.series_id));
  if (stale.length) {
    const { data: held } = await admin.from("planner_block_tasks").select("block_gcal_event_id").in("block_gcal_event_id", stale.map((r: any) => r.gcal_event_id));
    const holding = new Set((held || []).map((l: any) => l.block_gcal_event_id));
    for (const r of stale) {
      if (holding.has(r.gcal_event_id)) {
        await admin.from("planner_blocks").update({ deleted_in_gcal: true, deleted_detected_at: nowIso }).eq("gcal_event_id", r.gcal_event_id);
        out.flagged++;
      } else {
        await admin.from("planner_blocks").delete().eq("gcal_event_id", r.gcal_event_id);
        out.removed++;
      }
    }
  }
  return out;
}

// After a series is put on Google, its Google instance at the same start takes
// over the planner-only one: tasks move across, the local row goes. Unmatched
// future local rows of that series follow materializeLocal's rule (flag if they
// hold tasks, else remove). Past ones stay as history.
export async function adoptPushed(admin: Db, ownerId: string, nowIso: string) {
  const out = { adopted: 0, removed: 0, flagged: 0 };
  const { data: pushed } = await admin.from("planner_block_series").select("id,google_event_id").eq("owner_user_id", ownerId).not("google_event_id", "is", null);
  for (const s of pushed || []) {
    const { data: locals } = await admin.from("planner_blocks").select("gcal_event_id,start_at,deleted_in_gcal").eq("owner_user_id", ownerId).eq("source", "local").eq("series_id", s.id);
    if (!locals?.length) continue;
    const { data: gcal } = await admin.from("planner_blocks").select("gcal_event_id,start_at").eq("owner_user_id", ownerId).eq("source", "gcal").eq("recurring_event_id", s.google_event_id);
    const byStart = new Map<number, string>((gcal || []).map((g: any) => [new Date(g.start_at).getTime(), g.gcal_event_id]));
    for (const l of locals) {
      const target = byStart.get(new Date(l.start_at).getTime());
      const { data: links } = await admin.from("planner_block_tasks").select("id,task_source,task_id").eq("block_gcal_event_id", l.gcal_event_id);
      if (target) {
        const { data: there } = await admin.from("planner_block_tasks").select("task_source,task_id").eq("block_gcal_event_id", target);
        const inT = new Set((there || []).map((x: any) => `${x.task_source}:${x.task_id}`));
        for (const k of links || []) {
          if (inT.has(`${k.task_source}:${k.task_id}`)) await admin.from("planner_block_tasks").delete().eq("id", k.id);
          else await admin.from("planner_block_tasks").update({ block_gcal_event_id: target }).eq("id", k.id);
        }
        await admin.from("planner_blocks").delete().eq("gcal_event_id", l.gcal_event_id);
        out.adopted++;
      } else if (l.start_at >= nowIso) {
        if (links?.length) {
          if (!l.deleted_in_gcal) { await admin.from("planner_blocks").update({ deleted_in_gcal: true, deleted_detected_at: nowIso }).eq("gcal_event_id", l.gcal_event_id); out.flagged++; }
        } else { await admin.from("planner_blocks").delete().eq("gcal_event_id", l.gcal_event_id); out.removed++; }
      }
    }
  }
  return out;
}
