// block-planner — the Block Planner's server (planner.html pop-out, migration 258).
//
// One function, three jobs (kept in separate modules):
//   * gcal sync   — Google Calendar -> planner_blocks, window -7d..+35d. Run on
//                   pop-out open, after every write, and by pg_cron every 15 min
//                   (planner_sync_kick). A moved instance keeps its id and gets
//                   its new times (moved_from_start_at records the old start); a
//                   deleted one is FLAGGED deleted_in_gcal, never removed, and its
//                   tasks stay put for Keith to re-home.
//   * gcal write  — that instance's description becomes the checklist
//                   (☐/☑ Task — CW), then the original description, then an
//                   "Open in planner" link. Instance only, description only,
//                   allowlisted calendars only (core.ts). No reminders, ever.
//   * task adapters — comewith (public.tasks) | jsdops (JSD Ops' core.task, over
//                   JSD's planner link; the site owner's planner only).
//   * JSD copy    — after every change and every sync, the site owner's blocks
//                   are copied to JSD Ops (jsdmirror.ts) so JSD shows them.
//
// Auth: service-role bearer (cron: syncs every planner in turn) OR any active
// admin's JWT (264). Every admin has their OWN planner, created on first use;
// nobody ever reads or writes another person's blocks or Google account.
//
// Google not configured (no GOOGLE_SA_JSON) = documented no-op: sync reports
// not_configured, writes are stored as "pending" and go out on the first sync
// after the key is set (the checklist reconcile catches them up).

import { createClient } from "npm:@supabase/supabase-js@2";
import * as core from "./core.ts";
import * as G from "./google.ts";
import { ADAPTERS, adapterFor, AdapterUnavailable, type AdapterCtx } from "./adapters.ts";
import { materializeLocal, rewriteBlocks, sync } from "./engine.ts";
import { pushMirror } from "./jsdmirror.ts";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const json = (status: number, body: unknown) =>
  new Response(JSON.stringify(body), { status, headers: { ...CORS, "Content-Type": "application/json" } });

// deno-lint-ignore no-explicit-any
type Db = any;
// ---------------------------------------------------------------------------
// Request handling
// ---------------------------------------------------------------------------
async function ownedBlock(admin: Db, ownerId: string, id: string, forAssign = false) {
  if (typeof id !== "string" || !id) throw new Error("block id required");
  const { data, error } = await admin.from("planner_blocks").select("*").eq("gcal_event_id", id).eq("owner_user_id", ownerId).maybeSingle();
  if (error) throw new Error(error.message);
  if (!data) throw new core.PlannerRefusal("no_block", "That block is not in your planner");
  if (forAssign && !data.planner_key) throw new core.PlannerRefusal("not_a_block", "Only planner blocks take tasks - this is an ordinary event");
  if (forAssign && data.deleted_in_gcal) throw new core.PlannerRefusal("block_deleted", "That block was deleted in Google Calendar");
  // A planner-only block has no Google side; a Google block must be on a calendar
  // this person may write (Keith: his four; anyone else: their own main calendar).
  if (data.source !== "local" && !G.allowed(data.calendar_id)) {
    throw new core.PlannerRefusal("calendar_not_allowed", `Refused: calendar ${data.calendar_id} is not one this planner may use`);
  }
  return data;
}
// First use: a profile row (setup starts at 'blocks') and the planner-only
// pseudo-calendar that holds blocks made in the planner (264).
async function ensurePlanner(admin: Db, ownerId: string) {
  await admin.from("planner_profiles").upsert({ owner_user_id: ownerId }, { onConflict: "owner_user_id", ignoreDuplicates: true });
  await admin.from("planner_calendars").upsert({
    calendar_id: core.plannerCalendarId(ownerId), label: "My blocks", bucket: "planner", kind: "planner",
    color: "#E84A86", writable: false, sort: 5, owner_user_id: ownerId,
  }, { onConflict: "calendar_id", ignoreDuplicates: true });
}
// Point the Google module at THIS person's account: their refresh token, and the
// calendars they may touch. A service-account key only ever acts for Keith.
async function useOwner(admin: Db, ownerId: string) {
  const { data: p } = await admin.from("profiles").select("id,email,is_owner").eq("id", ownerId).maybeSingle();
  const { data: rt } = await admin.rpc("planner_google_refresh_token_for", { p_user: ownerId });
  G.useAccount({ refreshToken: rt || null, scope: { isSiteOwner: !!p?.is_owner, email: p?.email || "" }, allowServiceAccount: !!p?.is_owner });
  return p;
}
async function blocksHoldingTask(admin: Db, ownerId: string, source: string, taskId: string): Promise<string[]> {
  const { data } = await admin.from("planner_block_tasks").select("block_gcal_event_id").eq("owner_user_id", ownerId).eq("task_source", source).eq("task_id", taskId);
  return (data || []).map((l: any) => l.block_gcal_event_id);
}
async function nextPosition(admin: Db, blockId: string): Promise<number> {
  const { data } = await admin.from("planner_block_tasks").select("position").eq("block_gcal_event_id", blockId).order("position", { ascending: false }).limit(1);
  return data && data.length ? data[0].position + 1 : 0;
}

function checkMinutes(v: unknown): number {
  const m = Math.round(Number(v));
  if (!Number.isFinite(m) || m < 1 || m > 1440) throw new Error("Minutes must be 1-1440");
  return m;
}
// A task put back into a block it was closed out of (◐) is open there again, with
// the minutes already logged. One row per task per block, so it can't be added twice.
async function reopenClosed(admin: Db, ownerId: string, blockId: string, items: { task_source: string; task_id: string }[]) {
  for (const it of items) {
    const { error } = await admin.from("planner_block_tasks").update({ outcome: null, outcome_at: null })
      .eq("owner_user_id", ownerId).eq("block_gcal_event_id", blockId).eq("task_source", it.task_source).eq("task_id", it.task_id).eq("outcome", "worked");
    if (error) throw new Error(error.message);
  }
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: CORS });
  if (req.method !== "POST") return json(405, { ok: false, error: "POST only" });

  const URL_ = Deno.env.get("SUPABASE_URL")!;
  const SRK = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
  const admin = createClient(URL_, SRK, { auth: { persistSession: false } });
  const auth = req.headers.get("Authorization") || "";
  const bearer = auth.replace(/^Bearer\s+/i, "");
  let ownerId: string | null = null;
  let user: Db = admin;
  const isService = !!bearer && bearer === SRK;
  if (isService) {
    // cron: the site owner for single actions; "sync" walks every planner (264)
    const { data } = await admin.from("profiles").select("id").eq("is_owner", true).maybeSingle();
    ownerId = data?.id || null;
  } else if (bearer) {
    user = createClient(URL_, Deno.env.get("SUPABASE_ANON_KEY")!, { global: { headers: { Authorization: auth } }, auth: { persistSession: false } });
    const { data: { user: u } } = await user.auth.getUser();
    if (u) {
      const { data: p } = await admin.from("profiles").select("id,role,deleted_at").eq("id", u.id).maybeSingle();
      // Every admin has a planner (264). It is created on first use.
      if (p && !p.deleted_at && ["master_admin", "sub_admin"].includes(p.role)) ownerId = u.id;
    }
  }
  if (!ownerId) return json(401, { ok: false, error: "unauthorized" });
  if (!isService) await ensurePlanner(admin, ownerId);
  const me = await useOwner(admin, ownerId);

  const body = await req.json().catch(() => ({}));
  const action = String(body.action || "");
  const { data: meA } = await admin.from("actors").select("display_name").eq("user_id", ownerId).is("deleted_at", null).limit(1);
  const meName: string | null = meA?.[0]?.display_name || null;
  const isSiteOwner = !!me?.is_owner;
  const ctx: AdapterCtx = { user, admin, isSiteOwner, meName };
  // Every change (and a sync) ends by copying the site owner's blocks to JSD
  // Ops. It never fails the request: its outcome rides along as jsd_mirror.
  const WRITES = new Set(["sync", "series_save", "series_delete", "google_push", "set_outcome", "assign", "unassign", "reorder", "move",
    "update_task", "complete", "set_estimate"]);
  // deno-lint-ignore no-explicit-any
  const reply = async (status: number, out: any) => {
    if (status === 200 && WRITES.has(action) && out?.ok !== false) out.jsd_mirror = await pushMirror(admin, ownerId!, isSiteOwner);
    return json(status, out);
  };
  const now = () => new Date().toISOString();

  try {
    switch (action) {
      case "status": {
        const [{ data: prof }, { data: cals }, { data: series }] = await Promise.all([
          admin.from("planner_profiles").select("*").eq("owner_user_id", ownerId).maybeSingle(),
          admin.from("planner_calendars").select("calendar_id,label,bucket,color,sort,kind").eq("owner_user_id", ownerId).order("sort"),
          admin.from("planner_block_series").select("*").eq("owner_user_id", ownerId).eq("active", true).order("created_at"),
        ]);
        const adapters = Object.fromEntries(Object.values(ADAPTERS).map((a) => [a.source, { label: a.label, ...a.status(ctx) }]));
        // `state` keeps the 258 shape the page already reads (last_sync_*, google_account).
        return json(200, { ok: true, me_name: meName, me_email: me?.email || null, is_site_owner: !!me?.is_owner,
          google_configured: G.configured(), google_mode: G.mode(), oauth_client_ready: G.oauthClientReady(),
          setup_step: prof?.setup_step || "blocks", state: prof, calendars: cals, series: series || [], adapters, planner_keys: core.PLANNER_KEYS });
      }
      case "sync": {
        const fromDays = Math.max(-60, Math.min(0, Number(body.from_days ?? -7)));
        const toDays = Math.max(1, Math.min(180, Number(body.to_days ?? 35)));
        if (isService) {
          // Every planner, one after another, each with its own Google account.
          const { data: profs } = await admin.from("planner_profiles").select("owner_user_id");
          const results: Record<string, unknown> = {};
          for (const p of profs || []) {
            try {
              const pp = await useOwner(admin, p.owner_user_id);
              const pctx: AdapterCtx = { user: admin, admin, isSiteOwner: !!pp?.is_owner, meName: null };
              const r: any = await sync(admin, pctx, p.owner_user_id, fromDays, toDays, String(body.trigger || "service"));
              const mirror: any = await pushMirror(admin, p.owner_user_id, !!pp?.is_owner);
              results[p.owner_user_id] = { status: r.status, google: r.google !== false, errors: (r.errors || []).length, jsd_mirror: mirror.ok ? (mirror.skipped ? "skipped" : "ok") : mirror.error };
            } catch (e) { results[p.owner_user_id] = { status: "failed", error: (e as Error).message }; }
          }
          return json(200, { ok: true, planners: results });
        }
        return reply(200, await sync(admin, ctx, ownerId, fromDays, toDays, "planner"));
      }
      case "setup_step": {
        const step = String(body.step || "");
        if (!["blocks", "tasks", "google", "done"].includes(step)) throw new Error("unknown step");
        const patch: Record<string, unknown> = { setup_step: step };
        if (step === "done" && body.skipped_google) patch.google_skipped_at = now();
        const { error } = await admin.from("planner_profiles").update(patch).eq("owner_user_id", ownerId);
        if (error) throw new Error(error.message);
        return json(200, { ok: true, setup_step: step });
      }
      case "series_save": {
        const v = core.validateSeries(body.series || {});
        const id = body.series?.id ? String(body.series.id) : null;
        if (id) {
          const { data: cur } = await admin.from("planner_block_series").select("*").eq("id", id).eq("owner_user_id", ownerId).maybeSingle();
          if (!cur) throw new core.PlannerRefusal("no_series", "That block is not yours");
          // On Google, Google is its home: change it there, never from here.
          if (cur.google_event_id) throw new core.PlannerRefusal("on_google", "This block lives in your Google Calendar now - change it there");
          const { error } = await admin.from("planner_block_series").update({ ...v, planner_key: core.slugKey(v.title), updated_at: now() }).eq("id", id);
          if (error) throw new Error(error.message);
        } else {
          const { error } = await admin.from("planner_block_series").insert({ ...v, planner_key: core.slugKey(v.title), owner_user_id: ownerId, starts_on: core.nyDate(new Date()) });
          if (error) throw new Error(error.message);
        }
        const local = await materializeLocal(admin, ownerId, new Date());
        return reply(200, { ok: true, local });
      }
      case "series_delete": {
        const { data: cur } = await admin.from("planner_block_series").select("*").eq("id", String(body.id || "")).eq("owner_user_id", ownerId).maybeSingle();
        if (!cur) throw new core.PlannerRefusal("no_series", "That block is not yours");
        if (cur.google_event_id) throw new core.PlannerRefusal("on_google", "This block lives in your Google Calendar now - delete it there");
        // Retired, not deleted: past instances keep pointing at it (history).
        const { error } = await admin.from("planner_block_series").update({ active: false, updated_at: now() }).eq("id", cur.id);
        if (error) throw new Error(error.message);
        return reply(200, { ok: true, local: await materializeLocal(admin, ownerId, new Date()) });
      }
      case "google_push": {
        // Put this person's planner-only series on their own Google Calendar.
        // Explicit button press only; one recurring event per series.
        if (!G.configured()) throw new core.PlannerRefusal("not_connected", "Connect Google first");
        const calendarId = me?.is_owner ? null : String(me?.email || "");
        if (!calendarId) throw new core.PlannerRefusal("owner_has_calendars", "Your blocks already come from your Google calendars - add planner_key to an event there");
        const { data: list } = await admin.from("planner_block_series").select("*").eq("owner_user_id", ownerId).eq("active", true).is("google_event_id", null);
        const today = core.nyDate(new Date());
        const pushed: string[] = [], errors: string[] = [];
        for (const s of list || []) {
          try {
            const ev = await G.insertSeriesEvent(calendarId, core.seriesEventBody(s, today));
            await admin.from("planner_block_series").update({ google_calendar_id: calendarId, google_event_id: ev.id, google_pushed_at: now() }).eq("id", s.id);
            pushed.push(s.title);
          } catch (e) { errors.push(`${s.title}: ${(e as Error).message}`); if (e instanceof core.PlannerRefusal) break; }
        }
        const r: any = await sync(admin, ctx, ownerId, -7, 35, "google_push");
        return reply(200, { ok: !errors.length, pushed, errors, error: errors[0], sync: { status: r.status, adopted: r.adopted } });
      }
      case "set_outcome": {
        // "Worked on in this block, not finished": closes the task out of this
        // block. The link stays as history with its minutes (the time log); the
        // task is open and unplanned again. `minutes` saves the log with it.
        const outcome = body.outcome === "worked" ? "worked" : null;
        const patch: Record<string, unknown> = { outcome, outcome_at: outcome ? now() : null };
        if (body.minutes != null && body.minutes !== "") patch.est_minutes = checkMinutes(body.minutes);
        const { data, error } = await admin.from("planner_block_tasks").update(patch)
          .eq("id", String(body.link_id || "")).eq("owner_user_id", ownerId).select("id,block_gcal_event_id,outcome,est_minutes");
        if (error) throw new Error(error.message);
        if (!data?.length) throw new core.PlannerRefusal("no_link", "That task is not in a block of yours");
        return reply(200, { ok: true, link: data[0], gcal: await rewriteBlocks(admin, ctx, ownerId, [data[0].block_gcal_event_id]) });
      }
      case "tasks": {
        const a = adapterFor(String(body.source || "comewith"));
        const st = a.status(ctx);
        if (!st.available) return json(200, { ok: true, source: a.source, available: false, reason: st.reason, tasks: [] });
        return json(200, { ok: true, source: a.source, available: true, tasks: await a.list(ctx) });
      }
      case "assign": {
        const block = await ownedBlock(admin, ownerId, body.block_id, true);
        const items: { source: string; task_id: string }[] = Array.isArray(body.items) ? body.items.slice(0, 100) : [];
        if (!items.length) throw new Error("Nothing to add");
        let pos = await nextPosition(admin, block.gcal_event_id);
        const rows: any[] = [];
        const bySource = new Map<string, string[]>();
        items.forEach((it) => { const s = String(it.source); (bySource.get(s) || bySource.set(s, []).get(s)!).push(String(it.task_id)); });
        for (const [src, ids] of bySource) {
          const a = adapterFor(src);
          const st = a.status(ctx);
          if (!st.available) throw new AdapterUnavailable(st.reason || `${a.label} is unavailable`);
          const found = await a.get(ctx, ids);
          const fmap = new Map(found.map((t) => [t.id, t]));
          for (const id of ids) {
            const t = fmap.get(id);
            if (!t) throw new Error(`Task ${id} not found in ${a.label}`);
            rows.push({ block_gcal_event_id: block.gcal_event_id, task_source: src, task_id: id, position: pos++, task_title_cache: t.title, owner_user_id: ownerId });
          }
        }
        const { data: ins, error } = await admin.from("planner_block_tasks")
          .upsert(rows, { onConflict: "block_gcal_event_id,task_source,task_id", ignoreDuplicates: true }).select("*");
        if (error) throw new Error(error.message);
        await reopenClosed(admin, ownerId, block.gcal_event_id, rows);
        const gcal = await rewriteBlocks(admin, ctx, ownerId, [block.gcal_event_id]);
        return reply(200, { ok: true, added: ins || [], already_there: rows.length - (ins || []).length, gcal });
      }
      case "unassign": {
        const { data: link } = await admin.from("planner_block_tasks").select("*").eq("id", body.link_id).eq("owner_user_id", ownerId).maybeSingle();
        if (!link) throw new core.PlannerRefusal("no_link", "That task is not in a block of yours");
        await ownedBlock(admin, ownerId, link.block_gcal_event_id);
        const { error } = await admin.from("planner_block_tasks").delete().eq("id", link.id);
        if (error) throw new Error(error.message);
        return reply(200, { ok: true, removed: link.id, gcal: await rewriteBlocks(admin, ctx, ownerId, [link.block_gcal_event_id]) });
      }
      case "reorder": {
        const block = await ownedBlock(admin, ownerId, body.block_id);
        const order: string[] = Array.isArray(body.link_ids) ? body.link_ids.map(String) : [];
        const { data: links } = await admin.from("planner_block_tasks").select("id").eq("block_gcal_event_id", block.gcal_event_id);
        const have = new Set((links || []).map((l: any) => l.id));
        if (order.length !== have.size || !order.every((id) => have.has(id))) throw new Error("Order does not match the block's tasks - reload and try again");
        for (let i = 0; i < order.length; i++) await admin.from("planner_block_tasks").update({ position: i }).eq("id", order[i]);
        return reply(200, { ok: true, gcal: await rewriteBlocks(admin, ctx, ownerId, [block.gcal_event_id]) });
      }
      case "move": {
        // Carryover / re-home. Always an explicit request - nothing auto-moves.
        const target = await ownedBlock(admin, ownerId, body.to_block_id, true);
        const ids: string[] = Array.isArray(body.link_ids) ? body.link_ids.map(String) : [];
        const { data: links } = await admin.from("planner_block_tasks").select("*").in("id", ids).eq("owner_user_id", ownerId);
        if (!links?.length) throw new Error("Nothing to move");
        const { data: targetLinks } = await admin.from("planner_block_tasks").select("task_source,task_id").eq("block_gcal_event_id", target.gcal_event_id);
        const inTarget = new Set((targetLinks || []).map((l: any) => `${l.task_source}:${l.task_id}`));
        let pos = await nextPosition(admin, target.gcal_event_id);
        const touched = new Set<string>([target.gcal_event_id]);
        let moved = 0, merged = 0;
        for (const l of links) {
          touched.add(l.block_gcal_event_id);
          if (l.block_gcal_event_id === target.gcal_event_id) continue;
          if (l.outcome === "worked") {
            // Worked on here: keep this block in the task's history and ADD it to
            // the target, so the count of blocks it took stays true (264). Its
            // minutes stay here too: the next block starts a fresh log.
            if (!inTarget.has(`${l.task_source}:${l.task_id}`)) {
              await admin.from("planner_block_tasks").insert({ block_gcal_event_id: target.gcal_event_id, task_source: l.task_source, task_id: l.task_id,
                position: pos++, task_title_cache: l.task_title_cache, owner_user_id: ownerId });
              inTarget.add(`${l.task_source}:${l.task_id}`);
            }
            moved++;
          } else if (inTarget.has(`${l.task_source}:${l.task_id}`)) {
            await admin.from("planner_block_tasks").delete().eq("id", l.id); merged++;
          } else {
            await admin.from("planner_block_tasks").update({ block_gcal_event_id: target.gcal_event_id, position: pos++, completed_at: null }).eq("id", l.id); moved++;
          }
        }
        await reopenClosed(admin, ownerId, target.gcal_event_id, links.filter((l: any) => l.block_gcal_event_id !== target.gcal_event_id));
        return reply(200, { ok: true, moved, merged, gcal: await rewriteBlocks(admin, ctx, ownerId, [...touched]) });
      }
      case "update_task": {
        const a = adapterFor(String(body.source));
        const t = await a.update(ctx, String(body.task_id), body.patch || {});
        const blocks = await blocksHoldingTask(admin, ownerId, a.source, t.id);
        return reply(200, { ok: true, task: t, gcal: await rewriteBlocks(admin, ctx, ownerId, blocks) });
      }
      case "complete": {
        const a = adapterFor(String(body.source));
        const done = body.done !== false;
        const t = await a.setDone(ctx, String(body.task_id), done);
        if (done) {
          if (body.link_id) await admin.from("planner_block_tasks").update({ completed_at: now() }).eq("id", body.link_id).eq("owner_user_id", ownerId).is("completed_at", null);
        } else {
          await admin.from("planner_block_tasks").update({ completed_at: null }).eq("owner_user_id", ownerId).eq("task_source", a.source).eq("task_id", t.id);
        }
        const blocks = await blocksHoldingTask(admin, ownerId, a.source, t.id);
        return reply(200, { ok: true, task: t, gcal: await rewriteBlocks(admin, ctx, ownerId, blocks) });
      }
      case "set_estimate": {
        const m = body.minutes == null || body.minutes === "" ? null : checkMinutes(body.minutes);
        const { data, error } = await admin.from("planner_block_tasks").update({ est_minutes: m }).eq("id", body.link_id).eq("owner_user_id", ownerId).select("id,est_minutes");
        if (error) throw new Error(error.message);
        if (!data?.length) throw new core.PlannerRefusal("no_link", "That task is not in a block of yours");
        return reply(200, { ok: true, link: data[0] });
      }
      case "write_block": {
        const block = await ownedBlock(admin, ownerId, body.block_id);
        return reply(200, { ok: true, gcal: await rewriteBlocks(admin, ctx, ownerId, [block.gcal_event_id]) });
      }
      case "guard_check": {
        // Exercises the same allowlist every write passes through (e2e test).
        if (!G.allowed(body.calendar_id)) throw new core.PlannerRefusal("calendar_not_allowed", `Refused: calendar ${String(body.calendar_id)} is not one this planner may use`);
        return json(200, { ok: true, allowed: true, calendar_id: body.calendar_id });
      }
      default:
        return json(400, { ok: false, error: `unknown action: ${action}` });
    }
  } catch (e) {
    if (e instanceof core.PlannerRefusal) return json(403, { ok: false, refused: true, code: e.code, error: e.message });
    if (e instanceof AdapterUnavailable) return json(409, { ok: false, unavailable: true, error: e.message });
    if (e instanceof G.NotConfigured) return json(200, { ok: false, not_configured: true, error: e.message });
    return json(400, { ok: false, error: (e as Error).message });
  }
});
