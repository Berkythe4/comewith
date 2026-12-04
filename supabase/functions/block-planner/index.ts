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
//   * task adapters — comewith (public.tasks) | jsdops (stubbed, flagged).
//
// Auth: service-role bearer (cron) OR the planner owner's JWT. The planner is
// per-owner: an admin who owns no planner calendars gets 403, not someone
// else's calendar.
//
// Google not configured (no GOOGLE_SA_JSON) = documented no-op: sync reports
// not_configured, writes are stored as "pending" and go out on the first sync
// after the key is set (the checklist reconcile catches them up).

import { createClient } from "npm:@supabase/supabase-js@2";
import * as core from "./core.ts";
import * as G from "./google.ts";
import { ADAPTERS, adapterFor, AdapterUnavailable, type AdapterCtx } from "./adapters.ts";
import { rewriteBlocks, sync } from "./engine.ts";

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
  core.assertWritable(data.calendar_id);
  return data;
}
async function blocksHoldingTask(admin: Db, ownerId: string, source: string, taskId: string): Promise<string[]> {
  const { data } = await admin.from("planner_block_tasks").select("block_gcal_event_id").eq("owner_user_id", ownerId).eq("task_source", source).eq("task_id", taskId);
  return (data || []).map((l: any) => l.block_gcal_event_id);
}
async function nextPosition(admin: Db, blockId: string): Promise<number> {
  const { data } = await admin.from("planner_block_tasks").select("position").eq("block_gcal_event_id", blockId).order("position", { ascending: false }).limit(1);
  return data && data.length ? data[0].position + 1 : 0;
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
  // Keith's Google sign-in (260), if he has connected: read from vault per request.
  { const { data: rt } = await admin.rpc("planner_google_refresh_token"); G.setOAuthRefreshToken(rt || null); }
  if (isService) {
    const { data } = await admin.from("profiles").select("id").eq("is_owner", true).maybeSingle();
    ownerId = data?.id || null;
  } else if (bearer) {
    user = createClient(URL_, Deno.env.get("SUPABASE_ANON_KEY")!, { global: { headers: { Authorization: auth } }, auth: { persistSession: false } });
    const { data: { user: u } } = await user.auth.getUser();
    if (u) {
      const { data: p } = await admin.from("profiles").select("id,role,deleted_at").eq("id", u.id).maybeSingle();
      if (p && !p.deleted_at && ["master_admin", "sub_admin"].includes(p.role)) {
        const { count } = await admin.from("planner_calendars").select("calendar_id", { count: "exact", head: true }).eq("owner_user_id", u.id);
        if (!count) return json(403, { ok: false, error: "The Block Planner is not set up for this account." });
        ownerId = u.id;
      }
    }
  }
  if (!ownerId) return json(401, { ok: false, error: "unauthorized" });

  const body = await req.json().catch(() => ({}));
  const action = String(body.action || "");
  const ctx: AdapterCtx = { user, admin };
  const now = () => new Date().toISOString();

  try {
    switch (action) {
      case "status": {
        const [{ data: st }, { data: cals }] = await Promise.all([
          admin.from("planner_state").select("*").eq("id", true).maybeSingle(),
          admin.from("planner_calendars").select("calendar_id,label,bucket,color,sort").eq("owner_user_id", ownerId).order("sort"),
        ]);
        const adapters = Object.fromEntries(Object.values(ADAPTERS).map((a) => [a.source, { label: a.label, ...a.status() }]));
        const { data: meA } = await admin.from("actors").select("display_name").eq("user_id", ownerId).is("deleted_at", null).limit(1);
        return json(200, { ok: true, me_name: meA?.[0]?.display_name || null, google_configured: G.configured(),
          google_mode: G.mode(), oauth_client_ready: G.oauthClientReady(), delegated: !!Deno.env.get("GOOGLE_SA_SUBJECT"), state: st, calendars: cals, adapters, planner_keys: core.PLANNER_KEYS });
      }
      case "sync": {
        const fromDays = Math.max(-60, Math.min(0, Number(body.from_days ?? -7)));
        const toDays = Math.max(1, Math.min(180, Number(body.to_days ?? 35)));
        return json(200, await sync(admin, ctx, ownerId, fromDays, toDays, isService ? String(body.trigger || "service") : "planner"));
      }
      case "tasks": {
        const a = adapterFor(String(body.source || "comewith"));
        const st = a.status();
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
          const st = a.status();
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
        const gcal = await rewriteBlocks(admin, ctx, ownerId, [block.gcal_event_id]);
        return json(200, { ok: true, added: ins || [], already_there: rows.length - (ins || []).length, gcal });
      }
      case "unassign": {
        const { data: link } = await admin.from("planner_block_tasks").select("*").eq("id", body.link_id).eq("owner_user_id", ownerId).maybeSingle();
        if (!link) throw new core.PlannerRefusal("no_link", "That task is not in a block of yours");
        await ownedBlock(admin, ownerId, link.block_gcal_event_id);
        const { error } = await admin.from("planner_block_tasks").delete().eq("id", link.id);
        if (error) throw new Error(error.message);
        return json(200, { ok: true, removed: link.id, gcal: await rewriteBlocks(admin, ctx, ownerId, [link.block_gcal_event_id]) });
      }
      case "reorder": {
        const block = await ownedBlock(admin, ownerId, body.block_id);
        const order: string[] = Array.isArray(body.link_ids) ? body.link_ids.map(String) : [];
        const { data: links } = await admin.from("planner_block_tasks").select("id").eq("block_gcal_event_id", block.gcal_event_id);
        const have = new Set((links || []).map((l: any) => l.id));
        if (order.length !== have.size || !order.every((id) => have.has(id))) throw new Error("Order does not match the block's tasks - reload and try again");
        for (let i = 0; i < order.length; i++) await admin.from("planner_block_tasks").update({ position: i }).eq("id", order[i]);
        return json(200, { ok: true, gcal: await rewriteBlocks(admin, ctx, ownerId, [block.gcal_event_id]) });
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
          if (inTarget.has(`${l.task_source}:${l.task_id}`)) {
            await admin.from("planner_block_tasks").delete().eq("id", l.id); merged++;
          } else {
            await admin.from("planner_block_tasks").update({ block_gcal_event_id: target.gcal_event_id, position: pos++, completed_at: null }).eq("id", l.id); moved++;
          }
        }
        return json(200, { ok: true, moved, merged, gcal: await rewriteBlocks(admin, ctx, ownerId, [...touched]) });
      }
      case "update_task": {
        const a = adapterFor(String(body.source));
        const t = await a.update(ctx, String(body.task_id), body.patch || {});
        const blocks = await blocksHoldingTask(admin, ownerId, a.source, t.id);
        return json(200, { ok: true, task: t, gcal: await rewriteBlocks(admin, ctx, ownerId, blocks) });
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
        return json(200, { ok: true, task: t, gcal: await rewriteBlocks(admin, ctx, ownerId, blocks) });
      }
      case "set_estimate": {
        const m = body.minutes == null || body.minutes === "" ? null : Math.round(Number(body.minutes));
        if (m != null && (!Number.isFinite(m) || m < 1 || m > 1440)) throw new Error("Estimate must be 1-1440 minutes");
        const { data, error } = await admin.from("planner_block_tasks").update({ est_minutes: m }).eq("id", body.link_id).eq("owner_user_id", ownerId).select("id,est_minutes");
        if (error) throw new Error(error.message);
        if (!data?.length) throw new core.PlannerRefusal("no_link", "That task is not in a block of yours");
        return json(200, { ok: true, link: data[0] });
      }
      case "write_block": {
        const block = await ownedBlock(admin, ownerId, body.block_id);
        return json(200, { ok: true, gcal: await rewriteBlocks(admin, ctx, ownerId, [block.gcal_event_id]) });
      }
      case "guard_check": {
        // Exercises the same allowlist every write passes through (e2e test).
        core.assertWritable(body.calendar_id);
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
