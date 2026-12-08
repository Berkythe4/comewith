// block-planner / adapters.ts — where tasks live.
//
// The planner never stores a task. It stores (task_source, task_id) and asks an
// adapter for everything else, and every edit / completion goes back through
// the adapter to the table the task lives in. A third source (FFBJ's own
// scheduler) is one more object in ADAPTERS — no schema change: task_source is
// free text checked only for shape (258). jsdops reads JSD Ops' own project
// over its planner link (2026-12-08).

// deno-lint-ignore no-explicit-any
type Db = any;

export interface PlannerTask {
  source: string;
  id: string;
  title: string;
  notes: string | null;
  due: string | null;          // YYYY-MM-DD
  priority: string | null;     // high | medium | low | null
  status: string;
  done: boolean;
  project: string;             // chip: CW, CWR, DI, CWC, FFBJ, JSD ...
  owners: string[];            // display names of assignees
  context: string | null;      // event / station the task hangs off
  url: string | null;
  updated_at: string | null;
}

export interface TaskPatch { title?: string; notes?: string | null; due?: string | null; priority?: string | null }

// isSiteOwner / meName: whose planner this is (JSD tasks are the site owner's
// only) and their Come With name (so "mine" matches across sources).
export interface AdapterCtx { user: Db; admin: Db; isSiteOwner?: boolean; meName?: string | null }

export interface TaskAdapter {
  source: string;
  label: string;
  status(ctx?: AdapterCtx): { available: boolean; reason?: string };
  list(ctx: AdapterCtx): Promise<PlannerTask[]>;
  get(ctx: AdapterCtx, ids: string[], asAdmin?: boolean): Promise<PlannerTask[]>;
  update(ctx: AdapterCtx, id: string, patch: TaskPatch): Promise<PlannerTask>;
  setDone(ctx: AdapterCtx, id: string, done: boolean): Promise<PlannerTask>;
}

export class AdapterUnavailable extends Error {}

// ---------------------------------------------------------------------------
// Come With — public.tasks (status todo/doing/blocked/done).
// Reads/writes for a person go through THEIR client, so RLS and audit_log
// apply exactly as in the dashboard. Only the cron checklist refresh reads as
// admin (asAdmin), and it never writes a task.
// ---------------------------------------------------------------------------
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const CW_SELECT = "id,title,description,status,priority,due_date,pillar,station_id,link_url,updated_at," +
  "event:events(name,series),station:sc_playlists(station_no,name),task_assignments(role,actor:actors(display_name))";
const DONE_WINDOW_DAYS = 30;
const PRIORITIES = new Set(["high", "medium", "low"]);

// Project chip. Derived from data the task already carries; never guessed from
// free text except an explicit FFBJ / Frick Frack in the title.
// deno-lint-ignore no-explicit-any
export function cwProject(t: any): string {
  const series = t.event?.series || "";
  // An explicit bucket wins (259 seeded jsd / ffbj roadmap tasks).
  if (t.pillar === "jsd") return "JSD";
  if (t.pillar === "ffbj") return "FFBJ";
  // The event a task hangs off outranks its title: "Venue - Confirm Signal /
  // Frick Frack" is a Dance Infusion task that merely names the bar operator.
  if (!t.event && /\b(ffbj|frick frack)\b/i.test(t.title || "")) return "FFBJ";
  if (series === "Come With Consulting") return "CWC";
  if (series === "Dance Infusion" || t.pillar === "dance_infusion") return "DI";
  if (t.station_id || t.pillar === "radio") return "CWR";
  return "CW";
}
// deno-lint-ignore no-explicit-any
export function cwNormalize(t: any): PlannerTask {
  const owners = [...new Set((t.task_assignments || []).map((a: any) => a.actor?.display_name).filter(Boolean))] as string[];
  const ctx = t.event?.name || (t.station ? `SHOW ${t.station.station_no}${t.station.name ? " · " + t.station.name : ""}` : null);
  return {
    source: "comewith", id: t.id, title: t.title, notes: t.description ?? null, due: t.due_date ?? null,
    priority: t.priority ?? null, status: t.status, done: t.status === "done", project: cwProject(t),
    owners, context: ctx, url: t.link_url || null, updated_at: t.updated_at || null,
  };
}
export function validatePatch(p: TaskPatch): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  if ("title" in p) {
    const s = String(p.title ?? "").trim();
    if (!s) throw new Error("A task needs a title");
    if (s.length > 300) throw new Error("Title is over 300 characters");
    out.title = s;
  }
  if ("notes" in p) out.description = p.notes == null || String(p.notes).trim() === "" ? null : String(p.notes);
  if ("due" in p) {
    if (p.due != null && p.due !== "" && !/^\d{4}-\d{2}-\d{2}$/.test(String(p.due))) throw new Error("Due date must be YYYY-MM-DD");
    out.due_date = p.due || null;
  }
  if ("priority" in p) {
    if (p.priority != null && p.priority !== "" && !PRIORITIES.has(String(p.priority))) throw new Error("Priority must be high, medium or low");
    out.priority = p.priority || null;
  }
  if (!Object.keys(out).length) throw new Error("Nothing to change");
  return out;
}

async function pagedTasks(db: Db, build: (q: Db) => Db): Promise<any[]> {
  const out: any[] = [];
  for (let from = 0; ; from += 1000) {
    const r = await build(db.from("tasks").select(CW_SELECT)).order("id").range(from, from + 999);
    if (r.error) throw new Error(r.error.message);
    out.push(...(r.data || []));
    if (!r.data || r.data.length < 1000) return out;
  }
}

export const comewithAdapter: TaskAdapter = {
  source: "comewith",
  label: "Come With",
  status: () => ({ available: true }),
  async list(ctx) {
    const since = new Date(Date.now() - DONE_WINDOW_DAYS * 864e5).toISOString();
    const rows = await pagedTasks(ctx.user, (q) => q.is("deleted_at", null).or(`status.neq.done,updated_at.gte.${since}`));
    return rows.map(cwNormalize);
  },
  async get(ctx, ids, asAdmin = false) {
    const ok = ids.filter((i) => UUID_RE.test(i));
    if (!ok.length) return [];
    const out: PlannerTask[] = [];
    for (let i = 0; i < ok.length; i += 150) {
      const r = await (asAdmin ? ctx.admin : ctx.user).from("tasks").select(CW_SELECT).in("id", ok.slice(i, i + 150));
      if (r.error) throw new Error(r.error.message);
      out.push(...(r.data || []).map(cwNormalize));
    }
    return out;
  },
  async update(ctx, id, patch) {
    if (!UUID_RE.test(id)) throw new Error("Not a Come With task id");
    const r = await ctx.user.from("tasks").update(validatePatch(patch)).eq("id", id).is("deleted_at", null).select(CW_SELECT);
    if (r.error) throw new Error(r.error.message);
    if (!r.data?.length) throw new Error("Task not found, deleted, or not editable by you");
    return cwNormalize(r.data[0]);
  },
  async setDone(ctx, id, done) {
    if (!UUID_RE.test(id)) throw new Error("Not a Come With task id");
    // Re-opening goes back to 'todo': the planner does not know whether it was
    // 'doing' or 'blocked' before, and 'todo' is the honest default.
    const r = await ctx.user.from("tasks").update({ status: done ? "done" : "todo" }).eq("id", id).is("deleted_at", null).select(CW_SELECT);
    if (r.error) throw new Error(r.error.message);
    if (!r.data?.length) throw new Error("Task not found, deleted, or not editable by you");
    return cwNormalize(r.data[0]);
  },
};

// ---------------------------------------------------------------------------
// JSD Ops — core.task in JSD's own Supabase project (2026-12-08, Keith).
// Reached through JSD's planner link: five public.jsd_planner_* functions in
// JSD's project, called with JSD's PUBLIC key plus a planner key that JSD
// issued for ONE person (Keith). JSD stores only the key's SHA-256; the key
// lives only in this project's secrets (JSD_OPS_PLANNER_KEY). Every edit and
// completion runs in JSD as Keith, through JSD's own task functions and log.
// Only the site owner's planner may use it: the key is his JSD login, so
// nobody else's planner may read or write JSD tasks with it.
// Secrets (all three, or the adapter reports "not linked"):
//   JSD_OPS_URL, JSD_OPS_PUBLISHABLE_KEY (public by design), JSD_OPS_PLANNER_KEY.
// ---------------------------------------------------------------------------
export interface JsdConfig { url: string; publishableKey: string; plannerKey: string }
let jsdOverride: JsdConfig | null | undefined;
/** Tests only: set (or clear with undefined) the JSD connection instead of reading secrets. */
export function setJsdConfig(c: JsdConfig | null | undefined) { jsdOverride = c; }
export function jsdConfig(): JsdConfig | null {
  // deno-lint-ignore no-explicit-any
  const env = (globalThis as any).Deno?.env;
  const c = jsdOverride !== undefined ? jsdOverride
    : { url: env?.get("JSD_OPS_URL"), publishableKey: env?.get("JSD_OPS_PUBLISHABLE_KEY"), plannerKey: env?.get("JSD_OPS_PLANNER_KEY") };
  return c && c.url && c.publishableKey && c.plannerKey ? { ...c, url: String(c.url).replace(/\/+$/, "") } : null;
}
const JSD_APP = "https://jsd-ops.netlify.app";
const JSD_NOT_LINKED = "JSD Ops is not linked to this planner yet (JSD_OPS_* secrets not set).";
const JSD_OWNER_ONLY = "JSD tasks are linked to Keith's planner only.";
const JSD_ID_RE = /^\d{1,18}$/;

/** POST to one of JSD's planner-link functions. Errors carry JSD's own message. */
export async function jsdRpc(fn: string, args: Record<string, unknown>): Promise<any> {
  const c = jsdConfig();
  if (!c) throw new AdapterUnavailable(JSD_NOT_LINKED);
  const r = await fetch(`${c.url}/rest/v1/rpc/${fn}`, {
    method: "POST",
    headers: { "Content-Type": "application/json", apikey: c.publishableKey, Authorization: `Bearer ${c.publishableKey}` },
    body: JSON.stringify({ p_key: c.plannerKey, ...args }),
    signal: AbortSignal.timeout(15000),
  });
  const text = await r.text();
  let j: any = null;
  try { j = text ? JSON.parse(text) : null; } catch { /* not JSON */ }
  if (!r.ok) throw new Error(`JSD Ops: ${j?.message || text.slice(0, 200) || `HTTP ${r.status}`}`);
  return j;
}

// JSD's planner_task_json -> PlannerTask. JSD names people by their People
// record ("Keith Berkman"); the planner's "mine" filter compares owners with the
// Come With name, so the linked person's JSD name is shown as their Come With one.
// deno-lint-ignore no-explicit-any
export function jsdNormalize(t: any, jsdMe: string | null, cwMe: string | null): PlannerTask {
  const owners = [...new Set(((t.owners || []) as string[]).map((o) => (jsdMe && cwMe && o === jsdMe ? cwMe : o)).filter(Boolean))];
  return {
    source: "jsdops", id: String(t.id), title: t.title, notes: t.notes ?? null, due: t.due ?? null, priority: t.priority ?? null,
    status: t.status, done: !!t.done, project: "JSD", owners, context: t.context ?? null,
    url: t.url || `${JSD_APP}/#/tasks`, updated_at: t.updated_at ?? null,
  };
}

export const jsdopsAdapter: TaskAdapter = {
  source: "jsdops",
  label: "JSD Ops",
  status(ctx?: AdapterCtx) {
    if (!jsdConfig()) return { available: false, reason: JSD_NOT_LINKED };
    if (ctx && ctx.isSiteOwner === false) return { available: false, reason: JSD_OWNER_ONLY };
    return { available: true };
  },
  async list(ctx) {
    if (ctx.isSiteOwner === false) throw new AdapterUnavailable(JSD_OWNER_ONLY);
    const r = await jsdRpc("jsd_planner_tasks", {});
    return (r?.tasks || []).map((t: any) => jsdNormalize(t, r?.me ?? null, ctx.meName ?? null));
  },
  async get(ctx, ids) {
    if (ctx.isSiteOwner === false) throw new AdapterUnavailable(JSD_OWNER_ONLY);
    const ok = ids.filter((i) => JSD_ID_RE.test(i));
    if (!ok.length) return [];
    const r = await jsdRpc("jsd_planner_tasks", { p_ids: ok });
    return (r?.tasks || []).map((t: any) => jsdNormalize(t, r?.me ?? null, ctx.meName ?? null));
  },
  async update(ctx, id, patch) {
    if (ctx.isSiteOwner === false) throw new AdapterUnavailable(JSD_OWNER_ONLY);
    if (!JSD_ID_RE.test(id)) throw new Error("Not a JSD task id");
    validatePatch(patch); // same rules as a Come With task; JSD checks again
    const r = await jsdRpc("jsd_planner_task_update", { p_id: id, p_patch: patch });
    return jsdNormalize(r.task, null, null);
  },
  async setDone(ctx, id, done) {
    if (ctx.isSiteOwner === false) throw new AdapterUnavailable(JSD_OWNER_ONLY);
    if (!JSD_ID_RE.test(id)) throw new Error("Not a JSD task id");
    const r = await jsdRpc("jsd_planner_task_done", { p_id: id, p_done: done });
    return jsdNormalize(r.task, null, null);
  },
};

export const ADAPTERS: Record<string, TaskAdapter> = {
  comewith: comewithAdapter,
  jsdops: jsdopsAdapter,
};
export function adapterFor(source: string): TaskAdapter {
  const a = ADAPTERS[source];
  if (!a) throw new Error(`Unknown task source: ${source}`);
  return a;
}
