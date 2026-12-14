// Integration: sync + checklist write-back against an in-memory database and a
// fake Google Calendar.   node --test supabase/functions/block-planner/
//
// Proves the rules the e2e list asks for without touching Google:
//   * a moved instance keeps its id and gets new times (moved_from recorded)
//   * a deleted / cancelled instance is FLAGGED, and its tasks are kept
//   * a missing instance is asked about individually before being called deleted
//   * the checklist is written to that INSTANCE only, description only, and
//     re-running the sync writes nothing (idempotent)
//   * a block on a calendar off the allowlist is refused before any request
//   * no Google key = documented no-op, writes recorded as pending

import { test } from "node:test";
import assert from "node:assert/strict";
import * as G from "./google.ts";
import { sync, rewriteBlocks, materializeLocal, adoptPushed, PENDING } from "./engine.ts";
import * as core from "./core.ts";

// ---- in-memory supabase-js subset ------------------------------------------------
function fakeDb(seed: Record<string, any[]>) {
  const T: Record<string, any[]> = JSON.parse(JSON.stringify(seed));
  const pk: Record<string, string> = { planner_blocks: "gcal_event_id", planner_block_tasks: "id", planner_state: "id", planner_calendars: "calendar_id", tasks: "id" };
  let n = 0;
  function from(t: string) {
    T[t] ||= [];
    const f: ((r: any) => boolean)[] = [];
    let op = "select", patch: any = null, rows: any[] = [], opts: any = {}, ord: [string, boolean] | null = null, lim = 0, single = false, wantRows = false, head = false;
    const q: any = {
      select(_c?: string, o?: any) { if (op !== "select") wantRows = true; if (o?.head) head = true; return q; },
      eq(c: string, v: any) { f.push((r) => r[c] === v); return q; },
      neq(c: string, v: any) { f.push((r) => r[c] !== v); return q; },
      in(c: string, v: any[]) { f.push((r) => v.includes(r[c])); return q; },
      is(c: string, v: any) { f.push((r) => (r[c] ?? null) === v); return q; },
      not(c: string, _o: string, v: any) { f.push((r) => (r[c] ?? null) !== v); return q; },
      gte(c: string, v: any) { f.push((r) => r[c] >= v); return q; },
      lte(c: string, v: any) { f.push((r) => r[c] <= v); return q; },
      lt(c: string, v: any) { f.push((r) => r[c] < v); return q; },
      or() { return q; },
      order(c: string, o?: any) { ord = [c, o?.ascending !== false]; return q; },
      limit(k: number) { lim = k; return q; },
      range(a: number, b: number) { lim = b - a + 1; return q; },
      maybeSingle() { single = true; return q; },
      single() { single = true; return q; },
      update(p: any) { op = "update"; patch = p; return q; },
      delete() { op = "delete"; return q; },
      upsert(r: any[], o: any) { op = "upsert"; rows = r; opts = o || {}; return q; },
      then(res: any, rej: any) { try { res(run()); } catch (e) { rej(e); } },
    };
    function run() {
      const tbl = T[t];
      const match = () => tbl.filter((r) => f.every((fn) => fn(r)));
      if (op === "update") { const m = match(); m.forEach((r) => Object.assign(r, patch)); return { data: wantRows ? m : null, error: null }; }
      if (op === "delete") { const m = new Set(match()); T[t] = tbl.filter((r) => !m.has(r)); return { data: null, error: null }; }
      if (op === "upsert") {
        const keys = String(opts.onConflict || pk[t]).split(",");
        const out: any[] = [];
        for (const r of rows) {
          const ex = tbl.find((x) => keys.every((k) => x[k] === r[k]));
          if (ex) { if (!opts.ignoreDuplicates) { Object.assign(ex, r); out.push(ex); } }
          else { const nr = { id: r.id ?? `gen${++n}`, completed_at: null, est_minutes: null, moved_from_start_at: null, written_description: null, write_error: null, ...r }; tbl.push(nr); out.push(nr); }
        }
        return { data: wantRows ? out : null, error: null };
      }
      let m = match();
      if (ord) { const [c, asc] = ord; m = [...m].sort((a, b) => (a[c] > b[c] ? 1 : a[c] < b[c] ? -1 : 0) * (asc ? 1 : -1)); }
      if (lim) m = m.slice(0, lim);
      if (head) return { count: m.length, data: null, error: null };
      return { data: single ? (m[0] ?? null) : m, error: null };
    }
    return q;
  }
  return { from, T };
}

// ---- fake Google ----------------------------------------------------------------------
const CW = "46aa89f63f031880a8f7913033cf2f19d90d9fea72fd262bceeaf1f8ab88191f@group.calendar.google.com";
const KEITH = "berky@comewith.org";
const OWNER = "owner-1";
const H = 3600e3, D = 24 * H;
const iso = (t: number) => new Date(t).toISOString();
const NOW = Date.now();
const ev = (id: string, startOff: number, hours: number, desc: string, extra: any = {}) => ({
  id, status: "confirmed", summary: extra.summary || id, description: desc, recurringEventId: id.split("_")[0],
  start: { dateTime: iso(NOW + startOff) }, end: { dateTime: iso(NOW + startOff + hours * H) }, ...extra,
});

async function fakeKey(): Promise<string> {
  const kp = await crypto.subtle.generateKey({ name: "RSASSA-PKCS1-v1_5", modulusLength: 2048, publicExponent: new Uint8Array([1, 0, 1]), hash: "SHA-256" }, true, ["sign", "verify"]);
  const der = new Uint8Array(await crypto.subtle.exportKey("pkcs8", kp.privateKey));
  return JSON.stringify({ client_email: "p@x.iam.gserviceaccount.com", private_key: `-----BEGIN PRIVATE KEY-----\n${btoa(String.fromCharCode(...der))}\n-----END PRIVATE KEY-----\n` });
}
function fakeGoogle(calendars: Record<string, any[]>, extraGets: Record<string, any> = {}) {
  const requests: { method: string; url: string; body?: any }[] = [];
  G._setFetch((async (u: any, init: any = {}) => {
    const url = String(u); const method = init.method || "GET";
    if (url.includes("oauth2")) return new Response(JSON.stringify({ access_token: "t", expires_in: 3600 }));
    requests.push({ method, url, body: init.body ? JSON.parse(init.body) : undefined });
    const m = url.match(/calendars\/([^/]+)\/events(?:\/([^?]+))?/)!;
    const cal = decodeURIComponent(m[1]); const id = m[2] && decodeURIComponent(m[2]);
    const list = calendars[cal] || [];
    if (!id) return new Response(JSON.stringify({ items: list }));
    const e = list.find((x) => x.id === id) || extraGets[id];
    if (method === "PATCH") { e.description = JSON.parse(init.body).description; return new Response(JSON.stringify(e)); }
    return e ? new Response(JSON.stringify(e)) : new Response(JSON.stringify({ error: { message: "Not Found" } }), { status: 404 });
  }) as any);
  return requests;
}

const T1 = "11111111-1111-4111-8111-111111111111";
function seed() {
  return {
    planner_calendars: [{ calendar_id: CW, label: "Come With", owner_user_id: OWNER }, { calendar_id: KEITH, label: "Keith", owner_user_id: OWNER }],
    planner_profiles: [{ owner_user_id: OWNER }],
    tasks: [{ id: T1, title: "Book Signal", status: "done", description: null, priority: "high", due_date: null, event: { series: "Dance Infusion", name: "DI #4" }, task_assignments: [] }],
    planner_blocks: [
      // known, will come back MOVED a day later
      { gcal_event_id: "adm_20261208T200000Z", calendar_id: CW, planner_key: "cw-admin", title: "CW Admin", start_at: iso(NOW + 2 * D), end_at: iso(NOW + 2 * D + 2.5 * H), deleted_in_gcal: false, owner_user_id: OWNER, source: "gcal" },
      // known, missing from the list, Google GET says 404 -> deleted
      { gcal_event_id: "gone_20261209T150000Z", calendar_id: KEITH, planner_key: "flex", title: "Flex", start_at: iso(NOW + 3 * D), end_at: iso(NOW + 3 * D + H), deleted_in_gcal: false, owner_user_id: OWNER, source: "gcal" },
      // known, missing from the list, GET shows it moved OUT of the window
      { gcal_event_id: "far_20261210T150000Z", calendar_id: KEITH, planner_key: "relax", title: "Relax", start_at: iso(NOW + 4 * D), end_at: iso(NOW + 4 * D + H), deleted_in_gcal: false, owner_user_id: OWNER, source: "gcal" },
      // known, returned CANCELLED
      { gcal_event_id: "canc_20261211T150000Z", calendar_id: KEITH, planner_key: "midday", title: "Gym", start_at: iso(NOW + 5 * D), end_at: iso(NOW + 5 * D + H), deleted_in_gcal: false, owner_user_id: OWNER, source: "gcal" },
    ],
    planner_block_tasks: [
      { id: "L1", block_gcal_event_id: "adm_20261208T200000Z", task_source: "comewith", task_id: T1, position: 0, owner_user_id: OWNER, task_title_cache: "Book Signal", completed_at: null },
      { id: "L2", block_gcal_event_id: "gone_20261209T150000Z", task_source: "comewith", task_id: T1, position: 0, owner_user_id: OWNER, task_title_cache: "Book Signal", completed_at: null },
    ],
  };
}
function googleCalendars() {
  return {
    [CW]: [
      ev("adm_20261208T200000Z", 3 * D, 2.5, "Time block. planner_key: cw-admin", { summary: "CW Admin" }), // moved +1 day
      ev("dev_20261207T140000Z", 1 * D, 2, "Time block. planner_key: dev", { summary: "Dev" }),            // new, no tasks
    ],
    [KEITH]: [
      ev("dinner_1", 1 * D, 2, "with Sam", { summary: "Dinner" }),                                           // context
      { id: "canc_20261211T150000Z", status: "cancelled" },
    ],
  };
}

test("sync: moved re-keyed in place, deleted/cancelled flagged, tasks kept, checklist written to that instance only", async () => {
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? KEY : undefined));
  const cals = googleCalendars();
  const reqs = fakeGoogle(cals, { "far_20261210T150000Z": ev("far_20261210T150000Z", 60 * D, 1, "planner_key: relax", { summary: "Relax" }) });
  const db = fakeDb(seed());
  const ctx = { user: db, admin: db };
  const r: any = await sync(db, ctx as any, OWNER, -7, 35, "test");
  assert.equal(r.ok, true);
  const B = (id: string) => db.T.planner_blocks.find((b) => b.gcal_event_id === id);

  // moved: same id, new start, previous recorded
  assert.equal(B("adm_20261208T200000Z").start_at, iso(NOW + 3 * D));
  assert.equal(B("adm_20261208T200000Z").moved_from_start_at, iso(NOW + 2 * D));
  // new block + context event stored; context has no key
  assert.equal(B("dev_20261207T140000Z").planner_key, "dev");
  assert.equal(B("dinner_1").planner_key, null);
  // missing + 404 -> flagged, row and its task link kept
  assert.equal(B("gone_20261209T150000Z").deleted_in_gcal, true);
  assert.ok(db.T.planner_block_tasks.find((l) => l.id === "L2"), "task link on a deleted block is never dropped");
  // missing but GET finds it moved out of the window -> NOT deleted, times updated
  assert.equal(B("far_20261210T150000Z").deleted_in_gcal, false);
  assert.equal(B("far_20261210T150000Z").start_at, iso(NOW + 60 * D));
  // cancelled -> flagged
  assert.equal(B("canc_20261211T150000Z").deleted_in_gcal, true);
  assert.deepEqual(r.deleted.sort(), ["canc_20261211T150000Z", "gone_20261209T150000Z"]);

  // exactly one write: the CW Admin instance, description only
  const patches = reqs.filter((q) => q.method === "PATCH");
  assert.equal(patches.length, 1);
  assert.ok(patches[0].url.includes(`/calendars/${encodeURIComponent(CW)}/events/adm_20261208T200000Z?sendUpdates=none`));
  assert.deepEqual(Object.keys(patches[0].body), ["description"]);
  const d = patches[0].body.description as string;
  assert.ok(d.startsWith("☑ Book Signal — DI\n──────────\nTime block. planner_key: cw-admin"), d);
  assert.ok(d.endsWith("Open in planner: https://comewith.org/planner?block=adm_20261208T200000Z"));
  // nothing anywhere about reminders, and no write to a block without tasks
  assert.ok(!JSON.stringify(reqs.map((q) => q.body)).includes("reminder"));
  assert.ok(!patches.some((p) => p.url.includes("dev_")));

  // idempotent: a second sync writes nothing
  const reqs2 = fakeGoogle(cals);
  await sync(db, ctx as any, OWNER, -7, 35, "test");
  assert.equal(reqs2.filter((q) => q.method === "PATCH").length, 0);
});

// 268: Keith moved the Dev series from Consulting to Dev Work. Google kept the ids,
// and the OLD calendar still lists the edited instances as cancelled tombstones.
// Whichever calendar is read first, the live copy must win and the tasks stay.
for (const order of ["tombstone first", "live first"]) {
  test(`a block moved to another calendar is re-homed, not deleted (${order})`, async () => {
    G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? KEY : undefined));
    const OLD = CW, NEW = KEITH;
    const id = "dev_20261214T200000Z";
    const calList = [{ calendar_id: OLD, label: "Consulting", owner_user_id: OWNER }, { calendar_id: NEW, label: "Dev Work", owner_user_id: OWNER }];
    if (order === "live first") calList.reverse();
    fakeGoogle({ [OLD]: [{ id, status: "cancelled" }], [NEW]: [ev(id, 1 * D, 2, "Time block. planner_key: dev", { summary: "Dev" })] });
    const db = fakeDb({
      planner_calendars: calList, planner_profiles: [{ owner_user_id: OWNER }], tasks: seed().tasks,
      planner_blocks: [{ gcal_event_id: id, calendar_id: OLD, planner_key: "dev", title: "Dev", start_at: iso(NOW + 1 * D), end_at: iso(NOW + 1 * D + 2 * H), deleted_in_gcal: false, owner_user_id: OWNER, source: "gcal" }],
      planner_block_tasks: [{ id: "L9", block_gcal_event_id: id, task_source: "comewith", task_id: T1, position: 0, owner_user_id: OWNER, task_title_cache: "Book Signal", completed_at: null }],
    });
    const r: any = await sync(db, { user: db, admin: db } as any, OWNER, -7, 35, "test");
    const b = db.T.planner_blocks.find((x) => x.gcal_event_id === id);
    assert.equal(b.calendar_id, NEW);
    assert.equal(b.deleted_in_gcal, false);
    assert.deepEqual(r.deleted, []);
    assert.deepEqual(r.dupes, []);
    assert.ok(db.T.planner_block_tasks.find((l) => l.id === "L9"));
  });
}

test("a partial read never flags anything deleted", async () => {
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? KEY : undefined));
  G._setFetch((async (u: any) => String(u).includes("oauth2")
    ? new Response(JSON.stringify({ access_token: "t", expires_in: 3600 }))
    : new Response(JSON.stringify({ error: { message: "backend" } }), { status: 503 })) as any);
  const db = fakeDb(seed());
  const r: any = await sync(db, { user: db, admin: db } as any, OWNER, -7, 35, "test");
  assert.equal(r.status, "partial");
  assert.equal(db.T.planner_blocks.filter((b) => b.deleted_in_gcal).length, 0);
});

test("Google refusing the key reads as a FAILED sync, naming the error - never ok", async () => {
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? KEY : undefined));
  G._setFetch((async () => new Response(JSON.stringify({ error: "unauthorized_client", error_description: "Client is unauthorized" }), { status: 401 })) as any);
  const db = fakeDb(seed());
  const r: any = await sync(db, { user: db, admin: db } as any, OWNER, -7, 35, "test");
  assert.equal(r.status, "partial");
  assert.ok(r.errors.some((e: string) => e.includes("unauthorized_client")), JSON.stringify(r.errors));
  assert.equal(db.T.planner_blocks.filter((b) => b.deleted_in_gcal).length, 0);
});

test("a block on a calendar off the allowlist is refused before any request", async () => {
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? KEY : undefined));
  const reqs = fakeGoogle({});
  const s = seed();
  s.planner_blocks.push({ gcal_event_id: "evil_1", calendar_id: "someone@gmail.com", planner_key: "dev", title: "x", start_at: iso(NOW), end_at: iso(NOW + H), deleted_in_gcal: false, owner_user_id: OWNER });
  s.planner_block_tasks.push({ id: "L9", block_gcal_event_id: "evil_1", task_source: "comewith", task_id: T1, position: 0, owner_user_id: OWNER, task_title_cache: "x", completed_at: null });
  const db = fakeDb(s);
  await assert.rejects(() => rewriteBlocks(db, { user: db, admin: db } as any, OWNER, ["evil_1"]), (e: any) => e.code === "calendar_not_allowed");
  assert.equal(reqs.length, 0);
});

test("instance deleted in Google between sync and write: flagged, not written", async () => {
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? KEY : undefined));
  const reqs = fakeGoogle({ [CW]: [] }); // GET -> 404
  const db = fakeDb(seed());
  const r = await rewriteBlocks(db, { user: db, admin: db } as any, OWNER, ["adm_20261208T200000Z"]);
  assert.equal(r.skipped_deleted, 1);
  assert.equal(reqs.filter((q) => q.method === "PATCH").length, 0);
  assert.equal(db.T.planner_blocks.find((b) => b.gcal_event_id === "adm_20261208T200000Z").deleted_in_gcal, true);
});

test("no Google key: sync is a documented no-op, writes are recorded as pending", async () => {
  G._setEnv(() => undefined);
  const db = fakeDb(seed());
  const r: any = await sync(db, { user: db, admin: db } as any, OWNER, -7, 35, "test");
  assert.equal(r.not_configured, true);
  assert.match(db.T.planner_profiles[0].last_sync_status, /planner only/);
  const w = await rewriteBlocks(db, { user: db, admin: db } as any, OWNER, ["adm_20261208T200000Z"]);
  assert.equal(w.pending, 1);
  assert.equal(db.T.planner_blocks.find((b) => b.gcal_event_id === "adm_20261208T200000Z").write_error, PENDING);
});

let KEY = "";
test.before(async () => { KEY = await fakeKey(); });

// ---- 264: planner-only blocks, adoption by Google, worked-on, per-person scope ----
const S1 = "aaaaaaaa-0000-4000-8000-000000000001";
function seriesSeed(extra: any = {}) {
  const today = core.nyDate(new Date());
  return {
    planner_profiles: [{ owner_user_id: OWNER }],
    planner_calendars: [{ calendar_id: core.plannerCalendarId(OWNER), label: "My blocks", kind: "planner", owner_user_id: OWNER }],
    planner_block_series: [{ id: S1, owner_user_id: OWNER, title: "Admin", planner_key: "admin", weekdays: [1, 2, 3, 4, 5, 6, 7],
      start_time: "09:00", end_time: "11:00", starts_on: today, ends_on: null, active: true, google_event_id: null, ...extra }],
    planner_blocks: [] as any[], planner_block_tasks: [] as any[], tasks: [],
  };
}

test("materialize: a daily series makes one local instance per day in the window, on the planner calendar", async () => {
  const db = fakeDb(seriesSeed());
  const r = await materializeLocal(db, OWNER, new Date(), -7, 13);
  const rows = db.T.planner_blocks;
  assert.ok(rows.length >= 13 && rows.length <= 14, `got ${rows.length}`);
  assert.ok(rows.every((b: any) => b.source === "local" && b.calendar_id === core.plannerCalendarId(OWNER) && b.planner_key === "admin" && b.series_id === S1));
  assert.equal(r.errors.length, 0);
  // 9:00 New York, whatever the UTC offset that day
  const b = rows[0];
  assert.equal(new Date(b.start_at).toLocaleTimeString("en-US", { timeZone: "America/New_York", hour: "numeric", minute: "2-digit" }), "9:00 AM");
  // idempotent
  await materializeLocal(db, OWNER, new Date(), -7, 13);
  assert.equal(db.T.planner_blocks.length, rows.length);
});

test("materialize: retiring a series removes empty future instances, FLAGS ones holding tasks, never touches the past", async () => {
  const db = fakeDb(seriesSeed());
  await materializeLocal(db, OWNER, new Date(), -7, 6);
  const future = db.T.planner_blocks.filter((b: any) => b.start_at > new Date().toISOString());
  db.T.planner_block_tasks.push({ id: "LX", block_gcal_event_id: future[0].gcal_event_id, task_source: "comewith", task_id: T1, position: 0, owner_user_id: OWNER });
  const pastId = core.localBlockId(S1, core.nyDate(new Date(Date.now() - 2 * D)));
  db.T.planner_blocks.push({ gcal_event_id: pastId, start_at: iso(NOW - 2 * D), end_at: iso(NOW - 2 * D + H), owner_user_id: OWNER, source: "local", series_id: S1, deleted_in_gcal: false });
  db.T.planner_block_series[0].active = false;
  const r = await materializeLocal(db, OWNER, new Date(), -7, 6);
  assert.equal(r.flagged, 1);
  assert.equal(db.T.planner_blocks.find((b: any) => b.gcal_event_id === future[0].gcal_event_id).deleted_in_gcal, true);
  assert.ok(db.T.planner_blocks.some((b: any) => b.gcal_event_id === pastId), "past instance kept as history");
  assert.equal(db.T.planner_blocks.filter((b: any) => b.start_at > new Date().toISOString() && !b.deleted_in_gcal).length, 0);
});

test("adopt: a series put on Google hands its tasks to the Google instance at the same start", async () => {
  const db = fakeDb(seriesSeed());
  await materializeLocal(db, OWNER, new Date(), 0, 3);
  const loc = db.T.planner_blocks.filter((b: any) => b.start_at > new Date().toISOString())[0];
  db.T.planner_block_tasks.push({ id: "LA", block_gcal_event_id: loc.gcal_event_id, task_source: "comewith", task_id: T1, position: 0, owner_user_id: OWNER });
  db.T.planner_block_series[0].google_event_id = "gser";
  db.T.planner_blocks.push({ gcal_event_id: "gser_X", recurring_event_id: "gser", start_at: loc.start_at, end_at: loc.end_at, owner_user_id: OWNER, source: "gcal", deleted_in_gcal: false });
  // materialize must not treat the pushed series' rows as stale
  const m = await materializeLocal(db, OWNER, new Date(), 0, 3);
  assert.equal(m.flagged + m.removed, 0);
  const r = await adoptPushed(db, OWNER, new Date().toISOString());
  assert.ok(r.adopted >= 1);
  assert.equal(db.T.planner_block_tasks.find((l: any) => l.id === "LA").block_gcal_event_id, "gser_X");
  assert.ok(!db.T.planner_blocks.some((b: any) => b.gcal_event_id === loc.gcal_event_id), "local row gone");
});

test("checklist: a worked-on task is written with ◐ and survives the strip round trip", async () => {
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? KEY : undefined));
  G.useAccount({ refreshToken: null, scope: { isSiteOwner: true, email: "berky@comewith.org" }, allowServiceAccount: true });
  const reqs = fakeGoogle({ [CW]: [ev("w_1", D, 1, "Time block. planner_key: cw-admin")] });
  const db = fakeDb({ planner_blocks: [{ gcal_event_id: "w_1", calendar_id: CW, planner_key: "cw-admin", start_at: iso(NOW + D), end_at: iso(NOW + D + H), owner_user_id: OWNER, source: "gcal", deleted_in_gcal: false }],
    planner_block_tasks: [{ id: "LW", block_gcal_event_id: "w_1", task_source: "comewith", task_id: T1, position: 0, owner_user_id: OWNER, task_title_cache: "Book Signal", outcome: "worked" }],
    tasks: [{ id: T1, title: "Book Signal", status: "todo", description: null, priority: null, due_date: null, task_assignments: [] }] });
  const w = await rewriteBlocks(db, { user: db, admin: db } as any, OWNER, ["w_1"]);
  assert.equal(w.written, 1);
  const body = reqs.find((q) => q.method === "PATCH")!.body;
  assert.match(body.description, /^◐ Book Signal — .* \(worked on\)/);
  assert.equal(core.stripPlannerDecor(body.description), "Time block. planner_key: cw-admin");
});

test("a local block never reaches Google", async () => {
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? KEY : undefined));
  const reqs = fakeGoogle({});
  const db = fakeDb(seriesSeed());
  await materializeLocal(db, OWNER, new Date(), 0, 2);
  const id = db.T.planner_blocks[0].gcal_event_id;
  db.T.planner_block_tasks.push({ id: "LL", block_gcal_event_id: id, task_source: "comewith", task_id: T1, position: 0, owner_user_id: OWNER });
  const w = await rewriteBlocks(db, { user: db, admin: db } as any, OWNER, [id]);
  assert.equal(w.local, 1);
  assert.equal(reqs.length, 0);
});

test("a teammate's account can only touch their own main calendar", async () => {
  G._setEnv((k) => (k === "GOOGLE_OAUTH_CLIENT_ID" || k === "GOOGLE_OAUTH_CLIENT_SECRET" ? "x" : k === "GOOGLE_SA_JSON" ? KEY : undefined));
  G.useAccount({ refreshToken: "rt", scope: { isSiteOwner: false, email: "martin@comewith.org" }, allowServiceAccount: false });
  assert.equal(G.mode(), "oauth", "a service-account key never acts for a teammate");
  assert.equal(G.allowed("martin@comewith.org"), true);
  for (const bad of [CW, KEITH, "henry@comewith.org", core.plannerCalendarId(OWNER), "martin@gmail.com"]) assert.equal(G.allowed(bad), false, bad);
  const reqs = fakeGoogle({});
  await assert.rejects(G.patchDescription(KEITH, "x", "y"), (e: any) => e.code === "calendar_not_allowed");
  const s: any = { id: S1, title: "Admin", planner_key: "admin", weekdays: [1, 3], start_time: "09:00", end_time: "11:00", starts_on: "2026-12-07", ends_on: null, active: true };
  await assert.rejects(G.insertSeriesEvent(CW, core.seriesEventBody(s, "2026-12-07")), (e: any) => e.code === "calendar_not_allowed");
  await assert.rejects(G.insertSeriesEvent("martin@comewith.org", { ...core.seriesEventBody(s, "2026-12-07"), attendees: [] } as any), (e: any) => e.code === "bad_insert");
  assert.equal(reqs.length, 0, "every refusal happened before any request");
  G.useAccount({ refreshToken: null, scope: { isSiteOwner: true, email: "berky@comewith.org" }, allowServiceAccount: true });
});
