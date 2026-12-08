// JSD Ops link (2026-12-08): the jsdops adapter and the copy of the site
// owner's blocks sent to JSD.   node --test supabase/functions/block-planner/
//
// No network: fetch is replaced by a fake JSD that records every call.

import { test } from "node:test";
import assert from "node:assert/strict";
import { jsdopsAdapter, jsdNormalize, setJsdConfig, AdapterUnavailable } from "./adapters.ts";
import { mirrorPayload, pushMirror, MIRROR_SOURCE } from "./jsdmirror.ts";

const CFG = { url: "https://jsd.example.supabase.co/", publishableKey: "pub-key", plannerKey: "planner-key-xyz" };
const JSD_TASK = { source: "jsd", id: "325", title: "Fans Inventory", notes: null, due: "2026-12-10", priority: "high", status: "todo", done: false,
  bucket: "admin", owners: ["Keith Berkman", "Juice"], context: "RUN-0351 · Fans", url: null, updated_at: "2026-12-08T10:00:00Z" };

function fakeFetch(reply: (fn: string, body: any) => { status?: number; body: any }) {
  const calls: { url: string; fn: string; headers: any; body: any }[] = [];
  const prev = globalThis.fetch;
  globalThis.fetch = (async (url: string, init: any) => {
    const fn = String(url).split("/rpc/")[1];
    const body = JSON.parse(init.body);
    calls.push({ url: String(url), fn, headers: init.headers, body });
    const r = reply(fn, body);
    return new Response(JSON.stringify(r.body), { status: r.status ?? 200 });
  }) as any;
  return { calls, restore: () => { globalThis.fetch = prev; } };
}
const owner = { user: null, admin: null, isSiteOwner: true, meName: "Keith" } as any;
const other = { user: null, admin: null, isSiteOwner: false, meName: "Martin" } as any;

test("jsdops: status needs the link and the site owner", () => {
  setJsdConfig(null);
  assert.equal(jsdopsAdapter.status(owner).available, false);
  setJsdConfig(CFG);
  assert.equal(jsdopsAdapter.status(owner).available, true);
  assert.equal(jsdopsAdapter.status(other).available, false);
  assert.match(jsdopsAdapter.status(other).reason!, /Keith's planner only/);
  setJsdConfig(undefined);
});

test("jsdops: list calls JSD with the public key + planner key and maps tasks", async () => {
  setJsdConfig(CFG);
  const f = fakeFetch(() => ({ body: { ok: true, me: "Keith Berkman", tasks: [JSD_TASK] } }));
  try {
    const list = await jsdopsAdapter.list(owner);
    assert.equal(f.calls.length, 1);
    assert.equal(f.calls[0].url, "https://jsd.example.supabase.co/rest/v1/rpc/jsd_planner_tasks");
    assert.equal(f.calls[0].headers.apikey, "pub-key");
    assert.equal(f.calls[0].body.p_key, "planner-key-xyz");
    assert.equal(list[0].source, "jsdops");
    assert.equal(list[0].project, "JSD");
    assert.deepEqual(list[0].owners, ["Keith", "Juice"]); // the linked person's JSD name becomes their Come With name
    assert.equal(list[0].url, "https://jsd-ops.netlify.app/#/tasks");
    await assert.rejects(() => jsdopsAdapter.list(other), AdapterUnavailable);
    assert.equal(f.calls.length, 1); // refused before any call
  } finally { f.restore(); setJsdConfig(undefined); }
});

test("jsdops: get only sends JSD ids; edit and done go through JSD", async () => {
  setJsdConfig(CFG);
  const f = fakeFetch((fn, b) => {
    if (fn === "jsd_planner_tasks") return { body: { ok: true, me: null, tasks: [JSD_TASK] } };
    if (fn === "jsd_planner_task_update") return { body: { ok: true, task: { ...JSD_TASK, title: b.p_patch.title } } };
    if (fn === "jsd_planner_task_done") return { body: { ok: true, task: { ...JSD_TASK, status: b.p_done ? "done" : "todo", done: b.p_done } } };
    return { status: 404, body: { message: "no" } };
  });
  try {
    assert.deepEqual(await jsdopsAdapter.get(owner, ["9b1c0000-0000-4000-8000-000000000001"]), []);
    assert.equal(f.calls.length, 0);
    await jsdopsAdapter.get(owner, ["325", "not-a-jsd-id"]);
    assert.deepEqual(f.calls[0].body.p_ids, ["325"]);
    assert.equal((await jsdopsAdapter.update(owner, "325", { title: "Fans count" })).title, "Fans count");
    await assert.rejects(() => jsdopsAdapter.update(owner, "325", { title: " " }));          // checked here before JSD
    await assert.rejects(() => jsdopsAdapter.update(owner, "abc", { title: "x" }), /Not a JSD task id/);
    const d = await jsdopsAdapter.setDone(owner, "325", true);
    assert.equal(d.done, true);
    assert.equal(f.calls.at(-1)!.fn, "jsd_planner_task_done");
    assert.equal(f.calls.at(-1)!.body.p_done, true);
  } finally { f.restore(); setJsdConfig(undefined); }
});

test("jsdops: JSD's refusal comes back as the error", async () => {
  setJsdConfig(CFG);
  const f = fakeFetch(() => ({ status: 401, body: { message: "planner link refused" } }));
  try { await assert.rejects(() => jsdopsAdapter.list(owner), /JSD Ops: planner link refused/); }
  finally { f.restore(); setJsdConfig(undefined); }
});

test("jsdNormalize keeps names when the linked name is unknown", () => {
  assert.deepEqual(jsdNormalize(JSD_TASK, null, "Keith").owners, ["Keith Berkman", "Juice"]);
});

// ---- the copy for JSD -------------------------------------------------------------
const CAL = "46aa89f63f031880a8f7913033cf2f19d90d9fea72fd262bceeaf1f8ab88191f@group.calendar.google.com";
const blocks = [
  { gcal_event_id: "ev1_20261209T140000Z", calendar_id: CAL, planner_key: "admin", title: "Admin", start_at: "2026-12-09T14:00:00Z", end_at: "2026-12-09T16:00:00Z", all_day: false, deleted_in_gcal: false, series_id: null },
  { gcal_event_id: "loc-s1-20261210", calendar_id: "planner:u1", planner_key: "deep", title: "Deep", start_at: "2026-12-10T14:00:00Z", end_at: "2026-12-10T15:00:00Z", all_day: false, deleted_in_gcal: true, series_id: "s1" },
  { gcal_event_id: "ctx1", calendar_id: CAL, planner_key: null, title: "Dentist", start_at: "2026-12-09T18:00:00Z", end_at: "2026-12-09T19:00:00Z", all_day: false, deleted_in_gcal: false, series_id: null },
];
const links = [
  { block_gcal_event_id: "ev1_20261209T140000Z", task_source: "jsdops", task_id: "325", task_title_cache: "Fans Inventory", position: 1, est_minutes: 30, outcome: "worked", completed_at: null },
  { block_gcal_event_id: "ev1_20261209T140000Z", task_source: "comewith", task_id: "9b1c", task_title_cache: "Book venue", position: 0, est_minutes: null, outcome: null, completed_at: null },
  { block_gcal_event_id: "ev1_20261209T140000Z", task_source: "ffbj", task_id: "7", task_title_cache: "Not sent", position: 2, est_minutes: null, outcome: null, completed_at: null },
];
const cals = [{ calendar_id: CAL, label: "Come With", color: "#E84A86" }, { calendar_id: "planner:u1", label: "My blocks", color: "#E84A86" }];
const series = [{ id: "s1", color: "#2E8E72" }];

test("mirrorPayload: blocks only (no context events), tasks in order, JSD source renamed", () => {
  const p = mirrorPayload(blocks, links, cals, series);
  assert.deepEqual(p.map((b) => b.id), ["ev1_20261209T140000Z", "loc-s1-20261210"]);
  assert.equal(p[0].calendar_label, "Come With");
  assert.equal(p[0].color, "#E84A86");
  assert.equal(p[1].color, "#2E8E72");            // a series' own colour wins
  assert.equal(p[1].deleted, true);
  assert.deepEqual(p[0].links.map((l) => `${l.source}:${l.task_id}`), ["comewith:9b1c", "jsd:325"]);
  assert.equal(p[0].links[1].outcome, "worked");
  assert.equal(p[0].links[1].est_minutes, 30);
  assert.equal(MIRROR_SOURCE.jsdops, "jsd");
  assert.ok(!JSON.stringify(p).includes("description"));
});

function miniDb(T: Record<string, any[]>) {
  return {
    from(t: string) {
      const f: ((r: any) => boolean)[] = [];
      const q: any = {
        select() { return q; }, order() { return q; },
        eq(c: string, v: any) { f.push((r) => r[c] === v); return q; },
        gte(c: string, v: any) { f.push((r) => r[c] >= v); return q; },
        lte(c: string, v: any) { f.push((r) => r[c] <= v); return q; },
        in(c: string, v: any[]) { f.push((r) => v.includes(r[c])); return q; },
        range() { return q; },
        then(res: any) { res({ data: (T[t] || []).filter((r) => f.every((fn) => fn(r))), error: null }); },
      };
      return q;
    },
  };
}

test("pushMirror: site owner only, linked only, sends the window, never throws", async () => {
  const own = (rows: any[]) => rows.map((r) => ({ ...r, owner_user_id: "u1" }));
  const db = miniDb({ planner_blocks: own(blocks), planner_block_tasks: own(links), planner_calendars: own(cals), planner_block_series: own(series) });
  assert.equal((await pushMirror(db, "u1", false)).skipped, "not the site owner");
  setJsdConfig(null);
  assert.equal((await pushMirror(db, "u1", true)).skipped, "JSD Ops not linked");
  setJsdConfig(CFG);
  const f = fakeFetch((_fn, b) => ({ body: { ok: true, blocks: b.p_blocks.length, links: 2, removed: 0 } }));
  try {
    const now = new Date("2026-12-08T12:00:00Z");
    const r = await pushMirror(db, "u1", true, now);
    assert.deepEqual(r, { ok: true, blocks: 2, links: 2, removed: 0 });
    assert.equal(f.calls[0].fn, "jsd_planner_push");
    assert.equal(f.calls[0].body.p_from, "2026-10-09T12:00:00.000Z");
    assert.equal(f.calls[0].body.p_to, "2027-02-06T12:00:00.000Z");
  } finally { f.restore(); }
  const g = fakeFetch(() => ({ status: 500, body: { message: "JSD is down" } }));
  try {
    const r = await pushMirror(db, "u1", true);
    assert.equal(r.ok, false);
    assert.match(String(r.error), /JSD is down/);
  } finally { g.restore(); setJsdConfig(undefined); }
});
