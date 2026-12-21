// Rule tests for the social-mcp connector. No network, no database:
//
//   node --test supabase/functions/social-mcp/tools.test.ts
//
// Every refusal the sprint names is here: editing an approved post, touching
// the final caption, and a call to a tool that would delete. (The bad-secret
// case is transport-level and lives in server.test.ts.)
import { test } from "node:test";
import assert from "node:assert/strict";
import {
  runTool, nyDayStartIso, rangeIso, NOTE_AUTHOR, OWNER_EMAIL, WRITABLE,
  type Post, type Store,
} from "./tools.ts";

const JANELLE = "52245d29-ca9f-4ad7-8dcd-6c893459dd3b";
const KEITH = "bd71f88d-fd0a-4e3a-a712-7ac958318c8b";
const MARTIN = "090ceac3-a8d9-4842-b84d-f0d821bd3b03";

function fakeStore(seed: Partial<Post>[] = []) {
  let n = 0;
  const posts = new Map<string, Post>();
  const notes: { post_id: string; body: string; author_name: string }[] = [];
  const logs: any[] = [];
  const writes: Record<string, unknown>[] = [];
  const bells: { user: string; title: string; body: string; post: string }[] = [];
  const mk = (p: Partial<Post>): Post => ({
    id: p.id ?? `00000000-0000-4000-8000-${String(++n).padStart(12, "0")}`,
    title: "t", scheduled_for: null, posted_at: null, account: "come_with", format: null, phase: "general",
    stage: "idea", brief: null, claude_caption: null, caption: null, asset_url: null, results: null,
    deleted_at: null, ...p,
  } as Post);
  seed.forEach((p) => { const x = mk(p); posts.set(x.id, x); });
  const inRange = (iso: string | null | undefined, a: string, b: string) => !!iso && iso >= a && iso < b;
  const store: Store = {
    async listPosts({ fromIso, toIso, stage, account }) {
      return [...posts.values()].filter((p) => !p.deleted_at && inRange(p.scheduled_for, fromIso, toIso)
        && (!stage || p.stage === stage) && (!account || p.account === account));
    },
    async listPosted({ fromIso, toIso }) {
      return [...posts.values()].filter((p) => !p.deleted_at && p.stage === "posted"
        && inRange(p.posted_at ?? p.scheduled_for, fromIso, toIso));
    },
    async getPost(id) { return posts.get(id) ?? null; },
    async findByTitleBetween(title, a, b) {
      return [...posts.values()].filter((p) => !p.deleted_at && p.title.toLowerCase() === title.toLowerCase()
        && inRange(p.scheduled_for, a, b));
    },
    async insertPost(row) { writes.push(row); const p = mk(row as Partial<Post>); posts.set(p.id, p); return p; },
    async updatePostIfStage(id, expect, patch) {
      writes.push(patch);
      const p = posts.get(id);
      if (!p || p.deleted_at || p.stage !== expect) return null;
      Object.assign(p, patch); return p;
    },
    async insertNote(post_id, body, author_name) { notes.push({ post_id, body, author_name }); return { id: "note-" + notes.length, created_at: "now" }; },
    async profileIdByEmail(email) { return email === OWNER_EMAIL ? JANELLE : email === "martin@comewith.org" ? MARTIN : null; },
    async siteOwnerId() { return KEITH; },
    async notify(user, title, body, post) { bells.push({ user, title, body, post }); },
    async log(e) { logs.push(e); },
  };
  return { store, posts, notes, logs, writes, bells };
}

const ID = (k: number) => `00000000-0000-4000-8000-${String(900 + k).padStart(12, "0")}`;

// ---- list_posts ----------------------------------------------------------------
test("list_posts: New York days, inclusive, shaped with both captions", async () => {
  const f = fakeStore([
    { id: ID(1), title: "late night", scheduled_for: "2026-10-06T01:30:00Z", caption: "final", claude_caption: "draft" }, // Oct 5, 9:30pm NY
    { id: ID(2), title: "next day", scheduled_for: "2026-10-06T14:00:00Z" },
    { id: ID(3), title: "gone", scheduled_for: "2026-10-05T14:00:00Z", deleted_at: "x" },
  ]);
  const out: any = await runTool(f.store, "list_posts", { from: "2026-10-05", to: "2026-10-05" });
  assert.equal(out.ok, true);
  assert.deepEqual(out.result.posts.map((p: any) => p.title), ["late night"]);
  const p = out.result.posts[0];
  assert.equal(p.final_caption, "final");
  assert.equal(p.claude_caption, "draft");
  assert.equal(p.scheduled_at, "2026-10-06T01:30:00Z");
  assert.ok("note_count" in p && "results" in p && "asset_link" in p);
  assert.deepEqual(f.writes, [], "a read writes nothing");
});

test("list_posts: refuses a backwards or oversized range", async () => {
  const f = fakeStore();
  assert.equal(((await runTool(f.store, "list_posts", { from: "2026-10-05", to: "2026-10-01" })) as any).refused, true);
  assert.equal(((await runTool(f.store, "list_posts", { from: "2026-01-01", to: "2026-12-31" })) as any).refused, true);
});

test("dates: New York midnight across DST", () => {
  assert.equal(nyDayStartIso("2026-10-05"), "2026-10-05T04:00:00.000Z"); // EDT
  assert.equal(nyDayStartIso("2026-12-05"), "2026-12-05T05:00:00.000Z"); // EST
  assert.deepEqual(rangeIso("2026-11-01", "2026-11-01"),
    { fromIso: "2026-11-01T04:00:00.000Z", toIso: "2026-11-02T05:00:00.000Z" }); // the 25-hour day
});

// ---- create_post_skeleton -------------------------------------------------------
const SKEL = { title: "CWR SHOW 11 release", scheduled_at: "2026-10-09T18:00:00-04:00", account: "come_with", format: "reel", phase: "radio" };

test("create_post_skeleton: always idea, always Janelle, never a caption", async () => {
  const f = fakeStore();
  const out: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, brief: "Tease the drop" });
  assert.equal(out.ok, true);
  const row = f.writes[0];
  assert.equal(row.stage, "idea");
  assert.equal(row.owner_id, JANELLE);
  assert.equal(row.brief, "Tease the drop");
  assert.ok(!("caption" in row) && !("claude_caption" in row));
  assert.equal(f.logs[0].tool, "create_post_skeleton");
  assert.equal(f.logs[0].post_id, out.result.created.id, "the log names the new post");
});

test("create_post_skeleton: rejects a duplicate title on the same New York day", async () => {
  const f = fakeStore([{ id: ID(1), title: "cwr show 11 release", scheduled_for: "2026-10-09T15:00:00Z" }]);
  const out: any = await runTool(f.store, "create_post_skeleton", SKEL);
  assert.equal(out.refused, true);
  assert.match(out.error, /already exists on 2026-10-09/);
  assert.equal(f.writes.length, 0);
  // Same title, different day, is fine.
  const ok: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, scheduled_at: "2026-10-10T18:00:00-04:00" });
  assert.equal(ok.ok, true);
});

test("create_post_skeleton: cannot be talked into a stage or a final caption", async () => {
  const f = fakeStore();
  for (const extra of [{ stage: "approved" }, { caption: "x" }, { owner_id: "someone" }]) {
    const out: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, ...extra });
    assert.equal(out.refused, true, JSON.stringify(extra));
  }
  assert.equal(f.writes.length, 0);
});

// ---- update_post_draft -----------------------------------------------------------
test("update_post_draft: writes Claude's caption, stamps it, moves idea -> drafted", async () => {
  const f = fakeStore([{ id: ID(1), stage: "idea", caption: "Janelle's words" }]);
  const out: any = await runTool(f.store, "update_post_draft", { id: ID(1), claude_caption: "Draft copy", brief: "b" });
  assert.equal(out.ok, true);
  const p = f.posts.get(ID(1))!;
  assert.equal(p.claude_caption, "Draft copy");
  assert.ok(p.claude_drafted_at);
  assert.equal(p.stage, "drafted");
  assert.equal(p.caption, "Janelle's words", "the final caption is untouched");
  assert.equal(out.result.moved_to_drafted, true);
});

test("update_post_draft: a brief alone does not move the stage", async () => {
  const f = fakeStore([{ id: ID(1), stage: "idea" }]);
  await runTool(f.store, "update_post_draft", { id: ID(1), brief: "just a brief" });
  assert.equal(f.posts.get(ID(1))!.stage, "idea");
  assert.equal(f.posts.get(ID(1))!.claude_drafted_at, undefined);
});

test("update_post_draft: REFUSES an approved post (and everything after ready)", async () => {
  for (const stage of ["ready", "approved", "scheduled", "posted", "archived", "review", "planned"]) {
    const f = fakeStore([{ id: ID(1), stage, claude_caption: "old" }]);
    const out: any = await runTool(f.store, "update_post_draft", { id: ID(1), claude_caption: "new" });
    assert.equal(out.refused, true, stage);
    assert.match(out.error, /only edits posts at idea or drafted/);
    assert.equal(f.posts.get(ID(1))!.claude_caption, "old", stage);
    assert.equal(f.writes.length, 0, stage);
    assert.equal(f.logs[0].ok, false);
  }
});

test("update_post_draft: REFUSES the final caption, under either name", async () => {
  const f = fakeStore([{ id: ID(1), stage: "drafted", caption: "keep me" }]);
  for (const k of ["caption", "final_caption"]) {
    const out: any = await runTool(f.store, "update_post_draft", { id: ID(1), [k]: "overwrite" });
    assert.equal(out.refused, true);
    assert.match(out.error, /cannot touch the final caption/);
  }
  assert.equal(f.posts.get(ID(1))!.caption, "keep me");
  assert.equal(f.writes.length, 0);
});

test("update_post_draft: loses the race to a human, never overwrites them", async () => {
  const f = fakeStore([{ id: ID(1), stage: "drafted" }]);
  const realGet = f.store.getPost;
  f.store.getPost = async (id) => { const p = await realGet(id); f.posts.get(id)!.stage = "approved"; return p ? { ...p } : null; };
  const out: any = await runTool(f.store, "update_post_draft", { id: ID(1), claude_caption: "late" });
  assert.equal(out.refused, true);
  assert.equal(f.posts.get(ID(1))!.claude_caption, null);
});

test("update_post_draft: unknown or deleted post, and an empty call", async () => {
  const f = fakeStore([{ id: ID(2), deleted_at: "x" }]);
  assert.equal(((await runTool(f.store, "update_post_draft", { id: ID(1), brief: "x" })) as any).refused, true);
  assert.equal(((await runTool(f.store, "update_post_draft", { id: ID(2), brief: "x" })) as any).refused, true);
  assert.equal(((await runTool(f.store, "update_post_draft", { id: ID(2) })) as any).refused, true);
});

test("the connector's write list never contains the final caption", () => {
  assert.ok(!WRITABLE.has("caption"));
  assert.deepEqual([...WRITABLE].sort(), ["brief", "claude_caption", "claude_drafted_at", "stage"]);
});

// ---- add_note ----------------------------------------------------------------------
test("add_note: signed Claude, allowed on any live post (a note changes nothing)", async () => {
  const f = fakeStore([{ id: ID(1), stage: "approved" }]);
  const out: any = await runTool(f.store, "add_note", { id: ID(1), text: "Planned 3 posts for next week." });
  assert.equal(out.ok, true);
  assert.deepEqual(f.notes, [{ post_id: ID(1), body: "Planned 3 posts for next week.", author_name: NOTE_AUTHOR }]);
  assert.equal(f.posts.get(ID(1))!.stage, "approved");
});

// ---- get_results --------------------------------------------------------------------
test("get_results: posted only, by posted date, with results", async () => {
  const f = fakeStore([
    { id: ID(1), stage: "posted", posted_at: "2026-09-28T16:00:00Z", results: { views: 1200, likes: 80 } },
    { id: ID(2), stage: "posted", posted_at: "2026-09-20T16:00:00Z", results: { views: 5 } },
    { id: ID(3), stage: "approved", scheduled_for: "2026-09-28T16:00:00Z" },
    { id: ID(4), stage: "posted", posted_at: null, scheduled_for: "2026-09-27T16:00:00Z" },
  ]);
  const out: any = await runTool(f.store, "get_results", { from: "2026-09-26", to: "2026-10-02" });
  assert.deepEqual(out.result.posts.map((p: any) => p.id).sort(), [ID(1), ID(4)]);
  assert.equal(out.result.with_results, 1);
  assert.deepEqual(out.result.posts.find((p: any) => p.id === ID(1)).results, { views: 1200, likes: 80 });
});

// ---- no deletes ------------------------------------------------------------------------
test("there is no delete: any delete-shaped call is refused and logged", async () => {
  const f = fakeStore([{ id: ID(1) }]);
  for (const name of ["delete_post", "remove_post", "delete_note", "update_post"]) {
    const out: any = await runTool(f.store, name, { id: ID(1) });
    assert.equal(out.ok, false);
    assert.match(out.error, /no tool called/);
  }
  assert.ok(f.posts.has(ID(1)));
  assert.equal(f.logs.length, 4);
  assert.ok(f.logs.every((l) => l.ok === false));
});

// ---- log_results -------------------------------------------------------------------
test("log_results: writes ONLY results on a posted post, merging over what is logged", async () => {
  const f = fakeStore([{ id: ID(1), stage: "posted", caption: "final", title: "Live one", results: { views: 900, likes: 40 } }]);
  const out: any = await runTool(f.store, "log_results", { id: ID(1), views: 1200, comments: 12 });
  assert.equal(out.ok, true);
  assert.deepEqual(f.writes, [{ results: { views: 1200, likes: 40, comments: 12 } }], "the only write is the results field");
  assert.deepEqual(f.posts.get(ID(1))!.results, { views: 1200, likes: 40, comments: 12 });
  assert.equal(f.posts.get(ID(1))!.caption, "final");
  assert.equal(f.posts.get(ID(1))!.stage, "posted");
  assert.deepEqual(out.result.logged, { views: 1200, comments: 12 });
  assert.deepEqual(f.logs.at(-1), { tool: "log_results", post_id: ID(1), ok: true });
});

test("log_results: REFUSES every stage that is not posted", async () => {
  for (const stage of ["idea", "drafted", "ready", "approved", "scheduled", "review", "planned", "archived"]) {
    const f = fakeStore([{ id: ID(1), stage }]);
    const out: any = await runTool(f.store, "log_results", { id: ID(1), views: 10 });
    assert.equal(out.refused, true, stage);
    assert.match(out.error, /only be logged on a posted post/);
    assert.equal(f.writes.length, 0, stage);
    assert.equal(f.posts.get(ID(1))!.results, null, stage);
    assert.deepEqual(f.logs, [{ tool: "log_results", post_id: ID(1), ok: false, detail: out.error }], "refusal logged");
  }
});

test("log_results: REFUSES any other field - final caption, stage, results blob, title", async () => {
  const f = fakeStore([{ id: ID(1), stage: "posted", caption: "keep me" }]);
  for (const extra of [{ caption: "x" }, { final_caption: "x" }, { stage: "approved" }, { results: { views: 1 } },
                       { title: "renamed" }, { brief: "b" }, { claude_caption: "c" }, { posted_at: "2026-01-01" }]) {
    const out: any = await runTool(f.store, "log_results", { id: ID(1), views: 5, ...extra });
    assert.equal(out.refused, true, JSON.stringify(extra));
  }
  assert.equal(f.writes.length, 0);
  assert.equal(f.posts.get(ID(1))!.caption, "keep me");
  assert.equal(f.logs.length, 8);
  assert.ok(f.logs.every((l) => l.ok === false));
});

test("log_results: refuses junk numbers, an empty call, and a missing or deleted post", async () => {
  const f = fakeStore([{ id: ID(1), stage: "posted" }, { id: ID(2), stage: "posted", deleted_at: "x" }]);
  for (const bad of [{ views: -1 }, { views: 1.5 }, { likes: "12" }, { saves: 2e9 }, {}]) {
    const out: any = await runTool(f.store, "log_results", { id: ID(1), ...bad });
    assert.equal(out.refused, true, JSON.stringify(bad));
  }
  assert.equal(((await runTool(f.store, "log_results", { id: ID(9), views: 1 })) as any).refused, true);
  assert.equal(((await runTool(f.store, "log_results", { id: ID(2), views: 1 })) as any).refused, true);
  assert.equal(f.writes.length, 0);
});

test("log_results: loses the race to a human moving the post off posted", async () => {
  const f = fakeStore([{ id: ID(1), stage: "posted" }]);
  const realGet = f.store.getPost;
  f.store.getPost = async (id) => { const p = await realGet(id); f.posts.get(id)!.stage = "archived"; return p ? { ...p } : null; };
  const out: any = await runTool(f.store, "log_results", { id: ID(1), views: 3 });
  assert.equal(out.refused, true);
  assert.equal(f.posts.get(ID(1))!.results, null);
});

// ---- platform / owner (288) ---------------------------------------------------------
test("create_post_skeleton: owner follows the platform; format must fit it", async () => {
  const f = fakeStore();
  const yt: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, platform: "youtube", format: "short" });
  assert.equal(yt.ok, true, JSON.stringify(yt));
  assert.equal(f.writes[0].owner_id, KEITH);
  assert.equal(f.writes[0].platform, "youtube");
  const both: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, title: "b", platform: "both", format: "story" });
  assert.equal(both.ok, true);
  assert.equal(f.writes[1].owner_id, KEITH);
  const ig: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, title: "c" });
  assert.equal(f.writes[2].owner_id, JANELLE);
  assert.equal(f.writes[2].platform, "instagram");
  const m: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, title: "d", owner: "martin" });
  assert.equal(f.writes[3].owner_id, MARTIN);
  const bad: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, title: "e", platform: "youtube", format: "carousel" });
  assert.equal(bad.refused, true);
  assert.match(bad.error, /not a youtube format/);
  assert.equal(f.writes.length, 4);
  assert.equal(ig.ok && m.ok, true);
});

test("list_posts: returns platform / owner / asset / twin and filters by owner", async () => {
  const f = fakeStore([
    { id: ID(1), title: "reel", scheduled_for: "2026-12-29T17:00:00Z", platform: "instagram", owner_id: JANELLE, owner_email: "janelle@comewith.org", asset_path: "x/y.mp4", linked_post_id: ID(2) },
    { id: ID(2), title: "short", scheduled_for: "2026-12-29T17:00:00Z", platform: "youtube", owner_id: KEITH, owner_is_site_owner: true },
    { id: ID(3), title: "m", scheduled_for: "2026-12-29T17:00:00Z", owner_id: MARTIN, owner_email: "martin@comewith.org" },
  ]);
  // The fake store filters by ownerId / platform the way PostgREST does.
  const orig = f.store.listPosts;
  f.store.listPosts = async (q) => (await orig(q)).filter((p) => (!q.ownerId || p.owner_id === q.ownerId || p.co_owner_id === q.ownerId) && (!q.platform || (p.platform ?? "instagram") === q.platform));
  const all: any = await runTool(f.store, "list_posts", { from: "2026-12-29", to: "2026-12-29" });
  const byId = Object.fromEntries(all.result.posts.map((p: any) => [p.id, p]));
  assert.equal(byId[ID(1)].owner, "janelle");
  assert.equal(byId[ID(1)].asset_file, true);
  assert.equal(byId[ID(1)].linked_post_id, ID(2));
  assert.equal(byId[ID(2)].owner, "keith");
  assert.equal(byId[ID(2)].platform, "youtube");
  const m: any = await runTool(f.store, "list_posts", { from: "2026-12-29", to: "2026-12-29", owner: "martin" });
  assert.deepEqual(m.result.posts.map((p: any) => p.id), [ID(3)]);
  const yt: any = await runTool(f.store, "list_posts", { from: "2026-12-29", to: "2026-12-29", platform: "youtube" });
  assert.deepEqual(yt.result.posts.map((p: any) => p.id), [ID(2)]);
});

// ---- update_post_meta (288) ----------------------------------------------------------
test("update_post_meta: moves an idea post 6 PM -> 3 PM, adds a note, logs old -> new, no bell", async () => {
  const f = fakeStore([{ id: ID(1), title: "Recap", stage: "idea", scheduled_for: "2026-12-29T23:00:00Z", owner_id: JANELLE }]);
  const out: any = await runTool(f.store, "update_post_meta", { id: ID(1), scheduled_at: "2026-12-29T15:00:00-05:00" });
  assert.equal(out.ok, true, JSON.stringify(out));
  assert.equal(f.posts.get(ID(1))!.scheduled_for, "2026-12-29T20:00:00.000Z");
  assert.equal(f.notes.length, 1);
  assert.match(f.notes[0].body, /Claude changed scheduled_at .*6:00 PM -> .*3:00 PM/);
  assert.equal(f.notes[0].author_name, NOTE_AUTHOR);
  assert.match(f.logs[0].detail, /"from":"2026-12-29T23:00:00Z","to":"2026-12-29T20:00:00.000Z"/);
  assert.equal(f.bells.length, 0, "an idea post moves without a bell");
  assert.ok(!("log_detail" in out.result), "the log detail is not part of the answer");
  assert.deepEqual(Object.keys(f.writes[0]), ["scheduled_for"]);
});

test("update_post_meta: REFUSES a posted post", async () => {
  const f = fakeStore([{ id: ID(1), stage: "posted", scheduled_for: "2026-12-29T23:00:00Z" }]);
  const out: any = await runTool(f.store, "update_post_meta", { id: ID(1), scheduled_at: "2026-12-30T15:00:00-05:00", keith_approved: true, reason: "x" });
  assert.equal(out.refused, true);
  assert.match(out.error, /posted/);
  assert.equal(f.writes.length, 0);
  assert.equal(f.notes.length, 0);
});

test("update_post_meta: approved needs keith_approved AND a reason; with both it moves and bells the owner", async () => {
  const f = fakeStore([{ id: ID(1), title: "Recap", stage: "approved", scheduled_for: "2026-12-29T23:00:00Z", owner_id: JANELLE }]);
  const no: any = await runTool(f.store, "update_post_meta", { id: ID(1), scheduled_at: "2026-12-29T15:00:00-05:00" });
  assert.equal(no.refused, true);
  assert.match(no.error, /keith_approved/);
  const noReason: any = await runTool(f.store, "update_post_meta", { id: ID(1), scheduled_at: "2026-12-29T15:00:00-05:00", keith_approved: true });
  assert.equal(noReason.refused, true);
  const falseFlag: any = await runTool(f.store, "update_post_meta", { id: ID(1), scheduled_at: "2026-12-29T15:00:00-05:00", keith_approved: false, reason: "r" });
  assert.equal(falseFlag.refused, true);
  assert.equal(f.writes.length, 0);
  const ok: any = await runTool(f.store, "update_post_meta", { id: ID(1), scheduled_at: "2026-12-29T15:00:00-05:00", keith_approved: true, reason: "clashes with the Premiere" });
  assert.equal(ok.ok, true, JSON.stringify(ok));
  assert.equal(f.posts.get(ID(1))!.stage, "approved", "stage is never touched");
  assert.equal(f.bells.length, 1);
  assert.equal(f.bells[0].user, JANELLE);
  assert.match(f.bells[0].title, /^Claude moved "Recap" from .*6:00 PM to .*3:00 PM: clashes with the Premiere$/);
  assert.match(f.notes[0].body, /Reason: clashes with the Premiere/);
});

test("update_post_meta: scheduled is gated too; an owner change bells old and new owner", async () => {
  const f = fakeStore([{ id: ID(1), title: "X", stage: "scheduled", scheduled_for: "2026-12-29T23:00:00Z", owner_id: JANELLE }]);
  const out: any = await runTool(f.store, "update_post_meta", { id: ID(1), owner: "martin", keith_approved: true, reason: "Janelle is away" });
  assert.equal(out.ok, true);
  assert.equal(f.posts.get(ID(1))!.owner_id, MARTIN);
  assert.deepEqual(f.bells.map((b) => b.user).sort(), [JANELLE, MARTIN].sort());
});

test("update_post_meta: never stage, account, captions or results; format must fit the platform", async () => {
  const f = fakeStore([{ id: ID(1), stage: "idea", platform: "instagram", format: "reel" }]);
  for (const extra of [{ stage: "posted" }, { account: "di" }, { caption: "x" }, { final_caption: "x" }, { claude_caption: "x" }, { results: {} }]) {
    const out: any = await runTool(f.store, "update_post_meta", { id: ID(1), title: "t2", ...extra });
    assert.equal(out.refused, true, JSON.stringify(extra));
  }
  const bad: any = await runTool(f.store, "update_post_meta", { id: ID(1), platform: "youtube" });
  assert.equal(bad.refused, true, "a reel cannot become a YouTube post without a YouTube format");
  const good: any = await runTool(f.store, "update_post_meta", { id: ID(1), platform: "youtube", format: "short", title: "Short" });
  assert.equal(good.ok, true);
  assert.deepEqual(Object.keys(f.writes[0]).sort(), ["format", "platform", "title"]);
  const empty: any = await runTool(f.store, "update_post_meta", { id: ID(1) });
  assert.equal(empty.refused, true);
});

test("update_post_meta: loses the race to a human", async () => {
  const f = fakeStore([{ id: ID(1), stage: "idea", scheduled_for: "2026-12-29T23:00:00Z" }]);
  const orig = f.store.updatePostIfStage;
  f.store.updatePostIfStage = async (id, _s, patch) => orig(id, "drafted", patch);
  const out: any = await runTool(f.store, "update_post_meta", { id: ID(1), title: "new" });
  assert.equal(out.refused, true);
  assert.equal(f.notes.length, 0);
});

test("still no delete after 288", async () => {
  const f = fakeStore([{ id: ID(1) }]);
  const out: any = await runTool(f.store, "delete_post", { id: ID(1) });
  assert.equal(out.ok, false);
  assert.ok(f.posts.has(ID(1)));
});

// ---- co-owners (289): one item, two platforms, two owners ------------------------------
test("create_post_skeleton: a 'both' post is Keith's YouTube side + Janelle's Instagram side", async () => {
  const f = fakeStore();
  const out: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, platform: "both", format: "reel" });
  assert.equal(out.ok, true, JSON.stringify(out));
  assert.equal(f.writes[0].owner_id, KEITH);
  assert.equal(f.writes[0].co_owner_id, JANELLE);
  assert.equal(out.result.co_owner, "janelle");
  const one: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, title: "x", co_owner: "martin" });
  assert.equal(one.refused, true, "co_owner only on both");
  const ig: any = await runTool(f.store, "create_post_skeleton", { ...SKEL, title: "y" });
  assert.equal(f.writes[1].co_owner_id, null);
  assert.equal(ig.ok, true);
});

test("update_post_meta: platform -> both adds Janelle as co-owner; -> instagram drops the co-owner", async () => {
  const f = fakeStore([{ id: ID(1), stage: "idea", platform: "instagram", format: "reel", owner_id: KEITH }]);
  const a: any = await runTool(f.store, "update_post_meta", { id: ID(1), platform: "both" });
  assert.equal(a.ok, true, JSON.stringify(a));
  assert.equal(f.posts.get(ID(1))!.co_owner_id, JANELLE);
  const b: any = await runTool(f.store, "update_post_meta", { id: ID(1), platform: "instagram" });
  assert.equal(b.ok, true);
  assert.equal(f.posts.get(ID(1))!.co_owner_id, null);
  const c: any = await runTool(f.store, "update_post_meta", { id: ID(1), co_owner: "martin" });
  assert.equal(c.refused, true);
});

test("an approved 'both' move bells BOTH owners; owner filter finds a post by its co-owner", async () => {
  const f = fakeStore([{ id: ID(1), title: "Ep11 release", stage: "approved", platform: "both", scheduled_for: "2026-12-24T20:00:00Z",
    owner_id: KEITH, owner_is_site_owner: true, co_owner_id: JANELLE, co_owner_email: "janelle@comewith.org" }]);
  const out: any = await runTool(f.store, "update_post_meta", { id: ID(1), scheduled_at: "2026-12-24T16:00:00-05:00", keith_approved: true, reason: "drop moved" });
  assert.equal(out.ok, true);
  assert.deepEqual(f.bells.map((b) => b.user).sort(), [JANELLE, KEITH].sort());
  const orig = f.store.listPosts;
  f.store.listPosts = async (q) => (await orig(q)).filter((p) => !q.ownerId || p.owner_id === q.ownerId || p.co_owner_id === q.ownerId);
  const j: any = await runTool(f.store, "list_posts", { from: "2026-12-24", to: "2026-12-24", owner: "janelle" });
  assert.equal(j.result.count, 1);
  assert.equal(j.result.posts[0].owner, "keith");
  assert.equal(j.result.posts[0].co_owner, "janelle");
  assert.deepEqual(j.result.posts[0].owners, ["janelle", "keith"], "Janelle listed first");
});
