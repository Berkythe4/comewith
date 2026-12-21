// social-mcp tool logic - the RULES, kept apart from the transport and the
// database so they can be tested with no network:
//
//   node --test supabase/functions/social-mcp/tools.test.ts
//
// The connector is deliberately narrow. It can read posts, create a skeleton,
// write a brief and CLAUDE's caption, and add a note. It cannot delete anything,
// cannot write the final caption (`caption`), and cannot change a post that has
// reached `approved` or later. Every one of those refusals is enforced HERE, on
// top of the zod schemas in server.ts - a schema says what shape a call may
// have, these say what it may do. The final-caption guard is enforced a third
// time in the database (217's trigger makes claude_caption the connector's
// alone; the connector's own write list never names `caption`).
//
// update_post_meta (288) is the one tool that may touch a post past `drafted`:
// title / date-time / platform / format / owner only, never at `posted`, and at
// approved / scheduled only with keith_approved + a reason, which also bells the
// owner. Its write list is META_WRITABLE, separate from WRITABLE.

export const ACCOUNTS = ["come_with", "di", "collab"] as const;
export const FORMATS = ["reel", "carousel", "story", "post", "short", "video", "community"] as const;
export const PLATFORMS = ["instagram", "youtube", "both"] as const;
export const OWNERS = ["keith", "janelle", "martin"] as const;
// Which formats belong to which platform (288). "both" takes any of them.
export const PLATFORM_FORMATS: Record<string, readonly string[]> = {
  instagram: ["reel", "carousel", "story", "post"],
  youtube: ["short", "video", "community"],
  both: FORMATS,
};
// Owner default when none is given: YouTube is Keith's, Instagram Janelle's.
export const DEFAULT_OWNER: Record<string, string> = { youtube: "keith", instagram: "janelle", both: "keith" };
// One item on two platforms (289): owner = the YouTube / SoundCloud side (Keith
// owns YouTube), co_owner = the Instagram side. Only "both" has a co-owner.
export const DEFAULT_CO_OWNER = "janelle";
// Stages at which a move needs Keith's say-so in chat (planned = legacy scheduled).
export const NEEDS_APPROVAL = ["approved", "scheduled", "planned"];
export const PHASES = ["awareness", "sponsors", "radio", "convert", "event", "post", "general"] as const;
export const STAGES = ["idea", "drafted", "ready", "approved", "scheduled", "posted"] as const;

// The only stages the connector may write to. Everything from `ready` on is a
// human's: Janelle has the copy, or Keith has signed it off.
export const DRAFTABLE = ["idea", "drafted"];

// Columns the connector is allowed to SET, ever. `caption` (the final caption)
// is not on it and must never be.
export const WRITABLE = new Set(["brief", "claude_caption", "claude_drafted_at", "stage"]);
// update_post_meta's own list. Never stage, account, caption or results.
export const META_WRITABLE = new Set(["title", "scheduled_for", "platform", "format", "owner_id", "co_owner_id"]);

export const NOTE_AUTHOR = "Claude";
export const OWNER_EMAIL = "janelle@comewith.org";
// Keith is the SITE OWNER (profiles.is_owner), not an email; the others are found by email.
export const OWNER_EMAILS: Record<string, string> = { janelle: OWNER_EMAIL, martin: "martin@comewith.org" };
export const TZ = "America/New_York";
export const MAX_RANGE_DAYS = 120;

export type Post = {
  id: string; title: string; scheduled_for: string | null; posted_at?: string | null;
  account: string; format: string | null; phase: string; stage: string;
  brief: string | null; claude_caption: string | null; claude_drafted_at?: string | null;
  caption: string | null; asset_url: string | null; results: Record<string, number> | null;
  note_count?: number; deleted_at?: string | null;
  platform?: string; owner_id?: string | null; owner_email?: string | null; owner_is_site_owner?: boolean;
  asset_path?: string | null; asset_attached_at?: string | null; linked_post_id?: string | null;
  co_owner_id?: string | null; co_owner_email?: string | null; co_owner_is_site_owner?: boolean;
};

export interface Store {
  listPosts(q: { fromIso: string; toIso: string; stage?: string; account?: string; platform?: string; ownerId?: string }): Promise<Post[]>;
  listPosted(q: { fromIso: string; toIso: string }): Promise<Post[]>;
  getPost(id: string): Promise<Post | null>;
  findByTitleBetween(title: string, fromIso: string, toIso: string): Promise<Post[]>;
  insertPost(row: Record<string, unknown>): Promise<Post>;
  // Conditional write: applies ONLY while the row is still at `expectStage` and
  // not deleted, so a human moving the post on mid-call wins. null = no row.
  updatePostIfStage(id: string, expectStage: string, patch: Record<string, unknown>): Promise<Post | null>;
  insertNote(postId: string, body: string, authorName: string): Promise<{ id: string; created_at: string }>;
  profileIdByEmail(email: string): Promise<string | null>;
  siteOwnerId(): Promise<string | null>;
  notify(userId: string, title: string, body: string, postId: string): Promise<void>;
  log(entry: { tool: string; post_id?: string | null; ok: boolean; detail?: string }): Promise<void>;
}

export class Refusal extends Error {}

// ---- dates -----------------------------------------------------------------
// "2026-10-05" means that day in New York, not in UTC - a 9pm post would
// otherwise fall into the next day's list.
function tzOffsetMinutes(at: Date): number {
  const parts = new Intl.DateTimeFormat("en-US", {
    timeZone: TZ, hourCycle: "h23", year: "numeric", month: "2-digit", day: "2-digit",
    hour: "2-digit", minute: "2-digit", second: "2-digit",
  }).formatToParts(at);
  const g = (t: string) => Number(parts.find((p) => p.type === t)!.value);
  const asUtc = Date.UTC(g("year"), g("month") - 1, g("day"), g("hour"), g("minute"), g("second"));
  return Math.round((asUtc - at.getTime()) / 60000);
}
export function nyDayStartIso(day: string): string {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Refusal(`"${day}" is not a YYYY-MM-DD date`);
  const guess = new Date(day + "T00:00:00Z");
  if (isNaN(guess.getTime())) throw new Refusal(`"${day}" is not a real date`);
  // The offset that applies AT local midnight, not at midday: on the day the
  // clocks change the two differ (Nov 1 starts in EDT and ends in EST). Two
  // passes settle it - the first lands within an hour, the second is exact.
  let start = guess.getTime() - tzOffsetMinutes(guess) * 60000;
  start = guess.getTime() - tzOffsetMinutes(new Date(start)) * 60000;
  return new Date(start).toISOString();
}
export function nyDayOf(iso: string): string {
  return new Intl.DateTimeFormat("en-CA", { timeZone: TZ, year: "numeric", month: "2-digit", day: "2-digit" })
    .format(new Date(iso));
}
function addDays(day: string, n: number): string {
  const d = new Date(day + "T12:00:00Z"); d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
// Inclusive [from, to] in New York days -> half-open UTC instants.
export function rangeIso(from: string, to: string): { fromIso: string; toIso: string } {
  const fromIso = nyDayStartIso(from), toIso = nyDayStartIso(addDays(to, 1));
  if (toIso <= fromIso) throw new Refusal("`to` is before `from`");
  if ((Date.parse(toIso) - Date.parse(fromIso)) / 864e5 > MAX_RANGE_DAYS + 1) {
    throw new Refusal(`range is longer than ${MAX_RANGE_DAYS} days - ask for less`);
  }
  return { fromIso, toIso };
}

// ---- shaping -----------------------------------------------------------------
function keyOf(id: string | null | undefined, isOwner: boolean | undefined, email: string | null | undefined): string | null {
  if (!id) return null;
  if (isOwner) return "keith";
  const e = (email || "").toLowerCase();
  for (const [k, v] of Object.entries(OWNER_EMAILS)) if (e === v) return k;
  return e || "someone else";
}
export const ownerKey = (p: Post) => keyOf(p.owner_id, p.owner_is_site_owner, p.owner_email);
export const coOwnerKey = (p: Post) => keyOf(p.co_owner_id, p.co_owner_is_site_owner, p.co_owner_email);
export function shapePost(p: Post) {
  return {
    id: p.id, title: p.title, scheduled_at: p.scheduled_for, platform: p.platform ?? "instagram",
    account: p.account, format: p.format, phase: p.phase, stage: p.stage,
    // On a "both" post, owner = YouTube / SC side, co_owner = Instagram side.
    owner: ownerKey(p), co_owner: coOwnerKey(p),
    // Everyone on it, Janelle first: she delivers content first (Keith, 2026-12-21).
    owners: [ownerKey(p), coOwnerKey(p)].filter((k): k is string => !!k).sort((a, b) => Number(b === "janelle") - Number(a === "janelle")),
    brief: p.brief,
    claude_caption: p.claude_caption, final_caption: p.caption, asset_link: p.asset_url,
    asset_file: !!p.asset_path, asset_attached_at: p.asset_attached_at ?? null,
    linked_post_id: p.linked_post_id ?? null,
    results: p.results, note_count: p.note_count ?? 0,
  };
}
async function ownerId(store: Store, key: string): Promise<string> {
  const id = key === "keith" ? await store.siteOwnerId()
    : OWNER_EMAILS[key] ? await store.profileIdByEmail(OWNER_EMAILS[key]) : null;
  if (!id) throw new Refusal(`no active profile for owner "${key}"`);
  return id;
}
function assertFormatFits(platform: string, format: string | null | undefined) {
  if (!format) return;
  const ok = PLATFORM_FORMATS[platform];
  if (!ok) throw new Refusal(`unknown platform ${platform}`);
  if (!ok.includes(format)) throw new Refusal(`format ${format} is not a ${platform} format (use ${ok.join(" / ")})`);
}

function assertOnly(input: Record<string, unknown>, allowed: string[], tool: string) {
  const extra = Object.keys(input).filter((k) => !allowed.includes(k));
  if (extra.length) {
    const fc = extra.find((k) => /^(caption|final_caption)$/.test(k));
    if (fc) throw new Refusal(`${tool} cannot touch the final caption - that is Janelle's. Write claude_caption instead.`);
    throw new Refusal(`${tool} does not accept: ${extra.join(", ")}`);
  }
}
function assertPatchSafe(patch: Record<string, unknown>, allowed: Set<string> = WRITABLE) {
  for (const k of Object.keys(patch)) {
    if (!allowed.has(k)) throw new Error(`internal: connector tried to write ${k}`);
  }
}

// ---- the tools (log_results is further down) ----------------------------------------------------------
export async function listPosts(store: Store, input: {
  from: string; to: string; stage?: string; account?: string; platform?: string; owner?: string;
}) {
  assertOnly(input, ["from", "to", "stage", "account", "platform", "owner"], "list_posts");
  const r = rangeIso(input.from, input.to);
  const owner = input.owner ? await ownerId(store, input.owner) : undefined;
  const rows = await store.listPosts({ ...r, stage: input.stage, account: input.account, platform: input.platform, ownerId: owner });
  return { range: { from: input.from, to: input.to, timezone: TZ }, count: rows.length, posts: rows.map(shapePost) };
}

export async function createPostSkeleton(store: Store, input: {
  title: string; scheduled_at: string; account: string; format: string; phase: string; brief?: string;
  platform?: string; owner?: string; co_owner?: string;
}) {
  assertOnly(input, ["title", "scheduled_at", "account", "format", "phase", "brief", "platform", "owner", "co_owner"], "create_post_skeleton");
  if (input.co_owner && (input.platform || "instagram") !== "both") throw new Refusal("co_owner is only for platform both (YouTube side + Instagram side)");
  const platform = input.platform || "instagram";
  assertFormatFits(platform, input.format);
  const title = input.title.trim();
  if (!title) throw new Refusal("title is empty");
  const at = new Date(input.scheduled_at);
  if (isNaN(at.getTime())) throw new Refusal("scheduled_at is not a date-time");
  const day = nyDayOf(at.toISOString());
  const r = rangeIso(day, day);
  const dupes = (await store.findByTitleBetween(title, r.fromIso, r.toIso))
    .filter((p) => p.title.trim().toLowerCase() === title.toLowerCase());
  if (dupes.length) throw new Refusal(`a post called "${title}" already exists on ${day} (id ${dupes[0].id})`);
  // Owner follows the platform unless one is named: YouTube / both -> Keith,
  // Instagram -> Janelle (288). A missing Janelle still creates the post unowned,
  // as before; a NAMED owner that cannot be found is refused.
  const ownerName = input.owner || DEFAULT_OWNER[platform];
  let owner: string | null;
  if (input.owner) owner = await ownerId(store, input.owner);
  else owner = ownerName === "keith" ? await store.siteOwnerId() : await store.profileIdByEmail(OWNER_EMAILS[ownerName]);
  // A "both" post is one item with two owners: Keith's YouTube side, Janelle's IG side.
  let co: string | null = null, coName: string | null = null;
  if (platform === "both") {
    coName = input.co_owner || DEFAULT_CO_OWNER;
    co = input.co_owner ? await ownerId(store, input.co_owner) : await store.profileIdByEmail(OWNER_EMAILS[DEFAULT_CO_OWNER]);
    if (co && co === owner) { co = null; coName = null; }
  }
  const row = {
    title, scheduled_for: at.toISOString(), account: input.account, format: input.format,
    phase: input.phase, brief: input.brief?.trim() || null, platform,
    stage: "idea", owner_id: owner, co_owner_id: co,          // always idea
  };
  const p = await store.insertPost(row);
  return { created: shapePost(p), owner: owner ? ownerName : null, co_owner: co ? coName : null };
}

export async function updatePostDraft(store: Store, input: { id: string; brief?: string; claude_caption?: string }) {
  assertOnly(input, ["id", "brief", "claude_caption"], "update_post_draft");
  if (input.brief === undefined && input.claude_caption === undefined) {
    throw new Refusal("nothing to update - send a brief, a claude_caption, or both");
  }
  const p = await store.getPost(input.id);
  if (!p || p.deleted_at) throw new Refusal(`no post ${input.id}`);
  if (!DRAFTABLE.includes(p.stage)) {
    throw new Refusal(`"${p.title}" is at stage ${p.stage}; the connector only edits posts at idea or drafted`);
  }
  const patch: Record<string, unknown> = {};
  if (input.brief !== undefined) patch.brief = input.brief.trim() || null;
  if (input.claude_caption !== undefined) {
    const cap = input.claude_caption.trim();
    if (!cap) throw new Refusal("claude_caption is empty");
    patch.claude_caption = cap;
    patch.claude_drafted_at = new Date().toISOString();
    if (p.stage === "idea") patch.stage = "drafted";
  }
  assertPatchSafe(patch);
  const was = p.stage;
  const out = await store.updatePostIfStage(p.id, was, patch);
  if (!out) throw new Refusal(`"${p.title}" changed while this was being written; list it again and retry`);
  return { updated: shapePost(out), moved_to_drafted: was === "idea" && out.stage === "drafted" };
}

export async function addNote(store: Store, input: { id: string; text: string }) {
  assertOnly(input, ["id", "text"], "add_note");
  const text = input.text.trim();
  if (!text) throw new Refusal("note is empty");
  const p = await store.getPost(input.id);
  if (!p || p.deleted_at) throw new Refusal(`no post ${input.id}`);
  const n = await store.insertNote(p.id, text, NOTE_AUTHOR);
  return { note_id: n.id, post_id: p.id, author: NOTE_AUTHOR, created_at: n.created_at };
}

export async function getResults(store: Store, input: { from: string; to: string }) {
  assertOnly(input, ["from", "to"], "get_results");
  const r = rangeIso(input.from, input.to);
  const rows = await store.listPosted(r);
  return {
    range: { from: input.from, to: input.to, timezone: TZ }, count: rows.length,
    with_results: rows.filter((p) => p.results && Object.keys(p.results).length).length,
    posts: rows.map((p) => ({ ...shapePost(p), posted_at: p.posted_at ?? null })),
  };
}

// log_results writes the results field and NOTHING else, and only once a post
// is posted. Metrics given are merged over what is on file, so logging comments
// later never erases the views logged earlier.
export const RESULT_METRICS = ["views", "likes", "comments", "shares", "saves"] as const;
export const RESULTS_WRITABLE = new Set(["results"]);
export const MAX_METRIC = 1_000_000_000;

export async function logResults(store: Store, input: {
  id: string; views?: number; likes?: number; comments?: number; shares?: number; saves?: number;
}) {
  assertOnly(input, ["id", ...RESULT_METRICS], "log_results");
  const given: Record<string, number> = {};
  for (const k of RESULT_METRICS) {
    const v = (input as Record<string, unknown>)[k];
    if (v === undefined) continue;
    if (typeof v !== "number" || !Number.isInteger(v) || v < 0 || v > MAX_METRIC) {
      throw new Refusal(`${k} must be a whole number from 0 to ${MAX_METRIC}`);
    }
    given[k] = v;
  }
  if (!Object.keys(given).length) throw new Refusal(`nothing to log - send at least one of ${RESULT_METRICS.join(", ")}`);
  const p = await store.getPost(input.id);
  if (!p || p.deleted_at) throw new Refusal(`no post ${input.id}`);
  if (p.stage !== "posted") throw new Refusal(`"${p.title}" is at stage ${p.stage}; results can only be logged on a posted post`);
  const patch = { results: { ...(p.results || {}), ...given } };
  for (const k of Object.keys(patch)) {
    if (!RESULTS_WRITABLE.has(k)) throw new Error(`internal: log_results tried to write ${k}`);
  }
  const out = await store.updatePostIfStage(p.id, "posted", patch);
  if (!out) throw new Refusal(`"${p.title}" changed while this was being written; list it again and retry`);
  return { updated: shapePost(out), logged: given };
}

// update_post_meta: Claude moves things (title, date/time, platform, format,
// owner) once Keith has agreed the move in chat. Never at `posted`; at
// approved / scheduled only with keith_approved: true AND a reason, and then the
// owner is told. Never stage, account, either caption or results - those are
// not in its input schema, not in META_WRITABLE, and refused here by name.
const fmtNy = (iso: string | null | undefined) => iso
  ? new Intl.DateTimeFormat("en-US", { timeZone: TZ, weekday: "short", month: "short", day: "numeric", hour: "numeric", minute: "2-digit" }).format(new Date(iso))
    .replace(/[\u202f\u00a0]/g, " ")   // some ICU builds put a narrow no-break space before PM
  : "no date";
export async function updatePostMeta(store: Store, input: {
  id: string; title?: string; scheduled_at?: string; platform?: string; format?: string; owner?: string;
  co_owner?: string | null; keith_approved?: boolean; reason?: string;
}) {
  const FIELDS = ["title", "scheduled_at", "platform", "format", "owner", "co_owner"];
  const extra = Object.keys(input).filter((k) => !["id", ...FIELDS, "keith_approved", "reason"].includes(k));
  if (extra.length) {
    if (extra.some((k) => /^(caption|final_caption|claude_caption)$/.test(k))) throw new Refusal("update_post_meta cannot touch either caption");
    if (extra.some((k) => /^(stage|account|results)$/.test(k))) throw new Refusal(`update_post_meta cannot change ${extra.join(", ")}`);
    throw new Refusal(`update_post_meta does not accept: ${extra.join(", ")}`);
  }
  if (!FIELDS.some((k) => (input as Record<string, unknown>)[k] !== undefined)) {
    throw new Refusal("nothing to change - send at least one of title, scheduled_at, platform, format, owner, co_owner");
  }
  const p = await store.getPost(input.id);
  if (!p || p.deleted_at) throw new Refusal(`no post ${input.id}`);
  if (p.stage === "posted") throw new Refusal(`"${p.title}" is posted; a posted post is history and cannot be moved`);
  const reason = (input.reason || "").trim();
  const gated = NEEDS_APPROVAL.includes(p.stage);
  if (gated && input.keith_approved !== true) {
    throw new Refusal(`"${p.title}" is ${p.stage}; moving it needs keith_approved: true (Keith agreed in chat) and a reason`);
  }
  if (gated && !reason) throw new Refusal(`"${p.title}" is ${p.stage}; say why in reason`);

  const patch: Record<string, unknown> = {};
  const changes: { field: string; from: unknown; to: unknown }[] = [];
  if (input.title !== undefined) {
    const t = input.title.trim();
    if (!t) throw new Refusal("title is empty");
    if (t !== p.title) { patch.title = t; changes.push({ field: "title", from: p.title, to: t }); }
  }
  if (input.scheduled_at !== undefined) {
    const at = new Date(input.scheduled_at);
    if (isNaN(at.getTime())) throw new Refusal("scheduled_at is not a date-time");
    const iso = at.toISOString();
    if (!p.scheduled_for || Date.parse(p.scheduled_for) !== at.getTime()) {
      patch.scheduled_for = iso; changes.push({ field: "scheduled_at", from: p.scheduled_for, to: iso });
    }
  }
  const curPlatform = p.platform || "instagram";
  if (input.platform !== undefined && input.platform !== curPlatform) {
    patch.platform = input.platform; changes.push({ field: "platform", from: curPlatform, to: input.platform });
  }
  if (input.format !== undefined && input.format !== p.format) {
    patch.format = input.format; changes.push({ field: "format", from: p.format, to: input.format });
  }
  if (patch.platform !== undefined || patch.format !== undefined) {
    assertFormatFits(String(patch.platform ?? curPlatform), (patch.format ?? p.format) as string | null);
  }
  const oldOwner = p.owner_id ?? null;
  if (input.owner !== undefined) {
    const id = await ownerId(store, input.owner);
    if (id !== oldOwner) { patch.owner_id = id; changes.push({ field: "owner", from: ownerKey(p), to: input.owner }); }
  }
  // Co-owner follows the platform: only "both" has one (default Janelle's IG side).
  const newPlatform = String(patch.platform ?? curPlatform);
  const oldCo = p.co_owner_id ?? null;
  let co: string | null = oldCo;
  if (newPlatform !== "both") {
    if (input.co_owner) throw new Refusal("co_owner is only for platform both");
    co = null;
  } else if (input.co_owner !== undefined) {
    co = input.co_owner ? await ownerId(store, input.co_owner) : null;
  } else if (!oldCo) {
    co = await store.profileIdByEmail(OWNER_EMAILS[DEFAULT_CO_OWNER]);
  }
  if (co && co === (patch.owner_id ?? oldOwner)) co = null;
  if (co !== oldCo) {
    patch.co_owner_id = co;
    changes.push({ field: "co_owner", from: coOwnerKey(p), to: co ? (input.co_owner || DEFAULT_CO_OWNER) : null });
  }
  if (!changes.length) return { updated: shapePost(p), changed: [], note_id: null, notified: [] };
  assertPatchSafe(patch, META_WRITABLE);

  const out = await store.updatePostIfStage(p.id, p.stage, patch);
  if (!out) throw new Refusal(`"${p.title}" changed while this was being written; list it again and retry`);

  const show = (c: { field: string; from: unknown; to: unknown }, v: unknown) =>
    c.field === "scheduled_at" ? fmtNy(v as string) : (v ?? "none");
  const summary = changes.map((c) => `${c.field} ${show(c, c.from)} -> ${show(c, c.to)}`).join("; ");
  const note = await store.insertNote(p.id, `Claude changed ${summary}.` +
    (reason ? ` Reason: ${reason}` : "") + (input.keith_approved ? " (Keith approved in chat.)" : ""), NOTE_AUTHOR);

  const notified: string[] = [];
  if (gated) {
    const first = changes.find((c) => c.field === "scheduled_at") || changes[0];
    const title = `Claude moved "${out.title}" from ${show(first, first.from)} to ${show(first, first.to)}: ${reason}`;
    const who = new Set([out.owner_id, oldOwner, out.co_owner_id, oldCo].filter(Boolean) as string[]);
    for (const uid of who) { await store.notify(uid, title.slice(0, 300), `Changed: ${summary}`, p.id); notified.push(uid); }
  }
  return { updated: shapePost(out), changed: changes, note_id: note.id, notified, log_detail: JSON.stringify({ changes, reason, keith_approved: !!input.keith_approved }).slice(0, 1500) };
}

export const TOOLS = {
  log_results: logResults,
  list_posts: listPosts,
  create_post_skeleton: createPostSkeleton,
  update_post_draft: updatePostDraft,
  add_note: addNote,
  get_results: getResults,
  update_post_meta: updatePostMeta,
} as const;
export type ToolName = keyof typeof TOOLS;

// One entry point for every call: run it, log it, and turn a refusal into an
// answer the model can read rather than a transport error.
export async function runTool(store: Store, name: string, input: Record<string, unknown>) {
  const fn = (TOOLS as Record<string, (s: Store, i: any) => Promise<unknown>>)[name];
  const postId = typeof input?.id === "string" ? input.id : null;
  if (!fn) {
    await store.log({ tool: name, post_id: postId, ok: false, detail: "unknown tool" }).catch(() => {});
    return { ok: false, error: `there is no tool called ${name}` };
  }
  try {
    const result = await fn(store, input) as Record<string, any>;
    const id = postId ?? result?.created?.id ?? null;
    // A tool may hand back what it changed (old -> new) for the log; it is not
    // part of the answer the model reads.
    const detail = typeof result?.log_detail === "string" ? result.log_detail : undefined;
    if (detail !== undefined) delete result.log_detail;
    await store.log({ tool: name, post_id: id, ok: true, ...(detail ? { detail } : {}) }).catch(() => {});
    return { ok: true, result };
  } catch (e) {
    const msg = e instanceof Error ? e.message : String(e);
    await store.log({ tool: name, post_id: postId, ok: false, detail: msg.slice(0, 500) }).catch(() => {});
    if (e instanceof Refusal) return { ok: false, refused: true, error: msg };
    return { ok: false, error: "the connector hit an error: " + msg };
  }
}
