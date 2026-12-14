// Block Planner rules.   node --test supabase/functions/block-planner/
//
// No Google, no database. Real description shapes from the Come With calendar
// (2026-12-04) are used where it matters.

import { test } from "node:test";
import assert from "node:assert/strict";
import * as core from "./core.ts";
import * as G from "./google.ts";
import { cwProject, validatePatch, jsdopsAdapter, adapterFor, setJsdConfig } from "./adapters.ts";

const CW = "46aa89f63f031880a8f7913033cf2f19d90d9fea72fd262bceeaf1f8ab88191f@group.calendar.google.com";
const REAL = "Prep week for Keith's next episode. planner_key: cwr-playlist";

test("allowlist: the five calendars pass, everything else is refused", () => {
  assert.equal(Object.keys(core.ALLOWED_CALENDARS).length, 5);
  assert.equal(core.ALLOWED_CALENDARS["c_e14a9ebeba2036b9aa7f653290f31900089fd68e467e587809e7ff20f4c98712@group.calendar.google.com"]?.label, "Dev Work");
  for (const id of Object.keys(core.ALLOWED_CALENDARS)) assert.doesNotThrow(() => core.assertWritable(id));
  for (const bad of ["en.usa#holiday@group.v.calendar.google.com", "someone@gmail.com", "", null, undefined, 42, "BERKY@comewith.org"]) {
    assert.throws(() => core.assertWritable(bad), (e: any) => e.code === "calendar_not_allowed");
  }
});

test("planner_key parses from plain text and from Google's HTML", () => {
  assert.equal(core.parsePlannerKey(REAL), "cwr-playlist");
  assert.equal(core.parsePlannerKey("Time block.<br>planner_key: <b>cw-admin</b>"), "cw-admin"); // bolded in Google's editor
  assert.equal(core.parsePlannerKey("Time block.<br>planner_key: cw-admin"), "cw-admin");
  assert.equal(core.parsePlannerKey("Dinner with Sam"), null);
  assert.equal(core.parsePlannerKey(null), null);
});

test("checklist round-trips and never loses the planner_key line", () => {
  const items = [
    { title: "Pick 30 tracks", done: false, chip: "CWR" },
    { title: "Book Signal", done: true, chip: "DI" },
  ];
  const d = core.buildDescription(REAL, items, "abc_20261204T200000Z");
  assert.equal(d.split("\n")[0], "☐ Pick 30 tracks — CWR");
  assert.equal(d.split("\n")[1], "☑ Book Signal — DI");
  assert.ok(d.includes(REAL));
  assert.ok(d.endsWith("Open in planner: https://comewith.org/planner?block=abc_20261204T200000Z"));
  assert.equal(core.parsePlannerKey(d), "cwr-playlist");
  assert.equal(core.stripPlannerDecor(d), REAL);
  // rebuilding over an already-decorated description does not stack
  const again = core.buildDescription(d, items, "abc_20261204T200000Z");
  assert.equal(again, d);
  // no tasks -> exactly the original
  assert.equal(core.buildDescription(d, [], "abc"), REAL);
  assert.doesNotThrow(() => core.assertKeepsKey(REAL, d));
  assert.throws(() => core.assertKeepsKey(REAL, "☐ x — CW"), (e: any) => e.code === "key_lost");
});

test("checklist titles are single-line and capped", () => {
  assert.equal(core.checklistLine({ title: "a\nb   c", done: false, chip: "CW" }), "☐ a b c — CW");
  const many = Array.from({ length: 70 }, (_, i) => ({ title: `t${i}`, done: false, chip: "CW" }));
  const d = core.buildDescription(REAL, many, "x");
  assert.equal(d.split("\n").filter((l) => l.startsWith("☐")).length, 61);
  assert.equal(core.stripPlannerDecor(d), REAL);
});

test("strip leaves a description the planner never touched alone", () => {
  assert.equal(core.stripPlannerDecor("☐ not ours\nbut no separator"), "but no separator"); // leading boxes are always ours
  assert.equal(core.stripPlannerDecor("Line one\n\nLine two"), "Line one\n\nLine two");
  assert.equal(core.stripPlannerDecor(""), "");
});

test("patch body is description only - no reminders, no times, no recurrence", () => {
  assert.deepEqual(Object.keys(core.patchBody("x")), ["description"]);
  assert.deepEqual([...core.PATCH_FIELDS], ["description"]);
  assert.throws(() => core.patchBody("x".repeat(8001)));
});

test("event -> row: timed, all-day (ET midnight incl. DST), instance id kept", () => {
  const ev = {
    id: "lbaacttcgqmd73n0an5ljube7c_20261204T200000Z", recurringEventId: "lbaacttcgqmd73n0an5ljube7c",
    summary: "CWR Playlist", description: REAL, status: "confirmed",
    start: { dateTime: "2026-12-04T15:00:00-05:00" }, end: { dateTime: "2026-12-04T17:30:00-05:00" },
    originalStartTime: { dateTime: "2026-12-04T15:00:00-05:00" },
  };
  const r = core.toBlockRow(ev, CW, "owner", "2026-12-04T00:00:00Z")!;
  assert.equal(r.gcal_event_id, ev.id);
  assert.equal(r.planner_key, "cwr-playlist");
  assert.equal(r.start_at, "2026-12-04T20:00:00.000Z");
  assert.equal(r.end_at, "2026-12-04T22:30:00.000Z");
  assert.equal(core.zonedMidnight("2026-12-10"), "2026-12-10T05:00:00.000Z");
  assert.equal(core.zonedMidnight("2027-03-20"), "2027-03-20T04:00:00.000Z"); // after DST starts
  const ad = core.toBlockRow({ id: "a", start: { date: "2026-12-10" }, end: { date: "2026-12-11" } }, CW, "o", "n")!;
  assert.equal(ad.all_day, true);
});

test("moved = same id, new times", () => {
  const prev = { start_at: "2026-12-04T20:00:00.000Z", end_at: "2026-12-04T22:30:00.000Z" };
  assert.equal(core.movedFrom(prev, { ...prev }), null);
  assert.equal(core.movedFrom(prev, { start_at: "2026-12-05T20:00:00.000Z", end_at: "2026-12-05T22:30:00.000Z" }), prev.start_at);
  assert.equal(core.movedFrom(undefined, prev), null);
});

test("adapters: project chips, patch validation, JSD stub refuses clearly", async () => {
  assert.equal(cwProject({ title: "x", event: { series: "Dance Infusion" } }), "DI");
  assert.equal(cwProject({ title: "x", station_id: "s" }), "CWR");
  assert.equal(cwProject({ title: "x", pillar: "radio" }), "CWR");
  assert.equal(cwProject({ title: "x", event: { series: "Come With Consulting" } }), "CWC");
  assert.equal(cwProject({ title: "FFBJ deck" }), "FFBJ");
  assert.equal(cwProject({ title: "JSD Amazon", pillar: "jsd" }), "JSD");
  assert.equal(cwProject({ title: "FFBJ Tool dev", pillar: "ffbj" }), "FFBJ");
  assert.equal(cwProject({ title: "Venue - Confirm Signal / Frick Frack", event: { series: "Dance Infusion" } }), "DI");
  assert.equal(cwProject({ title: "Book venue" }), "CW");
  assert.deepEqual(validatePatch({ title: " New ", due: "2026-12-10", priority: "high", notes: "" }),
    { title: "New", due_date: "2026-12-10", priority: "high", description: null });
  assert.throws(() => validatePatch({ title: "  " }));
  assert.throws(() => validatePatch({ priority: "urgent" }));
  assert.throws(() => validatePatch({ due: "12/10" }));
  // JSD Ops with no link configured: unavailable, and every call refuses
  setJsdConfig(null);
  assert.equal(jsdopsAdapter.status().available, false);
  await assert.rejects(() => jsdopsAdapter.setDone({} as any, "1", true));
  setJsdConfig(undefined);
  assert.throws(() => adapterFor("ffbj"));
});

// ---- Google client against a fake fetch ------------------------------------
async function fakeKey(): Promise<string> {
  const kp = await crypto.subtle.generateKey({ name: "RSASSA-PKCS1-v1_5", modulusLength: 2048, publicExponent: new Uint8Array([1, 0, 1]), hash: "SHA-256" }, true, ["sign", "verify"]);
  const der = new Uint8Array(await crypto.subtle.exportKey("pkcs8", kp.privateKey));
  const b64 = btoa(String.fromCharCode(...der)).replace(/(.{64})/g, "$1\n");
  return JSON.stringify({ client_email: "planner@test.iam.gserviceaccount.com", private_key: `-----BEGIN PRIVATE KEY-----\n${b64}\n-----END PRIVATE KEY-----\n` });
}

test("google: a write to an unlisted calendar is refused before ANY network call", async () => {
  const calls: string[] = [];
  G._setFetch((async (u: any) => { calls.push(String(u)); return new Response("{}"); }) as any);
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? "{}" : undefined));
  await assert.rejects(() => G.patchDescription("someone-else@group.calendar.google.com", "x", "y"), (e: any) => e.code === "calendar_not_allowed");
  await assert.rejects(() => G.listInstances("en.usa#holiday@group.v.calendar.google.com", "a", "b"), (e: any) => e.code === "calendar_not_allowed");
  assert.equal(calls.length, 0);
});

test("google: not configured is NotConfigured, not a crash", async () => {
  G._setEnv(() => undefined);
  assert.equal(G.configured(), false);
  await assert.rejects(() => G.getEvent(CW, "x"), (e: any) => e instanceof G.NotConfigured);
});

test("google: PATCH goes to the INSTANCE with description only and sendUpdates=none", async () => {
  const key = await fakeKey();
  const calls: { url: string; init: any }[] = [];
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? key : undefined));
  G._setFetch((async (u: any, init: any) => {
    calls.push({ url: String(u), init });
    if (String(u).includes("oauth2")) {
      const assertion = new URLSearchParams(init.body).get("assertion")!;
      const claim = JSON.parse(atob(assertion.split(".")[1].replace(/-/g, "+").replace(/_/g, "/")));
      assert.equal(claim.scope, "https://www.googleapis.com/auth/calendar.events");
      assert.equal(claim.sub, undefined);
      return new Response(JSON.stringify({ access_token: "tok", expires_in: 3600 }));
    }
    return new Response(JSON.stringify({ id: "inst_1", description: JSON.parse(init.body).description }));
  }) as any);
  await G.patchDescription(CW, "series_20261204T200000Z", "☐ a — CW\n──────────\nplanner_key: cw-admin");
  const p = calls.find((c) => c.init?.method === "PATCH")!;
  assert.ok(p.url.includes("/events/series_20261204T200000Z?sendUpdates=none"));
  assert.deepEqual(Object.keys(JSON.parse(p.init.body)), ["description"]);
  assert.ok(!/reminder/i.test(p.init.body));
});

test("google: a failed page makes the read INCOMPLETE (so nothing is flagged deleted)", async () => {
  const key = await fakeKey();
  G._setEnv((k) => (k === "GOOGLE_SA_JSON" ? key : undefined));
  let n = 0;
  G._setFetch((async (u: any) => {
    if (String(u).includes("oauth2")) return new Response(JSON.stringify({ access_token: "t", expires_in: 3600 }));
    n++;
    return n === 1 ? new Response(JSON.stringify({ items: [{ id: "a" }], nextPageToken: "p2" }))
      : new Response(JSON.stringify({ error: { message: "rate" } }), { status: 429 });
  }) as any);
  const r = await G.listInstances(CW, "2026-12-01T00:00:00Z", "2027-01-01T00:00:00Z");
  assert.equal(r.complete, false);
  assert.equal(r.items.length, 1);
});

test("google OAuth mode (260): refresh grant, revoked token says what to do, key wins if both", async () => {
  const env: Record<string, string> = { GOOGLE_OAUTH_CLIENT_ID: "cid", GOOGLE_OAUTH_CLIENT_SECRET: "sec" };
  G._setEnv((k) => env[k]);
  G.setOAuthRefreshToken(null);
  assert.equal(G.mode(), null);
  assert.equal(G.oauthClientReady(), true);
  G.setOAuthRefreshToken("1//rt");
  assert.equal(G.mode(), "oauth");
  const sent: any[] = [];
  G._setFetch((async (u: any, init: any) => {
    if (String(u).includes("oauth2")) { sent.push(Object.fromEntries(new URLSearchParams(init.body))); return new Response(JSON.stringify({ access_token: "at", expires_in: 3600 })); }
    return new Response(JSON.stringify({ items: [] }));
  }) as any);
  const r = await G.listInstances(CW, "2026-12-01T00:00:00Z", "2027-01-01T00:00:00Z");
  assert.equal(r.complete, true);
  assert.deepEqual(sent[0], { grant_type: "refresh_token", refresh_token: "1//rt", client_id: "cid", client_secret: "sec" });
  G.setOAuthRefreshToken("1//revoked");
  G._setFetch((async () => new Response(JSON.stringify({ error: "invalid_grant" }), { status: 400 })) as any);
  await assert.rejects(() => G.getEvent(CW, "x"), /Connect Google/);
  env.GOOGLE_SA_JSON = "{}";
  assert.equal(G.mode(), "service_account");
  G.setOAuthRefreshToken(null);
});

// ---- 264 -----------------------------------------------------------------------
test("scope: Keith keeps his five; a teammate gets only their own comewith.org main calendar", () => {
  const keith = { isSiteOwner: true, email: "berky@comewith.org" };
  const martin = { isSiteOwner: false, email: "Martin@comewith.org" };
  assert.equal(core.isAllowedFor(CW, keith), true);
  assert.equal(core.isAllowedFor("martin@comewith.org", keith), false);
  assert.equal(core.isAllowedFor("martin@comewith.org", martin), true);
  for (const bad of [CW, "berky@comewith.org", "planner:abc", "", null]) assert.equal(core.isAllowedFor(bad, martin), false);
  assert.equal(core.isAllowedFor("x@gmail.com", { isSiteOwner: false, email: "x@gmail.com" }), false);
  assert.equal(core.isAllowedFor(CW, null), false);
});

test("series: validation, key, instances in New York time across DST", () => {
  assert.throws(() => core.validateSeries({ title: "", weekdays: [1], start_time: "09:00", end_time: "10:00" }), /name/);
  assert.throws(() => core.validateSeries({ title: "A", weekdays: [], start_time: "09:00", end_time: "10:00" }), /day/);
  assert.throws(() => core.validateSeries({ title: "A", weekdays: [1], start_time: "11:00", end_time: "10:00" }), /end after/);
  const v = core.validateSeries({ title: "  Deep   work ", weekdays: [3, 1, 1, 9], start_time: "09:00", end_time: "11:30" });
  assert.deepEqual(v.weekdays, [1, 3]);
  assert.equal(v.title, "Deep work");
  assert.equal(core.slugKey("Café / Admin!!"), "cafe-admin");
  assert.equal(core.slugKey("!!!"), "block");
  const s: any = { id: "s1", title: "Admin", planner_key: "admin", weekdays: [1, 3], start_time: "09:00", end_time: "11:00", starts_on: "2026-03-01", ends_on: null, active: true };
  const inst = core.seriesInstances(s, "2026-03-02", "2026-03-11");   // DST starts Sun 2026-03-08
  assert.deepEqual(inst.map((i) => i.date), ["2026-03-02", "2026-03-04", "2026-03-09", "2026-03-11"]);
  assert.equal(inst[0].start_at, "2026-03-02T14:00:00.000Z");        // EST
  assert.equal(inst[2].start_at, "2026-03-09T13:00:00.000Z");        // EDT
  assert.equal(inst[0].gcal_event_id, "loc-s1-20260302");
  assert.deepEqual(core.seriesInstances({ ...s, google_event_id: "g" }, "2026-03-02", "2026-03-11"), []);
  assert.deepEqual(core.seriesInstances({ ...s, active: false }, "2026-03-02", "2026-03-11"), []);
  assert.equal(core.seriesInstances({ ...s, ends_on: "2026-03-04" }, "2026-03-02", "2026-03-11").length, 2);
});

test("series insert body: fixed fields, no reminders, carries planner_key, weekly rule", () => {
  const s: any = { id: "s1", title: "Admin", planner_key: "admin", weekdays: [1, 3], start_time: "09:00", end_time: "11:00", starts_on: "2026-12-01", ends_on: "2027-03-31", active: true };
  const b = core.seriesEventBody(s, "2026-12-09"); // a Wednesday
  assert.deepEqual(Object.keys(b).sort(), [...core.INSERT_FIELDS].sort());
  assert.equal(b.start.dateTime, "2026-12-09T09:00:00");
  assert.equal(b.start.timeZone, "America/New_York");
  assert.deepEqual(b.recurrence, ["RRULE:FREQ=WEEKLY;BYDAY=MO,WE;UNTIL=20270331T235959Z"]);
  assert.deepEqual(b.reminders, { useDefault: false, overrides: [] });
  assert.equal(core.parsePlannerKey(b.description), "admin");
  assert.doesNotThrow(() => core.assertInsertBody(b));
  assert.throws(() => core.assertInsertBody({ ...b, attendees: [] }), (e: any) => e.code === "bad_insert");
  assert.throws(() => core.assertInsertBody({ ...b, reminders: { useDefault: true } }), (e: any) => e.code === "bad_insert");
  assert.throws(() => core.assertInsertBody({ ...b, description: "no key" }), (e: any) => e.code === "bad_insert");
  assert.throws(() => core.seriesEventBody({ ...s, ends_on: "2026-12-01" }, "2026-12-09"), (e: any) => e.code === "no_occurrence");
});

test("checklist: worked line, and strip removes it", () => {
  assert.equal(core.checklistLine({ title: "A", done: false, worked: true, chip: "CW" }), "◐ A — CW (worked on)");
  assert.equal(core.checklistLine({ title: "A", done: true, worked: true, chip: "CW" }), "☑ A — CW");
  const d = core.buildDescription(REAL, [{ title: "A", done: false, worked: true, chip: "CW" }, { title: "B", done: false, chip: "CW" }], "x");
  assert.equal(core.stripPlannerDecor(d), REAL);
});
