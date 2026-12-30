import { test } from "node:test";
import assert from "node:assert/strict";
import { STEPS, nextStep, feedCall, feedProblems, finalStatus, savedOf } from "./steps.ts";

test("steps run in order and end", () => { assert.deepEqual([...STEPS].map(nextStep), ["tm", "dice", "dice2", "match", "scan", "done"]); });
test("the two DICE windows meet with no gap, in New York days", () => {
  const now = new Date("2026-12-31T03:30:00Z"); // still Dec 30 in New York
  const a = feedCall("dice", now).body, b = feedCall("dice2", now).body;
  assert.equal(a.from, "2026-12-30"); assert.equal(a.to, "2027-02-10"); assert.equal(b.from, "2027-02-11"); assert.equal(b.to, "2027-03-24");
});
test("a whole pull is not a problem", () => {
  assert.deepEqual(feedProblems("dice", { success: true, status: "OK", saved: 508, search_failed: [], search_capped: [], details_missing: 0, prune_skipped: null, not_reached: 0, dropped_over_cap: 0 }), []);
  assert.deepEqual(feedProblems("ra", { success: true, truncated: false, prune_skipped: null, events_saved: 802, share_links_unread: ["x"] }), []);
});
test("every kind of gap is reported", () => {
  const p = feedProblems("dice", { success: true, search_failed: ["techno"], search_capped: ["house"], details_missing: 3, prune_skipped: "too few", not_reached: 9, dropped_over_cap: 2, artist_error: "x" });
  assert.equal(p.length, 7);
  assert.equal(feedProblems("ra", null).length, 1);
});
test("status: a lost feed fails the night, a lost scan does not", () => {
  assert.equal(finalStatus(["dice"], ["x"]), "failed"); assert.equal(finalStatus(["scan"], ["x"]), "partial"); assert.equal(finalStatus([], []), "ok");
});
test("saved reads each source's own field", () => { assert.deepEqual([{ events_saved: 5 }, { edm_saved: 4 }, { saved: 3 }, null].map(savedOf), [5, 4, 3, 0]); });
