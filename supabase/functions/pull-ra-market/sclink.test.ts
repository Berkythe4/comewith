// node --experimental-strip-types --test supabase/functions/pull-ra-market/sclink.test.ts
import test from "node:test";
import assert from "node:assert/strict";
import { isGone, isShareCode, pool, profileFromRedirect, resolveShareCode, scSlug } from "./sclink.ts";

test("a profile link is cleaned to its profile", () => {
  assert.equal(scSlug("https://www.soundcloud.com/redaxes"), "redaxes");
  assert.equal(scSlug("https://www.soundcloud.com//idriss-dib"), "idriss-dib");
  assert.equal(scSlug("https://www.soundcloud.com/venusinbrat?utm_source=clipboard"), "venusinbrat");
  assert.equal(scSlug("https://soundcloud.com/ame/sets/x"), "ame");
});
test("links that are not a profile are refused", () => {
  for (const u of ["https://www.soundcloud.com/tracks", "https://www.soundcloud.com/", "https://www.soundcloud.com/https://cyclops-italy", "https://example.com/ame", "", null]) assert.equal(scSlug(u), null, String(u));
});
test("share codes are told apart from profile names", () => {
  for (const c of ["xrlcKkJvlMas4yBtV3", "T59ZnNkzKvSLct9A7", "SyCCYvoy5Rl9JqaraN"]) assert.ok(isShareCode(c), c);
  for (const c of ["user-673194564", "portable-aka-bodycode", "crossanova", "sarindipitysounds", "OfficialMusicPage", "Birukt"]) assert.ok(!isShareCode(c), c);
});
test("a share code counts only when it leads to a profile", async () => {
  assert.equal(profileFromRedirect("https://soundcloud.com/jenymichelle?si=abc"), "https://soundcloud.com/jenymichelle");
  assert.equal(profileFromRedirect("https://soundcloud.com/technotherapyus/aga-at-merge-2026?si=x"), null);
  const f = async () => new Response(null, { status: 302, headers: { location: "https://soundcloud.com/max_sprauer?ref=x" } });
  assert.equal(await resolveShareCode("P4VLcZt54X52Tgy7Rl", f), "https://soundcloud.com/max_sprauer");
  assert.equal(await resolveShareCode("x", async () => { throw new Error("down"); }), null);
});
test("only a 404 means gone", async () => {
  assert.equal(await isGone("u", async () => new Response("", { status: 404 })), true);
  assert.equal(await isGone("u", async () => new Response("", { status: 429 })), false);
  assert.equal(await isGone("u", async () => { throw new Error("timeout"); }), false);
});
test("pool runs every item once", async () => {
  const seen: number[] = [];
  await pool([1, 2, 3, 4, 5], 2, async (x) => { seen.push(x); });
  assert.deepEqual(seen.sort(), [1, 2, 3, 4, 5]);
});
