// node --test supabase/functions/sc-connect/radio_post.test.ts
//
// Go live's calendar item: one SQL rule (289, social_release_card), called by
// both paths with the same arguments.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { radioReleaseArgs } from "./radio_post.ts";

test("rpc arguments: station, page url, description capped at 1000", () => {
  const a = radioReleaseArgs({ id: "st-1", station_no: 15, name: "Come With Radio Ep11" }, "a".repeat(1500), "https://comewith.org/radio.html?s=x");
  assert.equal(a.p_station, "st-1");
  assert.equal(a.p_url, "https://comewith.org/radio.html?s=x");
  assert.equal(a.p_caption.length, 1000);
  assert.equal(radioReleaseArgs({ id: "s", station_no: 1, name: "x" }, null, "u").p_caption, "");
});

test("sc-connect's finalize goes through social_release_card and inserts no card itself", () => {
  const src = readFileSync(new URL("./index.ts", import.meta.url), "utf8");
  assert.match(src, /admin\.rpc\("social_release_card", radioReleaseArgs\(/);
  assert.equal((src.match(/from\("social_posts"\)\.insert\(/g) || []).length, 0, "no second, separate card");
});

test("the scheduled path (radio_publish_station, 289) calls the same function", () => {
  const sql = readFileSync(new URL("../../migrations/289_social_co_owner_one_release_item.sql", import.meta.url), "utf8");
  assert.match(sql, /perform public\.social_release_card\(p_id,/);
  assert.match(sql, /create or replace function public\.social_release_card\(p_station uuid, p_url text, p_caption text\)/);
});
