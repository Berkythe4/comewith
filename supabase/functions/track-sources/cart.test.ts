import test from "node:test";
import assert from "node:assert/strict";
import { addToCart, beatportTrackId } from "./cart.ts";
import { beatportScore, pickBeatport, storeQueries } from "./bpmatch.ts";

const n = (...a: string[]) => a.map((name) => ({ name }));
const song = (id: number | null) => ({ ref: "r" + id, title: "t", artist: "a", item_id: id });
function fake(opts: any = {}) {
  const cart: any[] = (opts.cart || []).map((id: number) => ({ id: 9000 + id, item: { id } }));
  const posts: any[] = [];
  const f: any = async (u: string, o: any = {}) => {
    const R = (s: number, b: unknown) => new Response(JSON.stringify(b), { status: s });
    if (opts.dead) return R(401, {});
    if (o.method === "POST") {
      const b = JSON.parse(o.body); posts.push(b);
      if (opts.expireAfter != null && posts.length > opts.expireAfter) return R(401, {});
      if (b.item_id === 7) return R(400, { AlreadyPurchased: {} });
      if (b.item_id === 8) return R(400, { detail: "no" });
      if (b.item_id !== 6) cart.push({ id: 9000 + b.item_id, item: { id: b.item_id } });
      return R(201, {});
    }
    if (/items/.test(u)) return R(200, opts.odd ? { what: 1 } : { tracks: cart });
    return R(200, { results: [{ id: 2, name: "hold-bin" }, { id: 1, name: "cart", default: true }] });
  };
  return { f, posts };
}

test("cart: added, already there, owned, failed, no link, and a 201 that did not land", async () => {
  const { f, posts } = fake({ cart: [5] });
  const r: any = await addToCart(f, "t", [song(1), song(1), song(5), song(7), song(8), song(null), song(6)], "ua");
  assert.deepEqual(r.items.map((x: any) => x.status), ["added", "in_cart", "in_cart", "owned", "failed", "failed", "unconfirmed"]);
  assert.equal(r.after_count, 2);
  assert.deepEqual(posts.map((p) => p.item_id), [1, 7, 8, 6]);
  assert.equal(posts[0].cart, 1);
});
test("cart: expired token, before and during; unknown shape adds nothing", async () => {
  assert.equal((await addToCart(fake({ dead: 1 }).f, "t", [song(1)], "u") as any).needs_token, true);
  const m: any = await addToCart(fake({ expireAfter: 1 }).f, "t", [song(1), song(2), song(3)], "u");
  assert.equal(m.needs_token, true);
  assert.deepEqual(m.items.map((x: any) => x.status), ["added", "not_tried", "not_tried"]);
  const odd = fake({ odd: 1 });
  assert.match((await addToCart(odd.f, "t", [song(1)], "u") as any).error, /shape/);
  assert.equal(odd.posts.length, 0);
});
test("only a real Beatport track link gives an id", () => {
  assert.equal(beatportTrackId("https://www.beatport.com/track/x-y/123"), 123);
  assert.equal(beatportTrackId("https://www.beatport.com/release/x/123"), null);
  assert.equal(beatportTrackId(null), null);
});

const hit = (t: string, a: string, c: any) => beatportScore(t, a, c);
test("remixes credited to the remixer are found", () => {
  const ok: [string, string, any][] = [
    ["Sing To The Moon - Laura Mvula (Klangkarussell Remix)", "Klangkarussell", { name: "Sing to the Moon", mix_name: "Klangkarussell Remix", artists: n("Laura Mvula"), remixers: n("Klangkarussell") }],
    ["DO 4 LOVE - Snoh Aalegra (Jackie Hollander Remix)", "Jackie Hollander", { name: "DO 4 LOVE", mix_name: "Jackie Hollander Remix", artists: n("Snoh Aalegra"), remixers: n("Jackie Hollander") }],
    ["Claude Von Stroke - Whos' Afraid Of Detroit - (Visionquest Remix)", "ryan_crosson", { name: "Who's Afraid Of Detroit?", mix_name: "Visionquest Remix", artists: n("Claude VonStroke"), remixers: n("Visionquest") }],
    ["Tiësto - Lethal Industry (Maddix Remix)", "Maddix", { name: "Lethal Industry", mix_name: "Maddix Extended Remix", artists: n("Tiësto"), remixers: n("Maddix") }],
    ["Malaa x Noizu - Music Sounds Better With You", "MALAA", { name: "Music Sounds Better With You", mix_name: "Extended Mix", artists: n("Malaa", "Noizu") }],
    ["Tim Green, Sébastien Léger - Embre", "Tim Green", { name: "Embre", mix_name: "Original Mix", artists: n("Tim Green", "Sébastien Léger") }],
    ["DAVÍ - Illusion (Original Mix)", "DAVI [Official]", { name: "Illusion", mix_name: "Original Mix", artists: n("DAVI") }],
  ];
  for (const [t, a, c] of ok) assert.ok(hit(t, a, c) >= 0.85, `${t} -> ${hit(t, a, c)}`);
});
test("wrong songs are refused", () => {
  assert.equal(hit("Talking", "Elderbrook", { name: "Talking", mix_name: "Original Mix", artists: n("Somebody Else") }), 0);
  assert.equal(hit("DO 4 LOVE - Snoh Aalegra (Jackie Hollander Remix)", "Jackie Hollander", { name: "Night Drive", mix_name: "Jackie Hollander Remix", artists: n("Other"), remixers: n("Jackie Hollander") }), 0);
  assert.equal(hit("Fatboy Slim - Praise You (Maribou State Remix)", "Fatboy Slim", { name: "Praise You", mix_name: "Original Mix", artists: n("Fatboy Slim") }), 0);
  assert.equal(hit("Fatboy Slim - Praise You (Maribou State Remix)", "Fatboy Slim", { name: "Praise You", mix_name: "Purple Disco Machine Remix", artists: n("Fatboy Slim") }), 0);
  assert.equal(hit("Gangsta's Paradise (Cat Dealers & Simonetti Bootleg)[FREE DOWNLOAD]", "Cat Dealers", { name: "Gangsta's Paradise", mix_name: "Original Mix", artists: n("Cat Dealers") }), 0);
  assert.ok(hit("Kx5 - Escape (Spencer Brown Mix)", "Spencer Brown", { name: "Escape", mix_name: "Original Mix", artists: n("Kx5") }) < 0.85);
});
test("Ep12, first live run: two wrong songs refused, one missed song shown unticked", () => {
  assert.equal(hit("Cat Dealers - Your Body", "Cat Dealers", { name: "CONTROL YOUR BODY", mix_name: "Extended", artists: n("Cat Dealers") }), 0);
  assert.equal(hit("Shake n Bounce (feat. BASSBEAR!!)", "DJ Swisha", { name: "Pop n Shake", mix_name: "Original Mix", artists: n("Kanyon", "DJ Swisha") }), 0);
  const s = hit("Harry Romero & Louie Vega 'El Ritmo - The Rhythm' [dj - Master]", "Louie Vega", { name: "El Ritmo", mix_name: "Extended Mix", artists: n("Louie Vega", "Harry Romero", "Vega & Romero") });
  assert.ok(s >= 0.62 && s < 0.85, String(s));
});
test("the DJ version wins; an unasked radio edit or instrumental is flagged", () => {
  const c = (id: number, mix_name: string) => ({ id, name: "Old Friend", mix_name, artists: n("Elderbrook") });
  assert.equal(pickBeatport("Old Friend", "Elderbrook", [c(1, "Radio Edit"), c(2, "Original Mix"), c(3, "Extended Mix")]).best.id, 3);
  assert.equal(pickBeatport("Old Friend", "Elderbrook", [c(1, "Instrumental Mix")]).best._oddMix, true);
  assert.equal(pickBeatport("Old Friend", "Elderbrook", [c(2, "Original Mix")]).best._oddMix, false);
});
test("searches have no junk and no repeats", () => {
  const q = storeQueries("Cat Dealers & Slow Motion! - Promiscuous [FREE DOWNLOAD]", "Cat Dealers");
  assert.ok(q.every((x) => !/free/i.test(x)));
  assert.equal(new Set(q).size, q.length);
});
