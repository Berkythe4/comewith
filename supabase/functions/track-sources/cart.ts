// Fill a Beatport cart. Shape verified against the live API 2026-07-29 (see
// DEV_DOCS/claude-memory/project_beatport_cart_api.md). `f` is fetch, passed in so
// cart.test.ts can run it against a fake Beatport. Nothing here buys anything.
const API = "https://api.beatport.com/v4/my/carts/";

export type Song = { ref: string; title: string; artist: string; item_id: number | null };
export type CartRow = Song & { status: "added" | "in_cart" | "owned" | "failed" | "not_tried" | "unconfirmed"; detail?: string };

export function beatportTrackId(url: string | null | undefined): number | null {
  const m = String(url || "").match(/^https:\/\/www\.beatport\.com\/track\/[^/]+\/(\d+)\/?$/);
  return m ? Number(m[1]) : null;
}

// A cart row wraps the track; prefer the wrapped id, since the row has an id of its own.
const trackIdOf = (e: any): number => Number(e?.item?.id ?? e?.item_id ?? e?.track?.id ?? e?.id);

class Expired extends Error {}

export async function addToCart(f: typeof fetch, token: string, songs: Song[], ua: string) {
  const headers = { Authorization: `Bearer ${token}`, "User-Agent": ua, "Content-Type": "application/json" };
  const get = async (u: string) => {
    const r = await f(u, { headers, signal: AbortSignal.timeout(15_000) });
    if (r.status === 401) throw new Expired("expired");
    if (!r.ok) throw new Error(`Beatport answered ${r.status} when asked for the cart.`);
    return await r.json();
  };
  const readCart = async (id: number) => {
    const ids = new Set<number>();
    let count = 0, url: string | null = `${API}${id}/items/`;
    for (let page = 0; url && page < 20; page++) {
      const j: any = await get(url);
      const list = Array.isArray(j) ? j : (j.tracks || j.results);
      // Not a list = we did not see the cart. Never read that as "empty".
      if (!Array.isArray(list)) throw new Error("Beatport sent the cart in a shape we do not know.");
      for (const e of list) ids.add(trackIdOf(e));
      count += list.length;
      const next: string = typeof j.next === "string" ? j.next.replace(/^(?!https?:)/, "https://") : "";
      // The token only ever goes to Beatport's own API.
      url = next.startsWith("https://api.beatport.com/") ? next : null;
    }
    return { ids, count };
  };

  let cartId = 0, before: { ids: Set<number>; count: number };
  try {
    const j = await get(API);
    const carts = Array.isArray(j) ? j : (j.results || j.carts || []);
    const cart = carts.find((c: any) => c.default) || carts.find((c: any) => c.name === "cart");
    if (!cart?.id) throw new Error("Could not find your Beatport cart.");
    cartId = Number(cart.id);
    before = await readCart(cartId);
  } catch (e) {
    if (e instanceof Expired) return { needs_token: true, error: "That Beatport token has expired." };
    return { error: e instanceof Error ? e.message : String(e) };
  }

  const rows: CartRow[] = [];
  const seen = new Set<number>();
  let expired = false;
  const t0 = Date.now();
  for (const s of songs) {
    if (!s.item_id) { rows.push({ ...s, status: "failed", detail: "No Beatport link saved on this song." }); continue; }
    if (before.ids.has(s.item_id) || seen.has(s.item_id)) { rows.push({ ...s, status: "in_cart" }); continue; }
    if (expired || Date.now() - t0 > 90_000) { rows.push({ ...s, status: "not_tried" }); continue; }
    try {
      const r = await f(`${API}${cartId}/items/`, {
        method: "POST", headers, signal: AbortSignal.timeout(15_000),
        body: JSON.stringify({ item_id: s.item_id, item_type_id: 1, purchase_type_id: 1, audio_format_id: 1, source_type_id: 1, country_id: 3, cart: cartId }),
      });
      const text = await r.text();
      if (r.ok) { seen.add(s.item_id); rows.push({ ...s, status: "added" }); }
      else if (r.status === 401) { expired = true; rows.push({ ...s, status: "not_tried" }); }
      else if (/AlreadyPurchased/i.test(text)) rows.push({ ...s, status: "owned" });
      else rows.push({ ...s, status: "failed", detail: `Beatport said ${r.status}: ${text.slice(0, 140)}` });
    } catch (e) {
      // It may have landed before the connection dropped; the re-read below decides.
      rows.push({ ...s, status: "unconfirmed", detail: e instanceof Error ? e.message : String(e) });
    }
  }

  // A 201 is a claim. Reading the cart back is the proof.
  let after: { ids: Set<number>; count: number } | null = null;
  try { after = await readCart(cartId); } catch (_) { /* reported as unconfirmed */ }
  for (const r of rows) {
    if (r.status !== "added" && r.status !== "unconfirmed") continue;
    r.status = after?.ids.has(r.item_id!) ? "added" : "unconfirmed";
  }
  return { needs_token: expired, before_count: before.count, after_count: after ? after.count : null, items: rows };
}
