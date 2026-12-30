// pull-ra-market
//
// Fetches PUBLIC Resident Advisor event data (ra.co/graphql — no auth, no
// private/ticketing data) for a metro area + date window and caches it into
// ra_events / ra_artists. Server-side so there's no browser CORS and the
// scraping stays off the client. Admin JWT OR service-role bearer (so pg_cron
// can call it later). Public promoter data only — money/guestlist is never here.
//
// Body (all optional): { area?: number, from?: "YYYY-MM-DD", to?: "YYYY-MM-DD",
//                        days?: number, maxPages?: number }
//   area default = site_content 'ops.ra_area_id' (8 = New York)
//   from default = today; to default = from + days
//   days default = 28, maxPages default = 12 (×50 = up to 600 events)

import { createClient } from "npm:@supabase/supabase-js@2";
import { isGone, isShareCode, pool, profileUrl, resolveShareCode, scSlug } from "./sclink.ts";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json" };
const err = (s: number, m: string) => new Response(JSON.stringify({ error: m }), { status: s, headers: JH });

const RA_URL = "https://ra.co/graphql";
const RA_HEADERS = {
  "Content-Type": "application/json",
  "Referer": "https://ra.co/events",
  "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36",
};

const LISTINGS_QUERY = `query($f: FilterInputDtoInput, $ps: Int, $pg: Int) {
  eventListings(filters: $f, pageSize: $ps, page: $pg) {
    totalResults
    data { event {
      id title date startTime attending interestedCount isTicketed cost
      pick { id } genres { name } flyerFront contentUrl
      venue { name }
      artists { id name soundcloud instagram followerCount image contentUrl }
    } }
  }
}`;

// One dropped page used to fail the whole pull. Ask up to three times before giving up.
async function raFetch(area: number, dayFrom: string, dayTo: string, page: number) {
  for (let attempt = 0; ; attempt++) {
    try { return await raFetchOnce(area, dayFrom, dayTo, page); }
    catch (e) { if (attempt >= 2) throw e; await new Promise((r) => setTimeout(r, 1500 * (attempt + 1))); }
  }
}
async function raFetchOnce(area: number, dayFrom: string, dayTo: string, page: number) {
  const body = JSON.stringify({
    query: LISTINGS_QUERY,
    variables: { f: { areas: { eq: area }, listingDate: { gte: dayFrom, lte: dayTo } }, ps: 50, pg: page },
  });
  const res = await fetch(RA_URL, { method: "POST", headers: RA_HEADERS, body, signal: AbortSignal.timeout(20000) });
  if (!res.ok) throw new Error(`RA responded ${res.status}`);
  const json = await res.json();
  if (json.errors) throw new Error("RA query error: " + JSON.stringify(json.errors).slice(0, 200));
  return json.data?.eventListings;
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
  if (req.method !== "POST") return err(405, "POST only");

  const URLS = Deno.env.get("SUPABASE_URL")!;
  const SRK = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
  const admin = createClient(URLS, SRK);

  // Auth: service-role bearer (any key format) OR admin JWT. We check the JWT's
  // `role` claim rather than string-matching the env key, so it's robust to
  // Supabase's legacy vs new key formats.
  const auth = req.headers.get("Authorization") || "";
  const bearer = auth.replace(/^Bearer\s+/i, "");
  const jwtRole = (tok: string): string | null => {
    try { return JSON.parse(atob(tok.split(".")[1].replace(/-/g, "+").replace(/_/g, "/"))).role || null; } catch { return null; }
  };
  let authed = bearer === SRK || jwtRole(bearer) === "service_role";
  if (!authed && bearer) {
    const uc = createClient(URLS, Deno.env.get("SUPABASE_ANON_KEY")!, { global: { headers: { Authorization: auth } } });
    const { data: { user } } = await uc.auth.getUser();
    if (user) {
      const { data: prof } = await admin.from("profiles").select("role").eq("id", user.id).single();
      authed = !!prof && ["master_admin", "sub_admin"].includes(prof.role);
    }
  }
  if (!authed) return err(401, "admin only");

  try {
    const b = await req.json().catch(() => ({}));
    // Every row this run writes carries a fetched_at at or after this instant, so
    // "older than runStart" is exactly "not re-confirmed by this pull" (the prune).
    const runStart = new Date().toISOString();

    // Deep price check: { prices: [ra_event_id, …] } → { costs: { id: "from $20" } }.
    // The listings query's `cost` is usually empty, but the event-detail tickets
    // (queryType: AVAILABLE) are public — cheapest still-on-sale tier wins.
    // Used by the dashboard "↻ Show info" pass right before an episode publishes.
    if (Array.isArray(b.prices)) {
      const ids = b.prices.map((x: unknown) => String(x)).filter((x: string) => /^\d+$/.test(x)).slice(0, 40);
      const costs: Record<string, string | null> = {};
      const fmt = (n: number) => "$" + (Number.isInteger(n) ? n : n.toFixed(2));
      for (const id of ids) {
        try {
          const res = await fetch(RA_URL, {
            method: "POST", headers: RA_HEADERS,
            body: JSON.stringify({
              query: "query($id: ID!) { event(id: $id) { id tickets(queryType: AVAILABLE) { priceRetail validType onSaleUntil } } }",
              variables: { id },
            }),
          });
          const j = await res.json().catch(() => ({}));
          const tiers = (j?.data?.event?.tickets || []) as { priceRetail?: number; validType?: string }[];
          const valid = tiers.filter((t) => t.validType === "VALID" && typeof t.priceRetail === "number");
          costs[id] = valid.length
            ? (valid.length > 1 ? "from " : "") + fmt(Math.min(...valid.map((t) => t.priceRetail!)))
            : null;
        } catch { costs[id] = null; }
      }
      return new Response(JSON.stringify({ costs }), { headers: JH });
    }

    const { data: areaRow } = await admin.from("site_content").select("value").eq("key", "ops.ra_area_id").maybeSingle();
    const homeArea = Number(areaRow?.value) || 8;
    const area = Number(b.area) || homeArea;
    const days = Math.min(180, Math.max(7, Number(b.days) || 28));
    const maxPages = Math.min(40, Math.max(1, Number(b.maxPages) || 30)); // ~2000 events, enough to reach 3 months out

    const today = new Date();
    const iso = (d: Date) => d.toISOString().slice(0, 10);
    const todayIso = iso(today);
    // The window can start in the future — an episode planned for October should
    // be researched against October's listings, not the next four weeks.
    const dayRe = /^\d{4}-\d{2}-\d{2}$/;
    const dayFrom = typeof b.from === "string" && dayRe.test(b.from) && b.from > todayIso ? b.from : todayIso;
    const dayTo = typeof b.to === "string" && dayRe.test(b.to) && b.to > dayFrom
      ? b.to
      : iso(new Date(new Date(dayFrom + "T00:00:00Z").getTime() + days * 86400000));

    const eventMap = new Map<string, Record<string, unknown>>(); // keyed by ra_id — RA repeats events across pages
    const artistMap = new Map<string, Record<string, unknown>>();
    let total = 0, pages = 0;
    // True only when the listing ran out on its own. A page that came back with no
    // data, or the maxPages cap, means rows past that point were never seen - and a
    // prune would read "not seen" as "gone" and delete them.
    let complete = false, incompleteWhy = "";

    for (let page = 1; page <= maxPages; page++) {
      const listings = await raFetch(area, dayFrom, dayTo, page);
      if (!listings) { incompleteWhy = `RA page ${page} came back without listings`; break; }
      total = listings.totalResults || 0;
      const items = listings.data || [];
      pages = page;
      for (const it of items) {
        const e = it.event;
        if (!e?.id) continue;
        const lineup = (e.artists || []).map((a: any) => ({
          ra_id: a.id, name: a.name, soundcloud: a.soundcloud || null,
          follower_count: a.followerCount ?? null, content_url: a.contentUrl || null,
        }));
        const evDate = (e.date || "").slice(0, 10) || null;
        eventMap.set(e.id, {
          ra_id: e.id, title: e.title, event_date: evDate,
          start_time: e.startTime || null, venue_name: e.venue?.name || null, area_id: area,
          attending: e.attending ?? 0, interested_count: e.interestedCount ?? 0,
          is_ticketed: !!e.isTicketed, is_pick: !!e.pick,
          genres: (e.genres || []).map((g: any) => g.name),
          flyer_url: e.flyerFront || null, content_url: e.contentUrl ? `https://ra.co${e.contentUrl}` : null,
          lineup, fetched_at: new Date().toISOString(),
        }); // eventMap.set(...)
        // Dedupe artists — keep each artist's SOONEST upcoming show.
        for (const a of (e.artists || [])) {
          if (!a?.id) continue;
          const prev = artistMap.get(a.id);
          if (!prev || (evDate && (prev.next_event_date as string) > evDate)) {
            artistMap.set(a.id, {
              ra_id: a.id, name: a.name, soundcloud: a.soundcloud || null, instagram: a.instagram || null,
              follower_count: a.followerCount ?? null, image: a.image || null,
              content_url: a.contentUrl ? `https://ra.co${a.contentUrl}` : null,
              next_event_date: evDate, next_event_title: e.title, next_venue: e.venue?.name || null,
              next_cost: (e.cost || "").toString().trim() || null,
              next_event_url: e.contentUrl ? `https://ra.co${e.contentUrl}` : null,
              genres: (e.genres || []).map((g: any) => g.name),
              fetched_at: new Date().toISOString(),
            });
          }
        }
      }
      if (items.length < 50 || page * 50 >= total) { complete = true; break; }
    }
    if (!complete && !incompleteWhy) incompleteWhy = `stopped at the ${maxPages}-page cap with more listings left`;

    // EMPTY IS NOT A RESULT. RA lists hundreds of NYC shows a week; zero rows means
    // the query or the API changed, not that the city went quiet. Refuse before any
    // write, so the existing window stands untouched.
    if (eventMap.size === 0) {
      return err(502, `RA returned no events for ${dayFrom} to ${dayTo}${incompleteWhy ? ` (${incompleteWhy})` : ""}. Nothing was saved or deleted; existing RA shows are kept.`);
    }
    // A sudden collapse is treated the same way for the prune: save what came, but
    // do not delete on the strength of a pull that returned under half of what is
    // already stored for this window.
    const { count: existingInWindow } = await admin.from("ra_events").select("ra_id", { count: "exact", head: true })
      .eq("source", "ra").gte("event_date", dayFrom).lte("event_date", dayTo);
    const prior = existingInWindow || 0;
    const shrunk = prior >= 20 && eventMap.size < prior * 0.5;

    // Replace the RA slice of the window only (leave Ticketmaster rows intact) by
    // SAVING FIRST, IN BATCHES, THEN PRUNING - never delete-then-save. The two are
    // separate calls, not one transaction: pull-dice deleted its window, then timed
    // out saving ~900 rows in one statement and left DICE empty (LEARNINGS §90).
    // The prune is bounded at BOTH ends: the pull covers [dayFrom, dayTo], and
    // anything outside it was not asked about, so it must not be touched.
    // Carry over what OTHER tools added, since the upsert overwrites these columns.
    // RA sends a SoundCloud link for most artists but not all; sc-match fills the
    // rest (plus `city`), and `is_partner` is a person's ruling. Re-inserting only
    // RA's fields wiped all of that on every pull (the pull-dice/pull-ticketmaster
    // bug, fixed 2026-09-30, in delete-and-reinsert form). RA's own link still wins
    // where it sends one; a stored value only fills what RA left blank.
    const kept = new Map<string, any>();
    const artistIds = [...artistMap.keys()].map(String);
    for (let i = 0; i < artistIds.length; i += 200) {
      const { data: prior, error: pe } = await admin.from("ra_artists")
        .select("ra_id,soundcloud,instagram,city,is_partner").in("ra_id", artistIds.slice(i, i + 200));
      // Refuse rather than delete: a failed read here would silently become the wipe.
      if (pe) { console.error("ra_artists read:", pe.message); return err(500, "Could not read existing artists; nothing was changed."); }
      for (const r of prior || []) kept.set(r.ra_id, r);
    }
    // RA's own link is only worth keeping if it leads somewhere (see sclink.ts). Share
    // codes are followed to the profile; a link we have already failed to read is checked
    // again, and dropped ONLY on a definite 404 so sc-match can look for the artist by
    // name. A dead link left in place blocked that search for good.
    const keyOf = (u: string) => u.toLowerCase();
    const codes: any[] = [], links = new Map<string, any[]>();
    for (const [id, row] of artistMap as Map<string, any>) {
      if (!row.soundcloud) continue;
      const slug = scSlug(row.soundcloud);
      const had = scSlug(kept.get(String(id))?.soundcloud);
      if (!slug) { row.soundcloud = null; continue; }
      if (isShareCode(slug)) {
        // Followed on an earlier pull: use that answer rather than asking again.
        if (had && !isShareCode(had)) row.soundcloud = profileUrl(had);
        else { row._code = slug; row.soundcloud = null; codes.push(row); }
        continue;
      }
      row.soundcloud = profileUrl(slug);
      const k = keyOf(row.soundcloud); links.set(k, [...(links.get(k) || []), row]);
    }
    let codesFollowed = 0; const codesUnread: string[] = [], deadLinks: string[] = [];
    await pool(codes, 6, async (row) => {
      const u = await resolveShareCode(row._code, fetch); delete row._code;
      if (u) { row.soundcloud = u; codesFollowed++; } else codesUnread.push(row.name);
    });
    const suspects: string[] = [], keys = [...links.keys()];
    for (let i = 0; i < keys.length; i += 150) {
      const { data: bad } = await admin.from("sc_artist_cache").select("soundcloud").in("soundcloud", keys.slice(i, i + 150)).eq("ok", false);
      suspects.push(...(bad || []).map((x: any) => x.soundcloud));
    }
    await pool(suspects.slice(0, 120), 6, async (u) => {
      if (await isGone(u, fetch)) for (const row of links.get(u) || []) { row.soundcloud = null; deadLinks.push(row.name); }
    });
    // What may be carried over from the stored row: never a code, never the link just
    // proved dead.
    const gone = new Set(deadLinks);
    let carried = 0;
    for (const [id, row] of artistMap as Map<string, any>) {
      const st = kept.get(String(id)), had = scSlug(st?.soundcloud);
      if (st) {
        const url = had && !isShareCode(had) ? profileUrl(had) : null;
        st.soundcloud = url && !(gone.has(row.name) && suspects.includes(keyOf(url))) ? url : null;
      }
      const k = kept.get(String(id));
      if (!row.soundcloud && k?.soundcloud) carried++;
      row.soundcloud = row.soundcloud || k?.soundcloud || null;
      row.instagram = row.instagram || k?.instagram || null;
      row.city = k?.city ?? null;
      row.is_partner = k?.is_partner ?? false;
    }
    const SAVE_BATCH = 150;
    const eventRows = [...eventMap.values()];
    for (let i = 0; i < eventRows.length; i += SAVE_BATCH) {
      const { error: e1 } = await admin.from("ra_events").upsert(eventRows.slice(i, i + SAVE_BATCH), { onConflict: "ra_id" });
      if (e1) {
        console.error("ra_events upsert:", e1.message);
        return err(500, `Could not save events (batch ${i / SAVE_BATCH + 1}): ${e1.message}. Nothing was deleted; existing RA shows are kept.`);
      }
    }
    const evN = eventRows.length;
    const artistRows = [...artistMap.values()];
    for (let i = 0; i < artistRows.length; i += SAVE_BATCH) {
      const { error: e2 } = await admin.from("ra_artists").upsert(artistRows.slice(i, i + SAVE_BATCH), { onConflict: "ra_id" });
      if (e2) {
        console.error("ra_artists upsert:", e2.message);
        return err(500, `Could not save artists (batch ${i / SAVE_BATCH + 1}): ${e2.message}. Nothing was deleted.`);
      }
    }
    const arN = artistRows.length;
    // Only now prune, and only on a pull that can be trusted to be the whole window.
    // Events no longer listed are deleted. Artists are RETIRED, never deleted: the
    // row holds the SoundCloud link sc-match found, the city and the partner flag,
    // none of which RA re-sends - deleting it threw that away the first time an
    // artist's show was cancelled. Cleared show fields take them out of the pool
    // (every reader filters next_event_date >= today); the next pull that lists
    // them again carries the link straight back.
    // The prune is scoped by source, not by city, so a pull of any other RA area
    // would read every NYC row as "not re-confirmed" and delete it.
    const pruneSkipped = area !== homeArea ? `area ${area} is not the home area (${homeArea}); a prune would delete its shows`
      : !complete ? incompleteWhy
      : shrunk ? `pull returned ${eventMap.size} events where ${prior} were stored for this window`
      : null;
    let pruned = 0, retired = 0;
    if (!pruneSkipped) {
      const { error: de, count: dc } = await admin.from("ra_events").delete({ count: "exact" }).eq("source", "ra")
        .gte("event_date", dayFrom).lte("event_date", dayTo).lt("fetched_at", runStart);
      if (de) console.error("ra_events prune:", de.message); else pruned = dc || 0;
      const { error: dae, count: ac } = await admin.from("ra_artists")
        .update({ next_event_date: null, next_event_title: null, next_venue: null, next_cost: null, next_event_url: null }, { count: "exact" })
        .eq("source", "ra").gte("next_event_date", dayFrom).lte("next_event_date", dayTo).lt("fetched_at", runStart);
      if (dae) console.error("ra_artists retire:", dae.message); else retired = ac || 0;
    }

    return new Response(JSON.stringify({
      success: true, status: pruneSkipped ? "PARTIAL" : "OK", area, days, pages, total_available: total,
      events_saved: evN, artists_saved: arN, soundcloud_links_kept: carried,
      // What the prune did, or why it did not run. Old rows kept is never silent.
      pruned_events: pruned, retired_artists: retired, prune_skipped: pruneSkipped,
      artists_with_soundcloud: artistRows.filter((a) => a.soundcloud).length,
      // Echo the window actually pulled, and say so when RA had more pages than
      // maxPages allowed — a truncated pull must never read as a complete one.
      from: dayFrom, to: dayTo,
      truncated: pages >= maxPages && total > pages * 50,
      share_links_followed: codesFollowed, share_links_unread: codesUnread, dead_links: deadLinks,
    }), { headers: JH });
  } catch (e) {
    console.error("pull-ra-market:", e instanceof Error ? e.message : String(e));
    return err(502, "Couldn't reach Resident Advisor — it may be rate-limiting. Try again shortly.");
  }
});
