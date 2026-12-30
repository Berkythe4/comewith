// sc-enrich  (ADMIN)
//
// For a BATCH of SoundCloud profile URLs: resolve each, pull their tracks, and
// classify producer vs DJ-only, caching the result (+ their songs) in
// sc_artist_cache keyed by the profile URL (survives RA re-pulls).
//
// Producer = has >=1 original SONG: kind === "track", 45s <= duration <= maxMin,
// streamable. Long uploads (DJ sets / mixes) are counted as sets, not songs.
//
// Body: { urls: string[] (<=25), maxMinutes?: number (default 15) }
// The dashboard loops this over unscanned artists with a progress bar.

import { createClient } from "npm:@supabase/supabase-js@2";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json" };
const err = (s: number, m: string) => new Response(JSON.stringify({ error: m }), { status: s, headers: JH });
const UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36";
// Normalize a SoundCloud profile URL: https, no www (SC's resolve 404s on www.), no trailing slash / query.
const norm = (u: string) => u.trim().toLowerCase().replace(/^http:\/\//, "https://").replace("://www.", "://").replace(/\/+$/, "").split("?")[0];

async function extractClientId(): Promise<string | null> {
  const home = await (await fetch("https://soundcloud.com/", { headers: { "User-Agent": UA } })).text();
  const scripts = [...home.matchAll(/<script[^>]+src="([^"]+)"/g)].map((m) => m[1]).reverse();
  for (const s of scripts) {
    try { const js = await (await fetch(s, { headers: { "User-Agent": UA } })).text(); const m = js.match(/client_id[:=]"([a-zA-Z0-9]{20,})"/); if (m) return m[1]; } catch { /* next */ }
  }
  return null;
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
  if (req.method !== "POST") return err(405, "POST only");

  const SUPA = Deno.env.get("SUPABASE_URL")!;
  const SRK = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
  const admin = createClient(SUPA, SRK);

  const auth = req.headers.get("Authorization") || "";
  const bearer = auth.replace(/^Bearer\s+/i, "");
  const roleOf = (t: string) => { try { return JSON.parse(atob(t.split(".")[1].replace(/-/g, "+").replace(/_/g, "/"))).role || null; } catch { return null; } };
  let authed = bearer === SRK || roleOf(bearer) === "service_role";
  if (!authed && bearer) {
    const uc = createClient(SUPA, Deno.env.get("SUPABASE_ANON_KEY")!, { global: { headers: { Authorization: auth } } });
    const { data: { user } } = await uc.auth.getUser();
    if (user) { const { data: p } = await admin.from("profiles").select("role").eq("id", user.id).single(); authed = !!p && ["master_admin", "sub_admin"].includes(p.role); }
  }
  if (!authed) return err(401, "admin only");

  try {
    const b = await req.json().catch(() => ({}));
    const urls: string[] = Array.isArray(b.urls) ? b.urls.slice(0, 25).map(norm) : [];
    if (!urls.length) return err(400, "urls[] required");
    const maxMs = Math.max(3, Math.min(30, Number(b.maxMinutes) || 15)) * 60000;
    const minMs = 45000; // ignore sub-45s clips/IDs

    const { data: cidRow } = await admin.from("site_content").select("value").eq("key", "ops.sc_client_id").maybeSingle();
    let cid = (cidRow?.value || "").trim();
    if (!cid) { cid = (await extractClientId()) || ""; if (cid) await admin.from("site_content").update({ value: cid }).eq("key", "ops.sc_client_id"); }
    if (!cid) return err(502, "SoundCloud unavailable (no client_id).");

    const api = "https://api-v2.soundcloud.com";
    // SoundCloud rate-limits in bursts. Wait and ask again before calling it a failure.
    const get = async (u: string) => {
      for (let a = 0; ; a++) {
        const r = await fetch(u, { headers: { "User-Agent": UA }, signal: AbortSignal.timeout(15000) }).catch(() => null);
        if (r && r.status !== 429 && r.status < 500) return r;
        if (a >= 2) throw new Error(`SoundCloud ${r ? r.status : "timeout"}`);
        await new Promise((z) => setTimeout(z, 800 * (a + 1)));
      }
    };
    const call = (path: string) => get(`${api}${path}${path.includes("?") ? "&" : "?"}client_id=${cid}`);

    // Could not be READ (rate limit, timeout, block). Never cached: ok=false means "this
    // profile does not exist", and the screen and the RA pull both act on that.
    const unread: string[] = [];
    const rows: Record<string, unknown>[] = [];
    let refreshed = false;
    for (const url of urls) {
      try {
        let r = await call(`/resolve?url=${encodeURIComponent(url)}`);
        if ((r.status === 401 || r.status === 403) && !refreshed) {
          refreshed = true; const fresh = await extractClientId();
          if (fresh) { cid = fresh; await admin.from("site_content").update({ value: cid }).eq("key", "ops.sc_client_id"); r = await call(`/resolve?url=${encodeURIComponent(url)}`); }
        }
        if (!r.ok && r.status !== 404) { unread.push(url); continue; }
        if (!r.ok) { rows.push({ soundcloud: url, ok: false, is_producer: false, song_count: 0, set_count: 0, songs: [], scanned_at: new Date().toISOString() }); continue; }
        const u = await r.json();
        if (u?.kind !== "user" || !u.id) { rows.push({ soundcloud: url, ok: false, scanned_at: new Date().toISOString() }); continue; }
        // api-v2 pages are UNRELIABLY sized: a page can return 1 item with a
        // next_href even at limit=50 (policy/geo thinning). Follow next_href
        // until we have the profile's tracks (bounded) — without this, artists
        // like Enamour showed 1 song out of 75 uploads.
        //
        // The old bound of 8 pages was itself the bug: Massane's pages average
        // under 2 tracks each, so 8 pages saw 10 of his 39 tracks and the app
        // showed 9 songs. 22 pages are needed to reach the end of that profile.
        const walk = async (first: string, maxPages: number, maxItems: number) => {
          const acc: any[] = [];
          let next: string | null = first;
          for (let p = 0; p < maxPages && next && acc.length < maxItems; p++) {
            // Throws on a rate limit: half a catalogue saved as the whole one looks complete.
            const rr: Response = await get(next.includes("client_id=") ? next : `${next}${next.includes("?") ? "&" : "?"}client_id=${cid}`);
            if (!rr.ok) break;
            const j = await rr.json();
            for (const it of (j.collection || [])) acc.push(it);
            next = j.next_href || null;
          }
          return acc;
        };

        let all: any[] = await walk(`${api}/users/${u.id}/tracks?limit=50`, 40, 400);

        // /users/{id}/tracks does NOT return everything an artist has uploaded:
        // tracks released inside an album or playlist can be missing from it
        // (Claude VonStroke — 27 from /tracks, 31 once albums and playlists are
        // merged in). Only keep tracks this profile actually owns; a playlist
        // can hold anyone's music.
        const seen = new Set(all.map((t: any) => String(t?.id)));
        for (const path of ["albums", "playlists", "playlists_without_albums", "spotlight"]) {
          const containers = await walk(`${api}/users/${u.id}/${path}?limit=50`, 10, 200);
          for (const c of containers) {
            for (const t of (c?.tracks || [])) {
              if (t?.kind !== "track" || !t.id) continue;
              if (t.user?.id !== u.id) continue;
              if (seen.has(String(t.id))) continue;
              seen.add(String(t.id));
              all.push(t);
            }
          }
        }
        const isSong = (t: any) => t.kind === "track" && (t.duration || 0) >= minMs && (t.duration || 0) <= maxMs && t.streamable !== false;
        const songsRaw = all.filter(isSong);
        const setCount = all.filter((t) => t.kind === "track" && (t.duration || 0) > maxMs).length;
        // Was .slice(0, 30) — an invisible ceiling that 105 of 857 scanned
        // artists were sitting exactly on. 200 is a storage guard, not an
        // editorial cut; nobody in this dataset is near it.
        const songs = songsRaw
          .sort((a, b) => (b.created_at || "").localeCompare(a.created_at || ""))
          .slice(0, 200)
          .map((t) => ({ sc_track_id: String(t.id), title: t.title, permalink_url: t.permalink_url, duration_ms: t.duration, playback_count: t.playback_count ?? 0, created_at: t.created_at, artwork_url: t.artwork_url || u.avatar_url || null }));
        rows.push({
          soundcloud: url, sc_user_id: String(u.id), username: u.username, avatar_url: u.avatar_url || null,
          city: (u.city || "").toString().trim() || null,   // profile city → NYC-local tag
          followers: u.followers_count ?? null, is_producer: songs.length > 0, song_count: songs.length,
          // What SoundCloud SAYS the profile holds. Kept so a shortfall is
          // visible instead of silent: VonStroke lists 147 but only exposes 31
          // to an anonymous client, and no amount of paging changes that.
          sc_track_count: u.track_count ?? null,
          set_count: setCount, songs, ok: true, scanned_at: new Date().toISOString(),
        });
      } catch (_) {
        unread.push(url);
      }
    }

    // A failed READ is not an empty profile. The dashboard now re-reads rows older
    // than 14 days, so a SoundCloud hiccup mid-scan would otherwise replace a good
    // song list with `ok: false, songs: []`. Keep the good row; report the failure.
    let kept = 0;
    const failedUrls = rows.filter((r) => r.ok === false).map((r) => r.soundcloud);
    if (failedUrls.length) {
      const { data: good } = await admin.from("sc_artist_cache").select("soundcloud").in("soundcloud", failedUrls).eq("ok", true);
      const keep = new Set((good || []).map((g: any) => g.soundcloud));
      kept = keep.size;
      for (let i = rows.length - 1; i >= 0; i--) if (rows[i].ok === false && keep.has(rows[i].soundcloud)) rows.splice(i, 1);
    }
    if (rows.length) {
      const { error } = await admin.from("sc_artist_cache").upsert(rows, { onConflict: "soundcloud" });
      if (error) { console.error("sc-enrich upsert:", error.message); return err(500, "Could not save results."); }
    }
    return new Response(JSON.stringify({
      success: true, scanned: rows.length + kept,
      producers: rows.filter((r) => r.is_producer).length,
      failed: rows.filter((r) => r.ok === false).length + kept,
      failed_kept_previous: kept,
      unread,
    }), { headers: JH });
  } catch (e) {
    console.error("sc-enrich:", e instanceof Error ? e.message : String(e));
    return err(502, "SoundCloud scan failed — try again shortly.");
  }
});
