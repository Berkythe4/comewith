// sc-connect  (ADMIN — verify_jwt on)
//
// Admin-side SoundCloud actions:
//   action=status     → { configured, connected, username }
//   action=start      → { authorize_url }  (generates PKCE state+verifier, stores them)
//   action=export     → creates/updates a real SoundCloud playlist from an in-app
//                       station's tracks; refreshes the access token if expired.
//   action=sync       → pulls the exported playlist's final track order back in.
//   action=upload_mix → attach the recorded MIX to a station as a SoundCloud track:
//                       either resolve a pasted track link (recommended for big
//                       HQ files uploaded via SoundCloud's own uploader), or
//                       stream the mix file from the radio-mixes bucket to
//                       POST /tracks (private) — the API-upload path.
//   action=finalize   → go live: slug + descriptions + published on the station,
//                       and push the short description (with the site link) to
//                       the SoundCloud mix track + flip it public.
// The public sc-oauth function handles the browser redirect + token exchange.

import { createClient } from "npm:@supabase/supabase-js@2";
import { radioReleaseArgs } from "./radio_post.ts";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json" };
const err = (s: number, m: string) => new Response(JSON.stringify({ error: m }), { status: s, headers: JH });
const ok = (o: unknown) => new Response(JSON.stringify(o), { headers: JH });

const b64url = (buf: ArrayBuffer | Uint8Array) => {
  const bytes = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  return btoa(String.fromCharCode(...bytes)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
};
const SC_ACCEPT = "application/json; charset=utf-8";

// The permanent, public address of a track — no query string, no secret token.
//
// SoundCloud's permalink_url for a PRIVATE track comes back carrying its share
// secret: .../32lvs-elements-mix/s-q93yts0zR8y. That URL is a real working
// address — it even oembeds while the track is private, which is exactly what
// makes storing it dangerous: the episode page looks fine in testing and hands
// every visitor a link that bypasses the track's privacy. It is also not the
// address the track will have once it goes public.
//
// So every path that stores a mix URL runs it through here: the dashboard paste
// field, "Find my upload", the uploader, and the scheduled publisher. Stripping
// it in the browser only (which is where this started) leaves the two server
// paths writing tokens back in behind you.
export function canonicalScUrl(raw: string | null | undefined): string | null {
  const u = (raw || "").trim().split("?")[0].replace(/\/+$/, "");
  if (!u) return null;
  return u.replace(/\/s-[A-Za-z0-9]+$/, "") || null;
}

// Build (or update) a playlist in whichever account `token` belongs to. Shared by
// the admin export (Keith's stored connection) and export_as (a guest DJ's one-shot
// token handed over by sc-oauth), so the track pre-check and SoundCloud's form
// quirks live in exactly one place.
async function scBuildPlaylist(
  token: string,
  wanted: { id: number; title: string }[],
  opt: { title: string; description: string; updateId: string | null; sharing?: string },
): Promise<{ ok: true; playlist: any; added: { id: number }[]; skipped: string[] } | { ok: false; status: number; error: string }> {
  // SoundCloud rejects the WHOLE playlist if even one track can't be added via
  // the public API (uploader disabled off-SoundCloud/API embedding, or it went
  // private/deleted since we cached it). Pre-check each track with this user's
  // token and keep only the ones the API will actually accept — reporting the
  // rest instead of failing the whole export.
  const checks = await Promise.all(wanted.map(async (t) => {
    try {
      const cr = await fetch(`https://api.soundcloud.com/tracks/${t.id}`, { headers: { "Authorization": "OAuth " + token, "accept": SC_ACCEPT } });
      const tj = cr.ok ? await cr.json().catch(() => ({})) : {};
      return { ...t, okTrack: cr.ok && tj.embeddable_by !== "none" };
    } catch { return { ...t, okTrack: false }; }
  }));
  const good = checks.filter((t) => t.okTrack);
  const skipped = checks.filter((t) => !t.okTrack).map((t) => t.title);
  if (!good.length) return { ok: false, status: 422, error: `SoundCloud won't let any of these ${wanted.length} track(s) be added via the API — the uploaders have off-SoundCloud/API sharing turned off. Try a station with different songs.` };
  const added = good.map((t) => ({ id: t.id }));
  // SoundCloud's playlist endpoint rejects a JSON body ("Could not parse JSON
  // request body") — it wants Rails-style nested form params instead.
  const form = new URLSearchParams();
  form.set("playlist[title]", opt.title);
  form.set("playlist[description]", opt.description);
  form.set("playlist[sharing]", opt.sharing || "private");
  for (const t of added) form.append("playlist[tracks][][id]", String(t.id));
  const scRes = await fetch(`https://api.soundcloud.com/playlists${opt.updateId ? "/" + opt.updateId : ""}`, {
    method: opt.updateId ? "PUT" : "POST",
    headers: { "Authorization": "OAuth " + token, "Content-Type": "application/x-www-form-urlencoded", "accept": SC_ACCEPT },
    body: form.toString(),
  });
  const j = await scRes.json().catch(() => ({}));
  if (!scRes.ok) {
    console.error("sc playlist:", scRes.status, JSON.stringify(j).slice(0, 300));
    if (scRes.status === 401) return { ok: false, status: 401, error: "SoundCloud connection expired — reconnect." };
    const scMsg = (j?.errors?.[0]?.error_message || j?.error?.message || j?.error || j?.message || "").toString().slice(0, 160);
    return { ok: false, status: 502, error: "SoundCloud rejected the playlist" + (scMsg ? ": " + scMsg : ". It may not recognize one of the track IDs.") };
  }
  return { ok: true, playlist: j, added, skipped };
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
  if (req.method !== "POST") return err(405, "POST only");

  const SUPA = Deno.env.get("SUPABASE_URL")!;
  const SRK = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
  const SITE = (Deno.env.get("SITE_URL") || "https://comewith.org").replace(/\/+$/, "");
  const admin = createClient(SUPA, SRK);

  // Admin auth.
  const auth = req.headers.get("Authorization") || "";
  const bearer = auth.replace(/^Bearer\s+/i, "");
  const roleOf = (t: string) => { try { return JSON.parse(atob(t.split(".")[1].replace(/-/g, "+").replace(/_/g, "/"))).role || null; } catch { return null; } };
  let authed = bearer === SRK || roleOf(bearer) === "service_role";
  let userId: string | null = null;   // the logged-in admin, when there is one
  if (!authed && bearer) {
    const uc = createClient(SUPA, Deno.env.get("SUPABASE_ANON_KEY")!, { global: { headers: { Authorization: auth } } });
    const { data: { user } } = await uc.auth.getUser();
    if (user) {
      // deleted_at: a deactivated profile is no-role (098 contract).
      const { data: p } = await admin.from("profiles").select("role, deleted_at").eq("id", user.id).single();
      authed = !!p && !p.deleted_at && ["master_admin", "sub_admin"].includes(p.role);
      if (authed) userId = user.id;
    }
  }
  if (!authed) return err(401, "admin only");

  const clientId = Deno.env.get("SC_CLIENT_ID"), clientSecret = Deno.env.get("SC_CLIENT_SECRET");
  const redirectUri = `${SUPA}/functions/v1/sc-oauth`;
  const body = await req.json().catch(() => ({}));
  const action = (body.action || "status").toString();

  const { data: row } = await admin.from("sc_oauth").select("*").eq("id", "singleton").maybeSingle();

  // Valid access token, refreshing when within a minute of expiry (refresh
  // tokens are single-use). Returns null when the connection is dead.
  async function freshToken(): Promise<string | null> {
    if (!row?.access_token) return null;
    if (!(row.expires_at && new Date(row.expires_at).getTime() < Date.now() + 60000 && row.refresh_token)) return row.access_token;
    const rr = await fetch("https://secure.soundcloud.com/oauth/token", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded", "accept": SC_ACCEPT },
      body: new URLSearchParams({ grant_type: "refresh_token", client_id: clientId!, client_secret: clientSecret!, refresh_token: row.refresh_token }),
    });
    const rt = await rr.json();
    if (rr.ok && rt.access_token) {
      await admin.from("sc_oauth").update({ access_token: rt.access_token, refresh_token: rt.refresh_token || row.refresh_token, expires_at: new Date(Date.now() + (rt.expires_in || 3600) * 1000).toISOString(), updated_at: new Date().toISOString() }).eq("id", "singleton");
      return rt.access_token;
    }
    console.error("sc refresh:", JSON.stringify(rt).slice(0, 160));
    return null;
  }

  if (action === "status") {
    return ok({ configured: !!(clientId && clientSecret), connected: !!row?.access_token, username: row?.sc_username || null });
  }

  if (!clientId || !clientSecret) return err(400, "SoundCloud isn't configured yet — the app's Client ID/Secret still need to be set.");

  // Play counts for the finished mixes. SoundCloud has no webhook and nothing
  // else in the app ever read a track's stats back, so the episode's reach was
  // invisible — the KPI cards (110) run on what this stores.
  if (action === "mix_stats") {
    if (!row?.access_token) return err(400, "Connect SoundCloud first.");
    const token = await freshToken();
    if (!token) return err(400, "SoundCloud connection expired — reconnect and try again.");
    const { data: stations } = await admin.from("sc_playlists")
      .select("id, station_no, mix_sc_track_id").eq("status", "live").not("mix_sc_track_id", "is", null);
    if (!stations?.length) return ok({ success: true, updated: 0, note: "No live episode has a SoundCloud mix linked yet." });

    let updated = 0; const failed: number[] = [];
    for (const s of stations) {
      const r = await fetch(`https://api.soundcloud.com/tracks/${s.mix_sc_track_id}`, {
        headers: { "Authorization": "OAuth " + token, "accept": SC_ACCEPT },
      });
      if (!r.ok) { failed.push(s.station_no); continue; }
      const j = await r.json().catch(() => null);
      if (!j) { failed.push(s.station_no); continue; }
      const num = (v: unknown) => (v == null ? null : Number(v));
      await admin.from("sc_playlists").update({
        mix_sc_plays: num(j.playback_count),
        // The episode's real runtime, which nothing else can supply. Every page
        // used to sum sc_playlist_tracks.duration_ms instead — source-track
        // lengths, which a DJ set cuts and overlaps — SHOW 7 read "109 min" for
        // a 56-min mix. `full_duration` is the
        // untrimmed length where SoundCloud reports one; `duration` is what the
        // player actually plays, so prefer it. 206.
        mix_duration_ms: num(j.duration ?? j.full_duration),
        // The API has moved from favoritings_count to likes_count and still
        // returns the old name on some tracks; take whichever is present.
        mix_sc_likes: num(j.likes_count ?? j.favoritings_count),
        mix_sc_reposts: num(j.reposts_count),
        mix_sc_comments: num(j.comment_count),
        mix_stats_at: new Date().toISOString(),
      }).eq("id", s.id);
      updated++;
    }
    return ok({ success: true, updated, failed });
  }

  if (action === "start") {
    const verifier = b64url(crypto.getRandomValues(new Uint8Array(48)));
    const challenge = b64url(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier)));
    const state = b64url(crypto.getRandomValues(new Uint8Array(16)));
    // Upsert only these columns — existing tokens (if any) are preserved.
    await admin.from("sc_oauth").upsert({ id: "singleton", state, code_verifier: verifier, updated_at: new Date().toISOString() });
    const authorize = `https://secure.soundcloud.com/authorize?response_type=code&client_id=${encodeURIComponent(clientId)}&redirect_uri=${encodeURIComponent(redirectUri)}&code_challenge=${challenge}&code_challenge_method=S256&state=${state}`;
    return ok({ authorize_url: authorize });
  }

  // Search SoundCloud for several songs at once (scripts/link_radio_tracks_soundcloud.py,
  // 236). Returns raw candidates only - the caller decides what is a match, under
  // strict rules, and writes nothing here. Uses the stored connection's token.
  if (action === "search_tracks") {
    const qs = (Array.isArray(body.queries) ? body.queries : []).slice(0, 25)
      .map((q: { key?: unknown; q?: unknown }) => ({ key: String(q?.key ?? ""), q: String(q?.q ?? "").trim().slice(0, 200) }))
      .filter((q: { key: string; q: string }) => q.key && q.q);
    if (!qs.length) return err(400, "queries required");
    const token = await freshToken();
    if (!token) return err(401, "SoundCloud connection expired - reconnect.");
    const results: Record<string, unknown[]> = {};
    const failed: string[] = [];
    for (let i = 0; i < qs.length; i += 5) {
      await Promise.all(qs.slice(i, i + 5).map(async (q: { key: string; q: string }) => {
        try {
          const r = await fetch(`https://api.soundcloud.com/tracks?q=${encodeURIComponent(q.q)}&limit=20&linked_partitioning=true`,
            { headers: { "Authorization": "OAuth " + token, "accept": SC_ACCEPT }, signal: AbortSignal.timeout(15000) });
          if (!r.ok) { failed.push(q.key); return; }
          const j = await r.json();
          const list = Array.isArray(j) ? j : (j?.collection || []);
          results[q.key] = list.map((t: any) => ({ id: t.id, title: t.title, permalink_url: t.permalink_url, username: t.user?.username || null, user_permalink: t.user?.permalink || null, playback_count: t.playback_count ?? null }));
        } catch { failed.push(q.key); }
      }));
    }
    return ok({ results, failed });
  }

  // "Copy to MY SoundCloud" from the dashboard (migration 216). The same one-shot
  // flow a guest DJ uses: whoever is logged in approves on SoundCloud and gets their
  // own copy; nothing about their account is stored, and the stored singleton
  // connection (Keith's, which also powers sync-back) is not involved at all.
  if (action === "export_mine_start") {
    if (!userId) return err(403, "log in to export to your own SoundCloud");
    if (!clientId) return err(503, "SoundCloud app not configured.");
    const playlistId = (body.playlist_id || "").toString();
    // OR a list of songs that is not a station (231) - the Scene Map's per-club
    // playlist. SoundCloud ids only (numeric), de-duplicated, at most 500 (the
    // SoundCloud playlist limit), and it needs a title because there is no station
    // to name it after.
    const trackIds = Array.isArray(body.track_ids)
      ? [...new Set(body.track_ids.map((x: unknown) => String(x ?? "").trim()).filter((x: string) => /^\d+$/.test(x)))].slice(0, 500)
      : [];
    const listTitle = (body.title || "").toString().trim().slice(0, 100);
    if (!playlistId && !trackIds.length) return err(400, "playlist_id or track_ids required");
    if (!playlistId && !listTitle) return err(400, "title required for a track list");
    const verifier = b64url(crypto.getRandomValues(new Uint8Array(48)));
    const challenge = b64url(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier)));
    const state = "me_" + b64url(crypto.getRandomValues(new Uint8Array(16)));
    const { error: xe } = await admin.from("sc_dj_exports").insert(playlistId
      ? { state, playlist_id: playlistId, code_verifier: verifier, origin: "dashboard", requested_by: userId }
      : { state, track_ids: trackIds, title: listTitle, code_verifier: verifier, origin: "dashboard", requested_by: userId });
    if (xe) return err(500, "Could not start the export: " + xe.message);
    const authorize = `https://secure.soundcloud.com/authorize?response_type=code&client_id=${encodeURIComponent(clientId)}&redirect_uri=${encodeURIComponent(redirectUri)}&code_challenge=${challenge}&code_challenge_method=S256&state=${state}`;
    return ok({ authorize_url: authorize });
  }

  // A guest DJ's export, called ONLY by sc-oauth (service role) with the one-shot
  // token it just exchanged. Always a NEW playlist in the DJ's account; never
  // touches the station's own sc_playlist_id/url, which are Come With's export.
  if (action === "export_as") {
    if (!(bearer === SRK || roleOf(bearer) === "service_role")) return err(403, "service role only");
    const playlistId = (body.playlist_id || "").toString();
    const djToken = (body.access_token || "").toString();
    // A track list instead of a station (231): build straight from the ids,
    // titled as given. Titles come from our own track rows so a blocked song is
    // reported by name, not by number.
    if (!playlistId && Array.isArray(body.track_ids) && djToken) {
      const ids = [...new Set(body.track_ids.map((x: unknown) => String(x ?? "")).filter((x: string) => /^\d+$/.test(x)))].slice(0, 500) as string[];
      if (!ids.length) return err(400, "No SoundCloud songs to export.");
      const [{ data: named }, { data: linked }] = await Promise.all([
        admin.from("sc_playlist_tracks").select("sc_track_id, title").in("sc_track_id", ids),
        admin.from("sc_playlist_tracks").select("sc_link_id, title").in("sc_link_id", ids),   // 236 links
      ]);
      const nm: Record<string, string> = {};
      (named || []).forEach((t) => { if (t.title && !nm[t.sc_track_id]) nm[t.sc_track_id] = t.title; });
      (linked || []).forEach((t) => { if (t.title && t.sc_link_id && !nm[t.sc_link_id]) nm[t.sc_link_id] = t.title; });
      const built = await scBuildPlaylist(djToken, ids.map((id) => ({ id: Number(id), title: nm[id] || "track " + id })), {
        title: (body.title || "Come With Radio").toString().slice(0, 100),
        description: (body.description || `Built with Come With Radio (${SITE}/radio.html).`).toString().slice(0, 4000),
        updateId: null,
      });
      if (!built.ok) return err(built.status, built.error);
      return ok({ success: true, url: built.playlist.permalink_url || null, tracks: built.added.length, skipped: built.skipped, not_on_soundcloud: [] });
    }
    if (!playlistId || !djToken) return err(400, "playlist_id and access_token required");
    const { data: pl } = await admin.from("sc_playlists").select("id, name, station_no").eq("id", playlistId).single();
    if (!pl) return err(404, "playlist not found");
    const { data: tracks } = await admin.from("sc_playlist_tracks").select("sc_track_id, sc_link_id, title").eq("playlist_id", playlistId).order("sort");
    const all = tracks || [];
    // A song with a synthetic id (Rekordbox 'cue_' / hand-added 'man_') goes in by the
    // SoundCloud link the matcher found for it (236), when there is one. One with no
    // link is reported, never dropped quietly. (This is a one-shot copy with no
    // sync-back, so a linked id cannot be mistaken for a new song later.)
    const scId = (t: { sc_track_id: string; sc_link_id: string | null }) => Number(t.sc_track_id) || Number(t.sc_link_id) || 0;
    const offSc = all.filter((t) => !scId(t)).map((t) => (t.title || "untitled").toString());
    const wanted = all.map((t) => ({ id: scId(t), title: (t.title || "track " + t.sc_track_id).toString() })).filter((t) => t.id);
    if (!wanted.length) return err(400, "This episode has no SoundCloud songs to export yet.");
    const built = await scBuildPlaylist(djToken, wanted, {
      title: pl.name || `Come With Radio — SHOW ${pl.station_no ?? ""}`.trim(),
      description: `Built with Come With Radio (${SITE}/radio.html).`,
      updateId: null,
    });
    if (!built.ok) return err(built.status, built.error);
    return ok({ success: true, url: built.playlist.permalink_url || null, tracks: built.added.length, skipped: built.skipped, not_on_soundcloud: offSc });
  }

  if (action === "export") {
    if (!row?.access_token) return err(400, "Connect SoundCloud first.");
    const playlistId = (body.playlist_id || "").toString();
    if (!playlistId) return err(400, "playlist_id required");

    const token = await freshToken();
    if (!token) return err(401, "SoundCloud connection expired — reconnect.");

    const { data: pl } = await admin.from("sc_playlists").select("id, name, sc_playlist_id").eq("id", playlistId).single();
    if (!pl) return err(404, "playlist not found");
    const { data: tracks } = await admin.from("sc_playlist_tracks").select("sc_track_id, title").eq("playlist_id", playlistId).order("sort");
    const wanted = (tracks || []).map((t) => ({ id: Number(t.sc_track_id), title: (t.title || "track " + t.sc_track_id).toString() })).filter((t) => t.id);
    if (!wanted.length) return err(400, "This station has no songs to export.");

    const description = (body.description || "").toString().slice(0, 4000) || "Built in the Come With dashboard from upcoming NYC artists.";
    const built = await scBuildPlaylist(token, wanted, { title: pl.name || "Come With station", description, updateId: pl.sc_playlist_id || null });
    if (!built.ok) return err(built.status, built.error);
    const j = built.playlist, trackObjs = built.added, skipped = built.skipped, isUpdate = !!pl.sc_playlist_id;
    const purl = j.permalink_url || null, pid = j.id != null ? String(j.id) : pl.sc_playlist_id;
    await admin.from("sc_playlists").update({ sc_playlist_id: pid, sc_playlist_url: purl, updated_at: new Date().toISOString() }).eq("id", playlistId);
    return ok({ success: true, url: purl, updated: isUpdate, tracks: trackObjs.length, skipped });
  }

  // Pull the exported SoundCloud playlist back — capture the final track order
  // (and any tracks added/removed on SoundCloud) into the tool.
  if (action === "sync") {
    if (!row?.access_token) return err(400, "Connect SoundCloud first.");
    const playlistId = (body.playlist_id || "").toString();
    if (!playlistId) return err(400, "playlist_id required");
    const { data: pl } = await admin.from("sc_playlists").select("id, sc_playlist_id, station_no").eq("id", playlistId).single();
    if (!pl?.sc_playlist_id) return err(400, "Export this station to SoundCloud first, then reorder it there and sync.");

    const token = await freshToken();
    if (!token) return err(401, "SoundCloud connection expired — reconnect.");

    const scRes = await fetch(`https://api.soundcloud.com/playlists/${pl.sc_playlist_id}?access=playable,preview,blocked`, {
      headers: { "Authorization": "OAuth " + token, "accept": SC_ACCEPT },
    });
    if (!scRes.ok) { if (scRes.status === 401) return err(401, "SoundCloud connection expired — reconnect."); return err(502, "Couldn't read the playlist from SoundCloud."); }
    const j = await scRes.json().catch(() => ({}));
    const scTracks = ((j.tracks || []) as any[]).filter((t) => t?.id != null);
    if (!scTracks.length) return err(400, "That SoundCloud playlist is empty or unreadable.");

    // SoundCloud processes a reorder as a remove-then-re-add; for a moment the API
    // returns the playlist with the in-flight tracks MISSING. `track_count` is the
    // true size — if fewer tracks came back, the snapshot is mid-update, so we
    // reorder/add but NEVER delete (a reorder must never lose songs).
    const trackCount = typeof j.track_count === "number" ? j.track_count : scTracks.length;
    const complete = scTracks.length >= trackCount;

    const { data: existing } = await admin.from("sc_playlist_tracks").select("id, sc_track_id, title, artist_name, permalink_url, artwork_url, duration_ms").eq("playlist_id", playlistId);
    const byId: Record<string, string> = {}; (existing || []).forEach((t) => { byId[t.sc_track_id] = t.id; });
    const scIds = new Set<string>();
    let pos = 0, added = 0;
    for (const t of scTracks) {
      const sid = String(t.id); scIds.add(sid); pos += 10;
      if (byId[sid]) {
        await admin.from("sc_playlist_tracks").update({ sort: pos }).eq("id", byId[sid]);
      } else {
        added++;
        await admin.from("sc_playlist_tracks").insert({
          playlist_id: playlistId, sc_track_id: sid, title: t.title || "(untitled)", artist_name: t.user?.username || null,
          permalink_url: t.permalink_url || null, duration_ms: t.duration || null, playback_count: t.playback_count || null,
          artwork_url: t.artwork_url || null, sort: pos,
        });
      }
    }
    // Only remove locally when the snapshot is trustworthy (complete). A track
    // cut on SoundCloud while test-listening = "considered and PASSED" — log it
    // in the permanent song memory so it (a) shows a ✋ mark when researching
    // future stations and (b) auto-carries into next week's station at finalize.
    const cut = complete ? (existing || []).filter((t) => !scIds.has(t.sc_track_id)) : [];
    if (cut.length) {
      const now = new Date().toISOString();
      for (const t of cut) {
        await admin.from("sc_song_log").upsert({
          sc_track_id: t.sc_track_id, title: t.title, artist_name: t.artist_name,
          permalink_url: t.permalink_url, artwork_url: t.artwork_url, duration_ms: t.duration_ms,
          passed_playlist_id: playlistId, passed_station_no: pl.station_no ?? null, passed_at: now, updated_at: now,
        }, { onConflict: "sc_track_id" });
      }
      await admin.from("sc_playlist_tracks").delete().in("id", cut.map((t) => t.id));
    }
    return ok({ success: true, tracks: scIds.size, added, removed: cut.length, incomplete: !complete });
  }

  // Attach the recorded mix to a station as a SoundCloud TRACK. Two paths:
  //  - body.track_url: Keith uploaded the mix with SoundCloud's own uploader
  //    (best for big high-quality files) — resolve the link to a track id.
  //  - stored file: stream the mix from the radio-mixes bucket to POST /tracks
  //    as a PRIVATE track (flips public at finalize).
  // Find the mix Keith uploaded to SoundCloud HIMSELF, so nobody has to paste a
  // link. This exists because a PRIVATE track can't be shared as a URL yet — the
  // whole point is that the system fetches it rather than waiting on a human.
  // /me/tracks returns the authenticated user's own uploads INCLUDING private
  // ones, with secret_token, which no public lookup can see.
  //
  // Body: { playlist_id, duration_ms?, apply? }
  //   duration_ms  optional length of the local mix — the strongest signal there
  //                is, because two uploads never share a runtime to the second.
  //   apply        store the winner on the station (otherwise just report).
  if (action === "find_mix") {
    if (!row?.access_token) return err(400, "Connect SoundCloud first.");
    const playlistId = (body.playlist_id || "").toString();
    if (!playlistId) return err(400, "playlist_id required");
    const { data: pl } = await admin.from("sc_playlists")
      .select("id, name, slug, station_no, status, mix_sc_track_url, edition_seq, cover_url").eq("id", playlistId).single();
    if (!pl) return err(404, "station not found");
    const token = await freshToken();
    if (!token) return err(401, "SoundCloud connection expired — reconnect.");

    const r = await fetch("https://api.soundcloud.com/me/tracks?limit=50&linked_partitioning=true",
      { headers: { "Authorization": "OAuth " + token, "accept": SC_ACCEPT } });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) return err(502, "SoundCloud wouldn't list your uploads (" + r.status + ").");
    const mine: any[] = Array.isArray(j) ? j : (j.collection || []);
    if (!mine.length) return ok({ success: true, candidates: [], note: "No uploads found on your SoundCloud account." });

    const want = Number(body.duration_ms || 0);

    // TOKEN overlap, not whole-string containment. The old rule compared the
    // episode name to the upload title as one squashed string, so
    // "Come With Elements26 Radio Ep1" did not match "Come With Elements Radio —
    // Ep1" — a single "26" in the middle took the score to ZERO on a title that
    // is obviously the same episode. Letters and digits split apart so that 26
    // is its own token rather than fused to "elements".
    const toks = (x: string) => (x || "").toLowerCase()
      .replace(/([a-z])(\d)/g, "$1 $2").replace(/(\d)([a-z])/g, "$1 $2")
      .split(/[^a-z0-9]+/).filter(Boolean);
    const nameToks = new Set(toks(pl.name));
    // The episode number in a title is the EDITION's own number when there is an
    // edition — that is what a DJ writes. Accepting the global show number too
    // made "Come With Elements26 Radio Ep3" match episode 1, purely because that
    // episode happens to be SHOW 3.
    const epNums = [pl.edition_seq != null ? pl.edition_seq : pl.station_no]
      .filter((n) => n != null).map(String);

    // Weight a word by how RARE it is across the account's uploads. "come",
    // "with" and "radio" are on almost every track and say nothing; "elements"
    // says everything. Without this, "Come With NYC Radio Ep1" scored nearly as
    // well as the actual Elements Ep1 upload, because four of six words agreed.
    const df = new Map<string, number>();
    for (const t of mine) for (const w of new Set(toks(t.title))) df.set(w, (df.get(w) || 0) + 1);
    const weight = (w: string) => 1 / (1 + (df.get(w) || 0));
    let totalW = 0;
    for (const w of nameToks) totalW += weight(w);

    const scored = mine.map((t) => {
      const tt = toks(t.title);
      const tset = new Set(tt);
      let score = 0;

      // Weighted Jaccard, not one-way coverage. Asking only "how much of the
      // episode name is in this title" ignores what ELSE the title says, so
      // "Come With NYC Radio Ep1" scored 0.79 against the Elements episode — it
      // has every word except one. Counting NYC against it is the whole point.
      let interW = 0, unionW = 0;
      for (const w of nameToks) { unionW += weight(w); if (tset.has(w)) interW += weight(w); }
      for (const w of tset) if (!nameToks.has(w)) unionW += weight(w);
      const cover = unionW ? interW / unionW : 0;
      score += cover * 1.0;

      // "ep 1" present as adjacent tokens, or the bare number alongside "ep"
      const epHit = epNums.some((n) => {
        for (let i = 0; i < tt.length - 1; i++) if (tt[i] === "ep" && tt[i + 1] === n) return true;
        return tset.has("ep" + n);
      });
      if (epHit) score += 0.5;

      // Runtime remains decisive WHEN WE HAVE IT — but it is often absent, so it
      // can no longer be the only route to confidence.
      const dd = want && t.duration ? Math.abs(t.duration - want) : null;
      if (dd !== null && dd <= 5000) score += 1.0;
      else if (dd !== null && dd <= 30000) score += 0.35;

      return { t, score, delta_ms: dd, cover, epHit };
    }).sort((a, b) => (b.score - a.score) ||
        (String(b.t.created_at || "").localeCompare(String(a.t.created_at || ""))));

    const shape = (x: any) => ({
      id: String(x.t.id), title: x.t.title,
      // A private track is only reachable WITH its secret token — that is the
      // link a human could not have given us.
      url: x.t.permalink_url,
      share_url: x.t.sharing === "private" && x.t.secret_token
        ? x.t.permalink_url + "?secret_token=" + x.t.secret_token : x.t.permalink_url,
      sharing: x.t.sharing, duration_ms: x.t.duration ?? null,
      created_at: x.t.created_at ?? null, artwork_url: x.t.artwork_url ?? null,
      match: Number(x.score.toFixed(2)), delta_ms: x.delta_ms,
    });
    const best = scored[0];
    // Confident on runtime, OR on most of the name plus the right episode number.
    // A second upload would have to share both to be confused with this one.
    // Runtime is still the one signal that stands alone. Otherwise the title has
    // to cover most of the distinctive words, carry the right episode number, AND
    // beat the runner-up clearly — auto-linking the wrong mix is worse than
    // asking, which is what the candidate list is for.
    const margin = scored[1] ? best.score - scored[1].score : Infinity;
    const confident = !!best && ((best.delta_ms !== null && best.delta_ms <= 5000) ||
      (best.cover >= 0.7 && best.epHit && margin >= 0.3));
    const out = {
      success: true,
      candidates: scored.slice(0, 8).map(shape),
      picked: confident ? shape(best) : null,
      applied: false as boolean,
      // The public episode page embeds via oembed, which 404s on a private
      // track. Retrieval works now; the embed only works once it is public —
      // "finalize" flips it, so say so rather than letting it fail silently.
      warning: confident && best.t.sharing === "private"
        ? "That upload is still PRIVATE. The link is stored, but the episode page can't embed it until it goes public — Go live does that for you."
        : null,
    };
    if (body.apply && confident) {
      await admin.from("sc_playlists").update({
        mix_sc_track_id: String(best.t.id),
        mix_sc_track_url: canonicalScUrl(best.t.permalink_url),
        cover_url: pl.cover_url || best.t.artwork_url || undefined,   // never replace a chosen cover (305)
        status: pl.status === "building" ? "testing" : pl.status,
        updated_at: new Date().toISOString(),
      }).eq("id", playlistId);
      out.applied = true;
    }
    return ok(out);
  }

  if (action === "upload_mix") {
    if (!row?.access_token) return err(400, "Connect SoundCloud first.");
    const playlistId = (body.playlist_id || "").toString();
    if (!playlistId) return err(400, "playlist_id required");
    const { data: pl } = await admin.from("sc_playlists").select("id, name, status, mix_file_path, cover_url").eq("id", playlistId).single();
    if (!pl) return err(404, "station not found");

    const token = await freshToken();
    if (!token) return err(401, "SoundCloud connection expired — reconnect.");

    const trackUrl = (body.track_url || "").toString().trim();
    let tj: any = null;
    if (trackUrl) {
      const r = await fetch(`https://api.soundcloud.com/resolve?url=${encodeURIComponent(trackUrl)}`, { headers: { "Authorization": "OAuth " + token, "accept": SC_ACCEPT } });
      tj = await r.json().catch(() => ({}));
      if (!r.ok || tj.kind !== "track") return err(400, "That link doesn't resolve to a SoundCloud track — paste the track's own page URL.");
    } else {
      if (!pl.mix_file_path) return err(400, "Upload the mix file first, or paste the SoundCloud track link instead.");
      const dl = await admin.storage.from("radio-mixes").download(pl.mix_file_path);
      if (!dl.data) return err(400, "Couldn't read the uploaded mix from storage" + (dl.error ? `: ${dl.error.message}` : "."));
      const fname = pl.mix_file_path.split("/").pop() || "mix.mp3";
      const fd = new FormData();
      fd.set("track[title]", `${pl.name || "Come With station"} — Come With Radio`);
      fd.set("track[sharing]", "private");
      fd.set("track[asset_data]", new File([dl.data], fname));
      const up = await fetch("https://api.soundcloud.com/tracks", {
        method: "POST", headers: { "Authorization": "OAuth " + token, "accept": SC_ACCEPT }, body: fd,
      });
      tj = await up.json().catch(() => ({}));
      if (!up.ok) {
        console.error("sc track upload:", up.status, JSON.stringify(tj).slice(0, 300));
        if (up.status === 401) return err(401, "SoundCloud connection expired — reconnect.");
        const scMsg = (tj?.errors?.[0]?.error_message || tj?.error || tj?.message || "").toString().slice(0, 200);
        return err(502, "SoundCloud rejected the upload" + (scMsg ? ": " + scMsg : " — you can upload it on soundcloud.com and paste the track link instead."));
      }
    }
    await admin.from("sc_playlists").update({
      mix_sc_track_id: tj.id != null ? String(tj.id) : null,
      mix_sc_track_url: canonicalScUrl(tj.permalink_url || trackUrl),
      cover_url: pl.cover_url || tj.artwork_url || null,   // never replace a chosen cover (305)
      status: pl.status === "building" ? "testing" : pl.status,
      updated_at: new Date().toISOString(),
    }).eq("id", playlistId);
    return ok({ success: true, url: tj.permalink_url || trackUrl, id: tj.id != null ? String(tj.id) : null, source: trackUrl ? "link" : "upload" });
  }

  // Go live: slug + descriptions + published flag on the station, then push the
  // short description (with the episode page link) to the SoundCloud mix track
  // and flip it public. SoundCloud failures don't block the page going live —
  // they come back as sc_warning.
  if (action === "finalize") {
    const playlistId = (body.playlist_id || "").toString();
    if (!playlistId) return err(400, "playlist_id required");
    const { data: pl } = await admin.from("sc_playlists").select("id, name, slug, status, station_no, published_at, mix_sc_track_id, mix_sc_track_url").eq("id", playlistId).single();
    if (!pl) return err(404, "station not found");
    const { data: plTracks } = await admin.from("sc_playlist_tracks").select("sc_track_id, title, artist_name, permalink_url, artwork_url, duration_ms").eq("playlist_id", playlistId).order("sort");
    if (!plTracks?.length) return err(400, "This station has no tracks — nothing to publish.");

    const slugify = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 60);
    let slug = slugify((body.slug || "").toString()) || pl.slug || (slugify(pl.name || "station") + "-" + new Date().toISOString().slice(0, 10));
    const descPublic = (body.desc_public || "").toString().slice(0, 8000) || null;
    const descSc = (body.desc_sc || "").toString().slice(0, 4000) || null;
    const youtube = (body.youtube_url || "").toString().trim() || null;

    // Claim the slug; on a collision (another episode owns it) suffix -2, -3…
    const base = slug;
    for (let i = 0; i < 5; i++) {
      const { error } = await admin.from("sc_playlists").update({
        slug, desc_public: descPublic, desc_sc: descSc, mix_youtube_url: youtube,
        published: true, status: "live",
        published_at: pl.published_at || new Date().toISOString(),
        updated_at: new Date().toISOString(),
      }).eq("id", playlistId);
      if (!error) break;
      if (error.code !== "23505" || i === 4) return err(500, "Couldn't publish: " + error.message);
      slug = `${base}-${i + 2}`;
    }

    let scWarning: string | null = null;
    if (pl.mix_sc_track_id) {
      const token = await freshToken();
      if (!token) scWarning = "SoundCloud connection expired — page is live, but the mix description wasn't pushed. Reconnect and finalize again.";
      else {
        const form = new URLSearchParams();
        if (descSc) form.set("track[description]", descSc);
        form.set("track[sharing]", "public");
        const r = await fetch(`https://api.soundcloud.com/tracks/${pl.mix_sc_track_id}`, {
          method: "PUT", headers: { "Authorization": "OAuth " + token, "Content-Type": "application/x-www-form-urlencoded", "accept": SC_ACCEPT },
          body: form.toString(),
        });
        if (!r.ok) {
          const j = await r.json().catch(() => ({}));
          console.error("sc finalize track:", r.status, JSON.stringify(j).slice(0, 200));
          scWarning = "Page is live, but SoundCloud rejected the track update — set the description/public flag on soundcloud.com manually.";
        } else {
          // The URL we stored at upload time is the PRIVATE share link
          // (.../<track>/s-XXXX) — the embed widget 404s on that shape. Flipping
          // the track public changes its permalink to the clean canonical one,
          // so re-capture it here or the episode page keeps a broken player.
          const tj = await r.json().catch(() => ({} as Record<string, unknown>));
          const fresh = canonicalScUrl(typeof tj?.permalink_url === "string" ? tj.permalink_url : "");
          if (fresh && fresh !== pl.mix_sc_track_url) {
            await admin.from("sc_playlists").update({ mix_sc_track_url: fresh, updated_at: new Date().toISOString() }).eq("id", playlistId);
          }
        }
      }
    } else {
      scWarning = "No SoundCloud mix track linked yet — the page is live without one.";
    }

    // Permanent song memory: everything in a live episode is PLAYED (in SHOW n, on
    // this date). Clears nothing else — a song's earlier passed history stays.
    const nowIso = new Date().toISOString();
    for (const t of plTracks) {
      await admin.from("sc_song_log").upsert({
        sc_track_id: t.sc_track_id, title: t.title, artist_name: t.artist_name,
        permalink_url: t.permalink_url, artwork_url: t.artwork_url, duration_ms: t.duration_ms,
        played_playlist_id: playlistId, played_station_no: pl.station_no ?? null, played_at: nowIso, updated_at: nowIso,
      }, { onConflict: "sc_track_id" });
    }

    // Start next week's station (next number) and auto-carry every song that was
    // considered + passed but never played and never carried before. carried_to
    // is set once, so cutting a carried song again won't resurrect it forever.
    let nextInfo: { id: string; station_no: number; carried: number } | null = null;
    try {
      const { data: maxRow } = await admin.from("sc_playlists").select("station_no").not("station_no", "is", null).order("station_no", { ascending: false }).limit(1).maybeSingle();
      const nextNo = (maxRow?.station_no || 0) + 1;
      const { data: next } = await admin.from("sc_playlists").insert({ name: "Weekly station", station_no: nextNo }).select("id, station_no").single();
      if (next) {
        const { data: carry } = await admin.from("sc_song_log").select("sc_track_id, title, artist_name, permalink_url, artwork_url, duration_ms, passed_station_no")
          .not("passed_at", "is", null).is("played_at", null).is("carried_to", null).order("passed_at");
        let pos = 0;
        for (const c of carry || []) {
          pos += 10;
          const ins = await admin.from("sc_playlist_tracks").insert({
            playlist_id: next.id, sc_track_id: c.sc_track_id, title: c.title, artist_name: c.artist_name,
            permalink_url: c.permalink_url, artwork_url: c.artwork_url, duration_ms: c.duration_ms,
            sort: pos, carried_from: c.passed_station_no ?? null,
          });
          if (!ins.error) await admin.from("sc_song_log").update({ carried_to: next.id, updated_at: nowIso }).eq("sc_track_id", c.sc_track_id);
        }
        nextInfo = { id: next.id, station_no: next.station_no, carried: (carry || []).length };
      }
    } catch (e) { console.error("finalize next-station:", e instanceof Error ? e.message : String(e)); }

    // ONE calendar item per episode (289): fold into the planned IG release item
    // (co-owned Keith + Janelle), or create it when none is planned. Same SQL
    // function as the scheduled go-live. Best-effort — never blocks going live.
    try {
      const { error: rcErr } = await admin.rpc("social_release_card", radioReleaseArgs(pl, descSc, `${SITE}/radio.html?s=${slug}`));
      if (rcErr) console.error("finalize social post:", rcErr.message);
    } catch (e) { console.error("finalize social post:", e instanceof Error ? e.message : String(e)); }

    return ok({ success: true, slug, page_url: `${SITE}/radio.html?s=${slug}`, sc_url: pl.mix_sc_track_url, sc_warning: scWarning, next: nextInfo });
  }

  return err(400, "unknown action");
});
