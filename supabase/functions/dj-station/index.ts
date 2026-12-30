// dj-station  (TOKEN-gated, no login)
//
// A DJ assigned to an episode gets a link (dj.html?ep=<dj_token>). This returns a
// SCOPED research view for that episode: only NYC artists playing within the
// episode's window (+ optional genre filter from dj_search_params), each with
// their songs, plus the episode's current tracklist. Read-only. The token is the
// only credential; revoking it (clearing dj_token) kills access immediately.
//
// Body: { token: string }
import { createClient } from "npm:@supabase/supabase-js@2";

// A "song" is at most this long; anything above it is a DJ set / mix / livestream.
// Same 15-minute contract sc-enrich and sc-tracks document, enforced here at read
// time because the cache holds whatever cap was in force when each artist was
// scanned. Keep these in step if the contract ever changes.
const SONG_MAX_MS = 15 * 60 * 1000;

// Window-mode paging. There is no silent cap here: MAX_ARTISTS is a safety stop,
// and if it ever binds the response says so (`scope.capped`) rather than handing
// the DJ a short list that looks complete.
const EV_PAGE = 1000;
// Kept well under PostgREST's URL budget — an .in() list is a query string, and
// 200 names of arbitrary length is close enough to the limit to be a hazard.
const ART_CHUNK = 100;
const MAX_ARTISTS = 1500;

// Normalized SoundCloud URL — the join key for the scan cache and the dedupe key
// for artists. Defined once, up here, because both the window pool and the song
// lookup need it.
const norm = (u: string) => (u || "").trim().toLowerCase().replace("://www.", "://").replace(/\/+$/, "").split("?")[0];

// The same artist name can exist under several source rows — Brainrack and Flash
// Gea are on the Elements bill AND have a thin RA row with no soundcloud. Taking
// whichever arrived first silently served those acts an EMPTY crate (35 and 25
// songs cached, 0 delivered). Prefer the row that actually has a profile, then
// the better-followed one.
const better = (a: any, cur: any) => {
  if (!cur) return true;
  const rank = (x: any) => [x.soundcloud ? 1 : 0, x.follower_count || 0];
  const [as, af] = rank(a), [cs, cf] = rank(cur);
  return as > cs || (as === cs && af > cf);
};

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json" };
const err = (s: number, m: string) => new Response(JSON.stringify({ error: m }), { status: s, headers: JH });

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
  if (req.method !== "POST") return err(405, "POST only");
  const admin = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);
  try {
    const { token, action, track } = await req.json().catch(() => ({}));
    if (!token || typeof token !== "string") return err(400, "missing token");

    const { data: ep } = await admin.from("sc_playlists")
      .select("id, station_no, name, drop_date, dj_search_params, status, mix_by")
      .eq("dj_token", token).maybeSingle();
    if (!ep) return err(404, "This link is invalid or has been revoked.");

    // The DJ adds a pick to the episode (source='dj' so it's reviewable + only the
    // DJ's own adds are theirs to remove). Token is the only credential.
    if (action === "add") {
      // A GUEST MIX is the DJ's own records, and most of those are not in our
      // crate — bought, promos, unreleased. A track with no sc_track_id is that
      // case: it gets the same synthetic 'man_' id the dashboard's hand-add uses
      // (migration 102), so dedupe, sc_song_log memory and the carry-over at
      // finalize all keep working. Title is the only thing we insist on; we never
      // invent an artist name or a link we were not given.
      const title = String((track && track.title) || "").trim().slice(0, 300);
      let id = track && (track.sc_track_id != null) ? String(track.sc_track_id) : "";
      if (!id) {
        if (!title) return err(400, "Give the track a title.");
        id = "man_" + crypto.randomUUID().replace(/-/g, "").slice(0, 16);
      }
      const { data: dup } = await admin.from("sc_playlist_tracks").select("id").eq("playlist_id", ep.id).eq("sc_track_id", id).maybeSingle();
      if (dup) return new Response(JSON.stringify({ ok: true, already: true }), { headers: JH });
      const { data: mx } = await admin.from("sc_playlist_tracks").select("sort").eq("playlist_id", ep.id).order("sort", { ascending: false }).limit(1).maybeSingle();
      // RETURNING the inserted row so the page shows exactly what was stored —
      // rebuilding it client-side from the form is a second copy of the same
      // record and drifts the moment either side changes.
      // Where the artist is playing, IF the DJ knows and we don't. It goes in
      // `comment` — the note field the dashboard already shows and lets Keith
      // edit — and deliberately NOT into show_date / show_venue, which the
      // public episode page renders as a checked fact ("🗓 … 📍 …"). The right
      // home for a show the feeds missed is an ra_events row with
      // source='manual', where it reaches the window, the venue filter, the
      // artist pool and buzz; a string typed onto one track reaches none of
      // those. So we capture the tip-off, attributed, and let Keith promote it.
      const tip = String((track && track.show_note) || "").trim().slice(0, 300);
      const { data: row, error } = await admin.from("sc_playlist_tracks").insert({
        playlist_id: ep.id, sc_track_id: id, title: title || track.title || null, artist_name: (track.artist_name || "").trim().slice(0, 200) || null,
        permalink_url: track.url || track.permalink_url || null, duration_ms: track.duration_ms || null,
        playback_count: track.playback_count || null, artwork_url: track.artwork_url || null,
        comment: tip ? "DJ says they're playing: " + tip : null,
        source: "dj", sort: (mx?.sort || 0) + 10,
      }).select("sc_track_id, artist_name, title, permalink_url, duration_ms, comment, source, sort").single();
      if (error) return err(500, "Could not add that song.");
      return new Response(JSON.stringify({ ok: true, added: true, track: row }), { headers: JH });
    }
    if (action === "remove") {
      const id = track && (track.sc_track_id != null) ? String(track.sc_track_id) : "";
      if (!id) return err(400, "no track");
      // Only the DJ's own picks (source='dj') can be pulled — never the curated set.
      await admin.from("sc_playlist_tracks").delete().eq("playlist_id", ep.id).eq("sc_track_id", id).eq("source", "dj");
      return new Response(JSON.stringify({ ok: true, removed: true }), { headers: JH });
    }

    // "Export to my SoundCloud" — start a one-shot OAuth for the DJ's OWN account
    // (migration 215). We store only the PKCE verifier + state; sc-oauth finishes
    // it and the DJ's token is never kept.
    if (action === "sc_export_start") {
      const clientId = Deno.env.get("SC_CLIENT_ID");
      if (!clientId) return err(503, "SoundCloud export is not configured.");
      const b64url = (u: Uint8Array) => btoa(String.fromCharCode(...u)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
      const verifier = b64url(crypto.getRandomValues(new Uint8Array(48)));
      const challenge = b64url(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))));
      const state = "dj_" + b64url(crypto.getRandomValues(new Uint8Array(16)));
      const { error: xe } = await admin.from("sc_dj_exports").insert({ state, playlist_id: ep.id, code_verifier: verifier });
      if (xe) return err(500, "Could not start the export.");
      const redirectUri = `${Deno.env.get("SUPABASE_URL")}/functions/v1/sc-oauth`;
      const authorize = `https://secure.soundcloud.com/authorize?response_type=code&client_id=${encodeURIComponent(clientId)}&redirect_uri=${encodeURIComponent(redirectUri)}&code_challenge=${challenge}&code_challenge_method=S256&state=${state}`;
      return new Response(JSON.stringify({ ok: true, authorize_url: authorize }), { headers: JH });
    }

    const params = ep.dj_search_params || {};
    const genres: string[] = Array.isArray(params.genres) ? params.genres.filter(Boolean) : [];
    const artistNames: string[] = Array.isArray(params.artists) ? params.artists.filter(Boolean) : [];
    const weeks = Math.max(1, Math.min(12, Number(params.weeks) || 4));
    // The window START is the episode's DROP DATE by default, not "whenever the
    // DJ opened the link". The show's whole promise is that every artist in the
    // mix is playing NYC *soon*, and soon is measured from the day it airs — a
    // window anchored on today fills the crate with bills that are over before
    // the episode exists. Order of preference: an explicit dj_search_params.start
    // (Keith overriding) → the episode's drop_date → today. A start already in
    // the past is ignored either way; there is no point offering a DJ a show
    // that has happened.
    // New York's date, not UTC's: after 7 PM here UTC is already tomorrow and tonight's shows vanished.
    const todayIso = new Date().toLocaleDateString("en-CA", { timeZone: "America/New_York" });
    const iso = (v: unknown) => (typeof v === "string" && /^\d{4}-\d{2}-\d{2}/.test(v) ? v.slice(0, 10) : null);
    const startRaw = iso(params.start);
    const dropIso = iso(ep.drop_date);
    const anchor = startRaw && startRaw > todayIso ? "start" : dropIso && dropIso > todayIso ? "drop" : "today";
    const from = anchor === "start" ? startRaw! : anchor === "drop" ? dropIso! : todayIso;
    const to = new Date(new Date(from + "T00:00:00Z").getTime() + weeks * 7 * 86400000).toISOString().slice(0, 10);
    const SEL = "name, soundcloud, follower_count, source, genres, city, next_event_date, next_venue, next_event_url";

    // Two scope modes:
    //  • FIXED LINEUP (params.artists set, e.g. a festival edition) → exactly those
    //    artists, in the given order, no date window.
    //  • DEFAULT → NYC artists playing within the window (+ optional genre filter).
    let artists;
    let poolTotal: number | null = null, capped = false;
    // EVERY show each artist plays inside the window, for the page's venue filter.
    // next_venue is only their soonest one, and filtering a room on it hides
    // anyone whose first show in the window is somewhere else (CLAUDE.md, §62).
    // Raw venue_name + the resolved venue_id; the page groups on venue_id first.
    const showsByName: Record<string, { date: string; venue: string; venue_id: string | null }[]> = {};
    if (artistNames.length) {
      const { data } = await admin.from("ra_artists").select(SEL).in("name", artistNames);
      // The SAME artist name can exist under several sources — Brainrack and
      // Flash Gea are on the Elements bill AND have a thin RA row with no
      // soundcloud. Taking whichever row arrived first silently served those
      // acts an EMPTY crate (35 and 25 songs cached, 0 delivered). Prefer the
      // row that actually has a profile, then the better-followed one.
      const byName: Record<string, any> = {};
      (data || []).forEach((a) => { if (better(a, byName[a.name])) byName[a.name] = a; });
      artists = artistNames.map((n) => byName[n]).filter(Boolean);
    } else {
      // WINDOW MODE — built from ra_events.lineup, NOT ra_artists.next_event_date.
      //
      // `ra_artists` collapses an artist to ONE row carrying next_event_date =
      // their SOONEST show. That is a summary of the pull, not a fact about the
      // artist, so filtering on it drops anyone playing just BEFORE the window
      // and again INSIDE it. It cost the dashboard 77 artists (70 with a
      // SoundCloud link) on the 2026-08-18 window before raWindowPool() was
      // rebuilt on the lineups; this path carried the identical bug, plus a
      // silent .limit(160) against an ~879-artist window. Mirror of
      // raWindowPool() in dashboard.html — keep the two in step.
      // Keyed lowercase (names on a bill drift in casing); `name` keeps the
      // original spelling, which is what ra_artists.name is queried on.
      const showByName: Record<string, { date: string; venue: string | null; genres: string[]; name: string; url: string | null }> = {};
      for (let off = 0; ; off += EV_PAGE) {
        const { data: evs, error: evErr } = await admin.from("ra_events")
          .select("ra_id, event_date, venue_name, venue_id, genres, lineup, content_url")
          .gte("event_date", from).lte("event_date", to)
          // ra_id breaks ties, or a day straddling a page boundary skips or repeats shows (§18).
          .order("event_date", { ascending: true }).order("ra_id", { ascending: true })
          .range(off, off + EV_PAGE - 1);
        if (evErr) return err(500, "Could not read the show listings.");
        if (!evs || !evs.length) break;
        for (const e of evs) {
          if (!e.event_date) continue;
          for (const a of ((e.lineup as any[]) || [])) {
            const n = ((a && a.name) || "").trim();
            if (!n) continue;
            // Events arrive date-ascending, so the FIRST hit is the soonest show
            // this artist plays inside the window — that's what the DJ should see.
            const k = n.toLowerCase();
            if (!showByName[k]) showByName[k] = { date: e.event_date, venue: e.venue_name || null, genres: e.genres || [], name: n, url: e.content_url || null };
            const vn = (e.venue_name || "").trim();
            if (vn) {
              const list = showsByName[k] || (showsByName[k] = []);
              if (!list.some((x) => x.date === e.event_date && x.venue === vn)) list.push({ date: e.event_date, venue: vn, venue_id: e.venue_id || null });
            }
          }
        }
        if (evs.length < EV_PAGE) break;
      }

      // Their ra_artists rows. Names come off the bills, which is where those rows
      // were built from, so the casing lines up; the next_event_date sweep below
      // is the backstop that also catches partners and manual adds carrying no
      // event row at all.
      const billed = [...new Set(Object.values(showByName).map((s) => s.name))];
      const rows: any[] = [];
      for (let i = 0; i < billed.length; i += ART_CHUNK) {
        const chunk = billed.slice(i, i + ART_CHUNK);
        const { data, error: ce } = await admin.from("ra_artists").select(SEL).in("name", chunk);
        if (ce) return err(500, "Could not read the artists.");
        if (data) rows.push(...data);
      }
      // Case-insensitive retry is not free, so instead sweep the artists whose own
      // stamped date lands in the window — cheap, and it recovers anyone the name
      // match missed as well as the no-event-row cases.
      // Paged explicitly: PostgREST caps an unbounded select at 1000 rows and says
      // nothing, which is the same silent-shortfall shape this fix exists to kill.
      for (let off = 0; ; off += EV_PAGE) {
        const { data } = await admin.from("ra_artists").select(SEL)
          .gte("next_event_date", from).lte("next_event_date", to)
          .order("next_event_date", { ascending: true }).order("ra_id", { ascending: true })
          .range(off, off + EV_PAGE - 1);
        if (!data || !data.length) break;
        rows.push(...data);
        if (data.length < EV_PAGE) break;
      }

      // Dedupe on the SoundCloud profile (falling back to the name), preferring
      // the row that actually carries a profile.
      const byKey: Record<string, any> = {};
      for (const a of rows) {
        const k = a.soundcloud ? norm(a.soundcloud) : "n:" + (a.name || "").trim().toLowerCase();
        if (better(a, byKey[k])) byKey[k] = a;
      }

      // Re-point each artist at the show they play IN the window (date, venue,
      // that bill's genres) rather than whichever earlier show is on their row.
      let pool = Object.values(byKey).map((a: any) => {
        const s = showByName[(a.name || "").trim().toLowerCase()];
        const own = a.next_event_date >= from && a.next_event_date <= to ? a.next_event_date : null;
        const useShow = s && (!own || s.date <= own);
        return {
          ...a,
          next_event_date: useShow ? s.date : (own || a.next_event_date),
          next_venue: useShow ? (s.venue || a.next_venue) : a.next_venue,
          // The link must belong to the show printed beside it, not to an earlier one.
          next_event_url: useShow ? s.url : a.next_event_url,
          genres: (useShow && s.genres.length) ? [...new Set([...(a.genres || []), ...s.genres])] : (a.genres || []),
        };
      }).filter((a: any) => a.next_event_date >= from && a.next_event_date <= to);

      // Genre filter runs AFTER the bill's genres are merged in, so an artist
      // carrying no genres of their own still matches on the night they play.
      if (genres.length) pool = pool.filter((a: any) => (a.genres || []).some((g: string) => genres.includes(g)));
      pool.sort((a: any, b: any) => String(a.next_event_date).localeCompare(String(b.next_event_date)));

      poolTotal = pool.length;
      capped = pool.length > MAX_ARTISTS;
      artists = capped ? pool.slice(0, MAX_ARTISTS) : pool;
    }

    // Their songs, from the scan cache (keyed by normalized soundcloud URL).
    const scUrls = [...new Set((artists || []).map((a) => a.soundcloud).filter(Boolean).map(norm))];
    const songByUrl: Record<string, any[]> = {};
    const statsByUrl: Record<string, any> = {};
    // Profile city from the scan (sc-enrich), the fallback the dashboard's raCity()
    // uses when the artist row carries none — the page's "NYC locals" reads it.
    const cityByUrl: Record<string, string> = {};
    for (let i = 0; i < scUrls.length; i += 200) {
      const { data: cache } = await admin.from("sc_artist_cache")
        .select("soundcloud, songs, is_producer, followers, ok, song_count, city").in("soundcloud", scUrls.slice(i, i + 200));
      // SONGS ONLY — never DJ sets. sc-enrich already applies this cut when it
      // scans, but the cap it used is whatever maxMinutes the operator had set at
      // the time: the Elements lineup was scanned on 2026-07-28 with it wide open,
      // so 73 artists have multi-HOUR uploads sitting in `songs` (Otternonsense
      // 279 min, Cloonee 238). Re-apply the cut at READ time so a bad scan can
      // never put a mix in front of the DJ. Duration is the real distinguisher —
      // mixes are still kind=track on SoundCloud.
      (cache || []).forEach((c) => {
        // Buzz inputs, derived exactly as dashboard.html scArtistData() derives them
        // (the formula itself is shared: assets/buzz.js). A failed scan (ok=false)
        // is UNKNOWN, not zero. Top plays come from the full cached catalogue.
        const all = Array.isArray(c.songs) ? c.songs : [];
        const scanOk = c.ok !== false;
        let top: any = null;
        for (const s of all) if ((Number(s.playback_count) || 0) > (Number(top?.playback_count) || -1)) top = s;
        const sixMo = Date.now() - 182 * 86400000;
        statsByUrl[norm(c.soundcloud)] = {
          scan_ok: scanOk,
          sc_followers: scanOk && c.followers != null ? Number(c.followers) : null,
          song_count: scanOk ? (Number(c.song_count) || 0) : null,
          top_plays: scanOk && top ? (Number(top.playback_count) || 0) : null,
          recent: scanOk && all.some((s: any) => s.created_at && Date.parse(s.created_at) >= sixMo),
          is_producer: !!c.is_producer,
        };
        // NO per-artist cap. There was a .slice(0, 12) here, and it was invisible:
        // twelve songs reads as "that's their catalogue" whether the artist has
        // twelve or a hundred and twelve, so the DJ never knew to look further.
        // The length filter stays — that removes DJ sets, which is a different
        // thing from hiding songs.
        if (c.city) cityByUrl[norm(c.soundcloud)] = c.city;
        // created_at is the SoundCloud UPLOAD date — the only date the scan keeps.
        // The page sorts "newest" on it and labels it as an upload date.
        songByUrl[norm(c.soundcloud)] = (c.songs || [])
          .filter((s: any) => !s.duration_ms || Number(s.duration_ms) <= SONG_MAX_MS)
          .map((s: any) => ({ sc_track_id: s.sc_track_id, title: s.title, url: s.permalink_url, duration_ms: s.duration_ms, playback_count: s.playback_count, artwork_url: s.artwork_url, created_at: s.created_at || null }));
      });
    }
    // A sub-group (e.g. the festival's Disco Den stage) so the DJ can sort it out.
    const discoSet = new Set((Array.isArray(params.disco) ? params.disco : []).map((n: string) => n));
    // Which festival day each artist actually plays. Only set when an edition is
    // scoped WIDER than its own day (Ep1 carries the whole festival because it is
    // the early slot) — without it 138 artists arrive as one undifferentiated
    // list and the DJ can't tell their own night from the rest of the weekend.
    const dayOf: Record<string, string> = (params.day_of && typeof params.day_of === "object") ? params.day_of : {};
    // RSVP demand + RA editorial pick, over every UPCOMING show (not just the
    // window) — the same event set the dashboard's Buzz reads. DICE and Ticketmaster
    // publish no RSVPs, so `attending` null means unknown, never 0.
    const demandByName: Record<string, { demand: number; known: boolean; pick: boolean }> = {};
    for (let off = 0; ; off += EV_PAGE) {
      const { data: evs } = await admin.from("ra_events").select("ra_id, attending, is_pick, lineup")
        .gte("event_date", todayIso).order("ra_id", { ascending: true }).range(off, off + EV_PAGE - 1);
      if (!evs || !evs.length) break;
      for (const e of evs) for (const la of ((e.lineup as any[]) || [])) {
        const k = ((la && la.name) || "").trim().toLowerCase(); if (!k) continue;
        const d = demandByName[k] || (demandByName[k] = { demand: 0, known: false, pick: false });
        if (e.attending != null) { d.known = true; d.demand = Math.max(d.demand, Number(e.attending) || 0); }
        if (e.is_pick) d.pick = true;
      }
      if (evs.length < EV_PAGE) break;
    }
    const out = (artists || []).map((a) => ({
      name: a.name, soundcloud: a.soundcloud, source: a.source || "ra",
      // `followers` is SoundCloud reach from the scan (null = not measured). It used
      // to be ra_artists.follower_count — RA's own ra.co follow count, which DICE and
      // Ticketmaster never send, so every DICE headliner sorted as 0.
      followers: a.soundcloud ? (statsByUrl[norm(a.soundcloud)]?.sc_followers ?? null) : null,
      // follower_count is RA's ra.co count ONLY on source='ra' rows. The Elements
      // lineup and hand-added artists store their SoundCloud count in the same
      // column, so labelling that "RA" would be a claim the data does not make.
      ra_followers: (a.source || "ra") === "ra" ? (a.follower_count || 0) : 0,
      buzz_in: (() => {
        const st = a.soundcloud ? statsByUrl[norm(a.soundcloud)] : null;
        const dm = demandByName[(a.name || "").trim().toLowerCase()];
        return {
          scan_ok: !!st?.scan_ok, top_plays: st?.top_plays ?? null, song_count: st?.song_count ?? null,
          sc_followers: st?.sc_followers ?? null, recent: !!st?.recent,
          demand: dm?.known ? dm.demand : null, editorial: !!dm?.pick,
        };
      })(),
      genres: a.genres || [], city: a.city || (a.soundcloud ? cityByUrl[norm(a.soundcloud)] || null : null),
      group: discoSet.has(a.name) ? "disco" : "main",
      day: dayOf[a.name] || null,
      next_event_date: a.next_event_date, next_venue: a.next_venue, next_event_url: a.next_event_url,
      // An artist picked up only by the next_event_date sweep has no event row;
      // their own stamped show stands in when it falls inside the window.
      shows: showsByName[(a.name || "").trim().toLowerCase()]
        || (a.next_venue && a.next_event_date >= from && a.next_event_date <= to
          ? [{ date: a.next_event_date, venue: String(a.next_venue).trim(), venue_id: null }] : []),
      songs: a.soundcloud ? (songByUrl[norm(a.soundcloud)] || []) : [],
    }));

    // How far the listings actually REACH, per feed. A window running past the
    // last show we have pulled is not "nobody is playing then" — it is data that
    // has not been fetched yet, and a crate that reads as complete while it is
    // half-built is the same undeclared-cap failure as an unpaged query. Now that
    // the window starts at the DROP DATE it sits further out than it used to, so
    // this is the normal case rather than the edge one, and the page says so.
    const poolLast: Record<string, string> = {};
    if (!artistNames.length) {
      const feeds = ["ra", "dice", "tm"];
      const lasts = await Promise.all(feeds.map((s) =>
        admin.from("ra_events").select("event_date").eq("source", s)
          .order("event_date", { ascending: false }).limit(1).maybeSingle()));
      feeds.forEach((s, i) => {
        const d = lasts[i]?.data?.event_date;
        if (d) poolLast[s] = String(d).slice(0, 10);
      });
    }

    // The episode's current tracklist (what's already in).
    const { data: tracks } = await admin.from("sc_playlist_tracks")
      .select("sc_track_id, artist_name, title, permalink_url, duration_ms, source, sort")
      .eq("playlist_id", ep.id).order("sort");

    // The DJ's most recent SoundCloud export, so the page can show where it went
    // (or why it failed) after SoundCloud sends them back.
    const { data: lastExport } = await admin.from("sc_dj_exports")
      .select("completed_at, ok, sc_username, result_url, tracks, skipped, error")
      .eq("playlist_id", ep.id).not("completed_at", "is", null)
      .order("completed_at", { ascending: false }).limit(1).maybeSingle();

    return new Response(JSON.stringify({
      ok: true,
      sc_export: lastExport || null,
      episode: { no: ep.station_no, name: ep.name, drop_date: ep.drop_date, mix_by: ep.mix_by || null },
      scope: {
        weeks, genres, from, to, pool: params.pool || null, day: params.day || null,
        // Which date the window is anchored on, and whether the feeds reach the
        // end of it — both so the page can explain a thin crate instead of
        // presenting it as the whole scene.
        anchor, drop_date: dropIso,
        pool_last: poolLast,
        pool_short: Object.keys(poolLast).filter((s) => poolLast[s] < to),
        // 'all-producers' = this edition deliberately reaches past its own day.
        reach: params.scope || null,
        count: (artists || []).length,
        // A cap that binds is reported, never silent: pool_total is what the
        // window actually holds, capped says the list was cut.
        pool_total: poolTotal,
        capped,
      },
      artists: out,
      tracklist: tracks || [],
    }), { headers: JH });
  } catch (e) {
    console.error("dj-station:", e instanceof Error ? e.message : String(e));
    return err(500, "Could not load the episode.");
  }
});
