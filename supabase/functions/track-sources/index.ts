// track-sources  (ADMIN — verify_jwt on, plus an explicit master_admin/sub_admin check)
//
// "Where can I buy this?" for a station's tracklist. Since the set is now bought
// and arranged in Rekordbox rather than recorded off SoundCloud, the useful
// question before a buy run is: which of these songs actually exist on Beatport
// or Bandcamp, and what are their real BPM / key?
//
//   • Beatport — official v4 catalog API (OAuth bearer). Gives a confident match
//     plus BPM, key, label and price. Tokens live in public.beatport_oauth
//     (admin-RLS'd, anon revoked) because Beatport ROTATES the refresh token on
//     every use, so it has to be written back at runtime — an env secret can't be.
//     BEATPORT_CLIENT_ID + the initial BEATPORT_REFRESH_TOKEN come from secrets
//     and seed the row on first use.
//   • Bandcamp — has NO official API. Best-effort only, via the unofficial
//     autocomplete endpoint their own search box uses. Availability + link only:
//     Bandcamp doesn't carry BPM/key at all. Any failure here is non-fatal and
//     reported as "unknown" rather than "not available" — never let a scraped
//     endpoint's outage look like a definitive answer.
//
// Body: { playlist_id, apply_bpm_key?: boolean, limit?: number }
//   → { results: [{ track_id, title, artist, beatport: {...}|null, bandcamp: {...}|null,
//                   confidence }], applied, beatport_ok, bandcamp_ok, error? }
// Genre is refreshed from Beatport on every run and OVERWRITES the SoundCloud
// value (see the apply block for why). Results are cached onto
// sc_playlist_tracks (beatport_url/price, bandcamp_url,
// sources_checked_at) so reopening the panel doesn't re-hit either API.

import { createClient } from "npm:@supabase/supabase-js@2";
import { MIN_SCORE, norm, score, searchTerms } from "./match.ts";
import { pickBeatport, storeQueries } from "./bpmatch.ts";
import { addToCart, beatportTrackId } from "./cart.ts";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json" };
const err = (s: number, m: string) => new Response(JSON.stringify({ error: m }), { status: s, headers: JH });
const UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36";

const SUPA = Deno.env.get("SUPABASE_URL")!;
const BP_TOKEN_URL = "https://api.beatport.com/v4/auth/o/token/";
const BP_SEARCH = "https://api.beatport.com/v4/catalog/search/";

// ---- Beatport ---------------------------------------------------------------
// Beatport access tokens live TEN MINUTES and the refresh token is not reachable
// from the browser (not in localStorage, and their site refreshes via a cookie JS
// can't read). So the workable model is: paste a fresh access token when you want
// to run a check. We cache it until its own `exp` so repeat runs inside the same
// ten minutes don't need another paste, and we never persist anything longer-lived.
function jwtExp(token: string): number | null {
  try {
    const p = token.split(".")[1];
    if (!p) return null;
    const json = JSON.parse(atob(p.replace(/-/g, "+").replace(/_/g, "/") + "===".slice((p.length + 3) % 4)));
    return typeof json.exp === "number" ? json.exp : null;
  } catch (_) { return null; }
}
// Returns the write error instead of swallowing it — a silent upsert failure here
// looks exactly like "the token never arrived", which cost real debugging time.
async function storePastedToken(admin: any, token: string, refresh?: string | null): Promise<string | null> {
  const exp = jwtExp(token);
  const row: Record<string, unknown> = {
    id: "singleton",
    access_token: token,
    // Trust the token's own expiry; fall back to a conservative 9 minutes.
    expires_at: new Date((exp ? exp * 1000 : Date.now() + 9 * 60_000)).toISOString(),
    last_error: null,
    updated_at: new Date().toISOString(),
  };
  // THE WHOLE POINT OF THE 10-MINUTE DANCE. bpToken() has always known how to
  // do a refresh_token grant and persist the rotated result -- it just never had
  // a refresh token, because this function only ever saved the access token. So
  // every run past the first needed a human in DevTools again.
  //
  // Only written when one actually arrived: a paste that carries just an access
  // token must not blank the refresh token we already hold. Omitted keys are
  // left untouched by the upsert, which is why this is conditional rather than
  // `refresh_token: refresh || null`.
  if (refresh) row.refresh_token = refresh;
  const { error } = await admin.from("beatport_oauth").upsert(row);
  return error ? (error.message || String(error)) : null;
}

// `needsSetup` distinguishes "Beatport was never connected" from "the token chain
// broke" — they read very differently to the person clicking the button, and
// telling someone to RE-paste a token they never pasted is just confusing.
async function bpToken(admin: any): Promise<{ token?: string; error?: string; needsSetup?: boolean }> {
  const { data: row } = await admin.from("beatport_oauth").select("*").eq("id", "singleton").maybeSingle();
  const clientId = Deno.env.get("BEATPORT_CLIENT_ID");
  if (!clientId) return { needsSetup: true, error: "Beatport isn't connected yet." };

  if (row?.access_token && row.expires_at && new Date(row.expires_at).getTime() > Date.now() + 60_000) {
    return { token: row.access_token };
  }
  const refresh = row?.refresh_token || Deno.env.get("BEATPORT_REFRESH_TOKEN");
  if (!refresh) return { needsSetup: true, error: "Beatport isn't connected yet." };

  const body = new URLSearchParams({ grant_type: "refresh_token", refresh_token: refresh, client_id: clientId });
  const r = await fetch(BP_TOKEN_URL, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded", "User-Agent": UA },
    body,
  });
  if (!r.ok) {
    const detail = (await r.text()).slice(0, 200);
    // Park the reason so the dashboard can tell you WHY instead of "0 found".
    await admin.from("beatport_oauth").upsert({
      id: "singleton", last_error: `token refresh ${r.status}: ${detail}`, updated_at: new Date().toISOString(),
    });
    return { error: `Beatport token refresh failed (${r.status}). Re-paste a fresh token.` };
  }
  const j = await r.json();
  await admin.from("beatport_oauth").upsert({
    id: "singleton",
    access_token: j.access_token,
    // Rotated — persist it or the NEXT refresh fails.
    refresh_token: j.refresh_token || refresh,
    expires_at: new Date(Date.now() + (j.expires_in || 3600) * 1000).toISOString(),
    last_error: null,
    updated_at: new Date().toISOString(),
  });
  return { token: j.access_token };
}

function bpKey(k: any): { song_key: string | null; camelot: string | null } {
  if (!k || typeof k !== "object") return { song_key: null, camelot: null };
  const camelot = k.camelot_number != null && k.camelot_letter
    ? `${k.camelot_number}${String(k.camelot_letter).toUpperCase()}` : null;
  let song_key: string | null = k.name || null;
  if (!song_key && k.letter) {
    song_key = `${k.letter}${k.is_sharp ? "#" : k.is_flat ? "b" : ""}` +
      (/min/i.test(k.chord_type?.name || "") ? "m" : "");
  }
  return { song_key, camelot };
}

async function bpSearch(token: string, title: string, artist: string) {
  const attempt = async (q: string) => {
    const u = `${BP_SEARCH}?q=${encodeURIComponent(q)}&type=tracks&per_page=10`;
    const r = await fetch(u, { headers: { Authorization: `Bearer ${token}`, "User-Agent": UA } });
    if (!r.ok) throw new Error(`beatport ${r.status}`);
    const j = await r.json();
    return (j.tracks || j.results || []) as any[];
  };
  // Several searches, best first, stopping at the first confident hit. A miss is only
  // "not on Beatport" if Beatport ANSWERED: when every search failed (expired token,
  // outage) throw, so the caller keeps the links it already has instead of blanking them.
  let best: any = null, bestScore = 0, answered = 0, lastErr: unknown = null;
  for (const q of storeQueries(title, artist)) {
    let cands: any[];
    try { cands = await attempt(q); answered++; } catch (e) { lastErr = e; continue; }
    const hit = pickBeatport(title, artist, cands);
    if (hit.best && hit.score > bestScore) { best = hit.best; bestScore = hit.score; }
    if (bestScore >= 0.85) break;
  }
  if (!answered) throw lastErr;
  if (!best || bestScore < MIN_SCORE) return null;
  const k = bpKey(best.key);
  // price.value is already in DOLLARS (1.49), not cents — dividing by 100 turned
  // every fallback price into "$0.01". Verified against the live API.
  const price = best.price?.display || (best.price?.value != null ? `$${Number(best.price.value).toFixed(2)}` : null);
  return {
    url: best.slug && best.id ? `https://www.beatport.com/track/${best.slug}/${best.id}` : null,
    title: best._title, artist: best._artist,
    bpm: typeof best.bpm === "number" ? best.bpm : null,
    song_key: k.song_key, camelot: k.camelot,
    label: best.release?.label?.name || null,
    release_date: best.publish_date || best.new_release_date || null,
    // Beatport's curated taxonomy: genre is always there, sub_genre sometimes
    // ("House" + "Acid"). Both, in that order, because the video card prints the
    // first two joined by a dot and general-then-specific is the useful pair.
    genres: [best.genre?.name, best.sub_genre?.name].filter(Boolean),
    sample_url: best.sample_url || null,
    price, score: Number(bestScore.toFixed(2)),
    // A radio edit / instrumental / dub nobody asked for: right song, maybe the wrong file.
    odd_mix: !!best._oddMix,
  };
}

// ---- Bandcamp (unofficial, best-effort) --------------------------------------
// Bandcamp has no official API. This is the endpoint their own search box uses.
// It answers HTTP 200 with {"error":true,"error_message":"bad function"} when the
// path is wrong, so status alone is NOT proof of success — an earlier version of
// this checked only r.ok and therefore reported every track as "not on Bandcamp"
// when in fact nothing was ever searched. Validate the PAYLOAD and throw
// otherwise, so the caller can say "couldn't reach Bandcamp" instead of lying.
async function bcSearch(title: string, artist: string) {
  const r = await fetch("https://bandcamp.com/api/bcsearch_public_api/1/autocomplete_elastic", {
    method: "POST",
    headers: { "Content-Type": "application/json", "User-Agent": UA },
    body: JSON.stringify({ search_text: `${artist} ${title}`.trim(), search_filter: "t", full_page: false, fan_id: null }),
  });
  if (!r.ok) throw new Error(`bandcamp ${r.status}`);
  const j = await r.json();
  if (j?.error || !j?.auto || !Array.isArray(j.auto.results)) throw new Error(`bandcamp: ${j?.error_message || "unexpected response"}`);
  const items = j.auto.results as any[];
  let best: any = null, bestScore = 0;
  for (const c of items) {
    if (c.type && c.type !== "t") continue;
    // Bandcamp's `name` is usually "ARTIST - TITLE" and `band_name` is whoever
    // uploaded it (often a label or the remixer, not the original artist), so
    // compare both readings and keep the better one.
    const nm = String(c.name || "");
    const parts = nm.split(/\s+[-–—]\s+/);
    const alt = parts.length >= 2
      ? score(title, artist, parts.slice(1).join(" - "), parts[0])
      : 0;
    const s = Math.max(score(title, artist, nm, c.band_name || ""), alt);
    if (s > bestScore) { bestScore = s; best = c; }
  }
  if (!best || bestScore < MIN_SCORE) return null;
  return { url: best.item_url_path || best.url || null, title: best.name, artist: best.band_name, score: Number(bestScore.toFixed(2)) };
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: CORS });
  if (req.method !== "POST") return err(405, "POST only");

  const admin = createClient(SUPA, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);

  // Admin gate — verify_jwt only proves SOME user; listeners are customers.
  const auth = req.headers.get("Authorization") || "";
  const uc = createClient(SUPA, Deno.env.get("SUPABASE_ANON_KEY")!, { global: { headers: { Authorization: auth } } });
  const { data: { user } } = await uc.auth.getUser();
  if (!user) return err(401, "Sign in first.");
  const { data: prof } = await admin.from("profiles").select("role, deleted_at").eq("id", user.id).single();
  if (!prof || prof.deleted_at || !["master_admin", "sub_admin"].includes(prof.role)) return err(403, "Admins only.");

  try {
    const b = await req.json().catch(() => ({}));
    const playlistId = (b.playlist_id || "").toString();
    if (!playlistId) return err(400, "playlist_id required");
    const applyBpmKey = !!b.apply_bpm_key;
    const limit = Math.min(Number(b.limit) || 60, 60);
    // A token pasted from the browser — cached until its own exp.
    // Accepts three shapes, because people paste all three: a bare JWT, a
    // "Bearer x" header value, or the whole `token-refresh-result` object out of
    // Beatport's localStorage. The object is the one worth having -- it carries
    // the REFRESH token, which is what ends the every-10-minutes ritual.
    const rawPaste = (b.access_token || "").toString().trim();
    let pasted = "";
    let pastedRefresh: string | null = (b.refresh_token || "").toString().trim() || null;
    if (rawPaste.startsWith("{")) {
      try {
        const o = JSON.parse(rawPaste);
        pasted = String(o.accessToken || o.access_token || "").trim();
        pastedRefresh = pastedRefresh || o.refreshToken || o.refresh_token || null;
      } catch (_) { /* not JSON after all — fall through and treat it as a raw token */ }
    }
    if (!pasted) pasted = rawPaste.replace(/^Bearer\s+/i, "").replace(/^["']|["']$/g, "");
    let storeErr: string | null = null;
    if (pasted) {
      const exp = jwtExp(pasted);
      if (exp && exp * 1000 < Date.now()) {
        return new Response(JSON.stringify({
          token_received: true, beatport_expired: true, beatport_ok: false,
          expired_ago_s: Math.round(Date.now() / 1000 - exp),
          error: "That Beatport token had already expired when it arrived — they only last 10 minutes. Grab a fresh one and paste it again.",
        }), { headers: JH });
      }
      storeErr = await storePastedToken(admin, pasted, pastedRefresh);
    }

    // Explicit "save + verify this token" step. Separating it from the scan means
    // you get an unambiguous answer about the TOKEN before waiting on 25 tracks.
    // ---------------------------------------------------------------------
    // artist_catalog — everything Beatport has released BY an artist.
    //
    // Exists because SoundCloud under-serves label artists: Claude VonStroke's
    // profile declares 147 tracks and hands an anonymous client 27, and no
    // paging strategy reaches the rest (verified). Beatport is where those
    // releases actually live.
    //
    // Two routes, because only the SEARCH endpoint is proven against the live
    // API (it's what "Where to buy" has always used). The artist-id route is
    // the better one if Beatport exposes it as documented, so we try it first
    // and fall back automatically — and REPORT which route answered, so a
    // silent fallback never masquerades as a complete catalogue.
    // ---------------------------------------------------------------------
    if (b.action === "artist_catalog") {
      const artist = (b.artist || "").toString().trim();
      if (!artist) return new Response(JSON.stringify({ error: "artist required" }), { headers: JH });
      const t = await bpToken(admin);
      if (!t.token) return new Response(JSON.stringify({ error: t.error || "No Beatport token", needsToken: true }), { headers: JH });
      const token = t.token;
      const H = { Authorization: `Bearer ${token}`, "User-Agent": UA };
      const wanted = norm(artist);
      const mine = (tr: any) => (tr.artists || []).some((a: any) => {
        const n = norm(a.name || "");
        return n === wanted || n.includes(wanted) || wanted.includes(n);
      });
      const map = (tr: any) => {
        const k = bpKey(tr.key || {});
        return {
          bp_id: tr.id, title: tr.name || null,
          mix_name: tr.mix_name || null,
          artists: (tr.artists || []).map((a: any) => a.name).filter(Boolean),
          label: tr.release?.label?.name || null,
          release_date: tr.publish_date || tr.new_release_date || null,
          bpm: tr.bpm ?? null, song_key: k.song_key, camelot: k.camelot,
          length_ms: tr.length_ms ?? null,
          // Beatport's own preview clip — what makes a track auditionable on
          // the site and on the phone even though it isn't on SoundCloud.
          sample_url: tr.sample_url || null,
          price: tr.price?.value ?? null,           // DOLLARS, not cents
          url: tr.slug && tr.id ? `https://www.beatport.com/track/${tr.slug}/${tr.id}` : null,
        };
      };

      const out = new Map<number, any>();
      let method = "search", bpArtistId: number | null = null, note: string | null = null;

      // Route 1: resolve the artist, then read their tracks.
      try {
        const ar = await fetch(`https://api.beatport.com/v4/catalog/artists/?name=${encodeURIComponent(artist)}&per_page=10`, { headers: H });
        if (ar.ok) {
          const aj = await ar.json();
          const cands = (aj.results || aj.artists || []) as any[];
          const hit = cands.find((a) => norm(a.name || "") === wanted) || cands[0];
          if (hit?.id) {
            bpArtistId = hit.id;
            for (let page = 1; page <= 5; page++) {
              const tr = await fetch(`https://api.beatport.com/v4/catalog/artists/${hit.id}/tracks/?per_page=100&page=${page}`, { headers: H });
              if (!tr.ok) break;
              const tj = await tr.json();
              const items = (tj.results || tj.tracks || []) as any[];
              for (const it of items) if (it?.id) out.set(it.id, map(it));
              if (!tj.next || items.length === 0) break;
            }
            if (out.size) method = "artist_id";
          }
        }
      } catch (e) { note = "artist route failed: " + (e instanceof Error ? e.message : String(e)); }

      // Route 2 (proven): search by name, keep only tracks credited to them.
      if (!out.size) {
        for (let page = 1; page <= 5; page++) {
          const r = await fetch(`${BP_SEARCH}?q=${encodeURIComponent(artist)}&type=tracks&per_page=100&page=${page}`, { headers: H });
          if (!r.ok) { if (page === 1) return new Response(JSON.stringify({ error: `Beatport refused the search (HTTP ${r.status}).` }), { headers: JH }); break; }
          const j = await r.json();
          const items = (j.tracks || j.results || []) as any[];
          if (!items.length) break;
          for (const it of items) if (it?.id && mine(it)) out.set(it.id, map(it));
        }
      }

      const tracks = [...out.values()].sort((a, b) => String(b.release_date || "").localeCompare(String(a.release_date || "")));
      await admin.from("bp_artist_catalog").upsert({
        artist_key: wanted, artist_name: artist, bp_artist_id: bpArtistId,
        tracks, track_count: tracks.length, method, fetched_at: new Date().toISOString(),
      }, { onConflict: "artist_key" });
      return new Response(JSON.stringify({ artist, count: tracks.length, method, bp_artist_id: bpArtistId, note, tracks }), { headers: JH });
    }

    if (b.action === "save_token") {
      if (!pasted) return new Response(JSON.stringify({ error: "No token arrived — the paste box was empty by the time it reached the server." }), { headers: JH });
      if (storeErr) return new Response(JSON.stringify({ error: "Could not save the token: " + storeErr }), { headers: JH });
      const exp = jwtExp(pasted);
      // Prove it actually works rather than trusting that it parsed.
      let live = false, detail = "";
      try {
        const r = await fetch(`${BP_SEARCH}?q=test&type=tracks&per_page=1`, {
          headers: { Authorization: `Bearer ${pasted}`, "User-Agent": UA },
        });
        live = r.ok;
        if (!r.ok) detail = `Beatport rejected it (HTTP ${r.status}).`;
      } catch (e) { detail = e instanceof Error ? e.message : String(e); }
      // Say plainly whether this paste bought a permanent connection or just
      // another 10 minutes -- that is the difference the person cares about,
      // and without it there is no way to tell from the outside.
      const { data: after } = await admin.from("beatport_oauth")
        .select("refresh_token").eq("id", "singleton").maybeSingle();
      const selfRenewing = !!after?.refresh_token;
      return new Response(JSON.stringify({
        saved: true, live, self_renewing: selfRenewing,
        expires_in_s: exp ? Math.max(0, Math.round(exp - Date.now() / 1000)) : null,
        note: selfRenewing
          ? "Refresh token stored — Beatport will renew itself from now on. You shouldn't need to paste again."
          : "Access token only, so this expires in ~10 minutes. Copy the WHOLE localStorage value (it starts with '{') to make it permanent.",
        error: live ? null : (detail || "Beatport would not accept that token."),
      }), { headers: JH });
    }

    // Put the ticked songs in the Beatport cart. The page sends OUR track ids; the
    // Beatport id is read from the link saved on that track, never from the browser.
    // Nothing is bought here: checkout stays on beatport.com.
    if (b.action === "cart_add") {
      const ids = (Array.isArray(b.track_ids) ? b.track_ids : []).map(String).slice(0, 100);
      if (!ids.length) return new Response(JSON.stringify({ error: "No songs were ticked." }), { headers: JH });
      const tk = await bpToken(admin);
      if (!tk.token) return new Response(JSON.stringify({ needs_token: true, error: "Beatport needs a fresh token." }), { headers: JH });
      const { data: rows, error } = await admin.from("sc_playlist_tracks")
        .select("id, title, artist_name, beatport_url").eq("playlist_id", playlistId).in("id", ids).order("sort");
      if (error) return err(500, "Could not read the songs.");
      const songs = (rows || []).map((r: any) => ({ ref: r.id, title: r.title, artist: r.artist_name, item_id: beatportTrackId(r.beatport_url) }));
      return new Response(JSON.stringify(await addToCart(fetch, tk.token, songs, UA)), { headers: JH });
    }

    // Cheap "do we have a usable Beatport token right now?" check, so the
    // dashboard can ask for one BEFORE making you sit through a full scan.
    if (b.probe) {
      const probe = await bpToken(admin);
      return new Response(JSON.stringify({
        probe: true,
        beatport_ok: !!probe.token,
        needs_setup: !!probe.needsSetup,
      }), { headers: JH });
    }

    // Batched: the dashboard walks through the tracklist a few at a time so it can
    // show real progress. A single 26-track pass took 25-60s of silent spinner,
    // which is indistinguishable from "it's broken".
    const offset = Math.max(0, Number(b.offset) || 0);
    const { count: total } = await admin.from("sc_playlist_tracks")
      .select("id", { count: "exact", head: true }).eq("playlist_id", playlistId);

    const { data: tracks } = await admin.from("sc_playlist_tracks")
      .select("id, title, artist_name, bpm, song_key, camelot, release_date, label, genres")
      .eq("playlist_id", playlistId).order("sort").range(offset, offset + limit - 1);
    if (!tracks?.length) {
      return new Response(JSON.stringify({ results: [], applied: 0, total: total || 0, offset, done: true }), { headers: JH });
    }

    const tk = await bpToken(admin);
    const results: any[] = [];
    let applied = 0, bandcampFails = 0;
    // Per-FIELD tally of what this run actually wrote. `applied` alone lumps
    // several different fills into one number, which cannot answer the only
    // question worth asking after a run: what changed?
    const filled: Record<string, number> = {};
    const bump = (k: string) => { filled[k] = (filled[k] || 0) + 1; };

    // One track at a time (politeness — a burst is what makes an unofficial
    // endpoint start 429ing) but the two stores are queried CONCURRENTLY, which
    // roughly halves the wall time without adding any burstiness per host.
    for (const t of tracks) {
      const title = t.title || "", artist = t.artist_name || "";
      const q = searchTerms(title, artist);
      // Both stores report {ok, r}: ok=false means WE COULD NOT ASK (no token,
      // network error), r=null with ok=true means we asked and it isn't there.
      const [bpOut, bcOut] = await Promise.all([
        tk.token
          ? bpSearch(tk.token, title, artist).then((r) => ({ ok: true, r })).catch(() => ({ ok: false, r: null }))
          : Promise.resolve({ ok: false, r: null }),
        bcSearch(q.title, q.artist).then((r) => ({ ok: true, r })).catch(() => ({ ok: false, r: null })),
      ]);
      const beatport = bpOut.r;
      const bandcamp = bcOut.r;
      if (!bcOut.ok) bandcampFails++;

      const patch: Record<string, unknown> = {
        sources_checked_at: new Date().toISOString(),
      };
      // Only record a store's verdict when that store actually ANSWERED.
      //
      // This used to write `beatport?.url || null` unconditionally, so a single
      // run with a dead token erased every link and price on the station. That
      // is not hypothetical: on 2026-08-26 the token expired at 16:21:43, a run
      // at 16:28:29 found no token, and 18 beatport_url + 18 beatport_price were
      // silently nulled across show 7. A store we could not ask has told us
      // nothing -- leave what we already hold alone.
      if (bpOut.ok) {
        patch.beatport_url = beatport?.url || null;
        patch.beatport_price = beatport?.price || null;
        if (beatport?.url) bump("beatport_url");
        if (beatport?.price) bump("beatport_price");
      }
      if (bcOut.ok) {
        patch.bandcamp_url = bandcamp?.url || null;
        if (bandcamp?.url) bump("bandcamp_url");
      }
      // Only ever FILL IN missing BPM/key — never overwrite what Rekordbox gave
      // you, since your own analysis of the file you own beats a store's metadata.
      // `sure` = the same test as the cart's tick. A maybe is shown as a link only: its
      // BPM, key, label and genre could belong to a different song.
      const sure = !!beatport && beatport.score >= 0.85;
      if (applyBpmKey && beatport && sure) {
        if (!t.bpm && beatport.bpm) { patch.bpm = beatport.bpm; bump("bpm"); }
        if (!t.song_key && beatport.song_key) { patch.song_key = beatport.song_key; bump("song_key"); }
        if (!t.camelot && beatport.camelot) { patch.camelot = beatport.camelot; bump("camelot"); }
        if (patch.bpm || patch.song_key || patch.camelot) applied++;
      }
      // Release date + label: pure store metadata (not Rekordbox-owned), so just
      // FILL IN when we don't already have it — never overwrite.
      if (beatport && sure) {
        if (!t.release_date && beatport.release_date) { patch.release_date = beatport.release_date; bump("release_date"); }
        if (!t.label && beatport.label) { patch.label = beatport.label; bump("label"); }
      }
      // Genre is the ONE field here that OVERWRITES instead of filling in.
      // Everything else defers to what we already hold, because Rekordbox's
      // analysis of a file you own beats a store's guess. Genre is the reverse:
      // what we already hold came from SoundCloud, where it is free text the
      // uploader typed -- frequently blank, often "vibes" or the label's name.
      // Beatport's is a curated taxonomy, and it is what both the track cards
      // and the site's tracklist read. Guarded on a non-empty result so a
      // Beatport miss can never wipe a genre we already had.
      if (sure && beatport?.genres?.length) {
        const now = Array.isArray(t.genres) ? t.genres : [];
        const next = beatport.genres as string[];
        if (now.length !== next.length || now.some((g, i) => g !== next[i])) {
          patch.genres = next;
          bump("genres");
          applied++;
        }
      }
      await admin.from("sc_playlist_tracks").update(patch).eq("id", t.id);

      results.push({ track_id: t.id, title, artist, beatport, bandcamp });
      await new Promise((r) => setTimeout(r, 60));
    }

    return new Response(JSON.stringify({
      results,
      applied,
      filled,
      total: total || tracks.length,
      offset,
      done: offset + tracks.length >= (total || tracks.length),
      beatport_ok: !!tk.token,
      // Distinguish "checked, genuinely not on Bandcamp" from "Bandcamp didn't answer".
      bandcamp_ok: bandcampFails < tracks.length,
      beatport_needs_setup: !!tk.needsSetup,
      error: tk.error || null,
    }), { headers: JH });
  } catch (e) {
    console.error("track-sources:", e instanceof Error ? e.message : String(e));
    return err(500, "Could not check the stores.");
  }
});
